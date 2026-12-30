"""Tự động commit + push dữ liệu công khai lên GitHub (để GitHub Pages cập nhật).

Người dùng không cần biết git: hàm push_public_data() tự làm mọi thứ,
chỉ commit/push đúng những file được phép public (xem .gitignore).
"""
import functools
import subprocess
import sys
import threading

import quyen
from runtime_paths import app_dir

APP_DIR = app_dir()
REPO_ROOT = APP_DIR.parent  # git root thực tế là D:\GTCC (docs/ nằm ở đây)

# ten_gv_overrides.json/lich_hoc_overrides.json/ngay_hoc_overrides.json được
# publish_data.py lưu trong shared_data/ (cố định theo REPO_ROOT) - KHÔNG
# theo APP_DIR nữa, vì APP_DIR đổi theo tên thư mục chứa main.exe (có thể
# khác nhau giữa các máy/các lần gửi release) - trước đây tính theo APP_DIR
# nên đổi tên thư mục là git coi như 1 file khác, mất đồng bộ giữa các máy
# (từng gặp thực tế). Giờ hardcode thẳng đường dẫn cố định như docs/... .
FILES_TO_PUBLISH = [
    "docs/public_data.json",
    "docs/cap_xang_data.json",  # dữ liệu gọn cho app Quản lý cấp xăng (quanlycapxang/)
    "docs/files",
    "shared_data/ten_gv_overrides.json",
    "shared_data/lich_hoc_overrides.json",
    "shared_data/ngay_hoc_overrides.json",
]

# Khi chạy từ file .exe đã build (không có console riêng - xem main.spec
# console=False), subprocess.run spawn "git" sẽ bị Windows tự mở 1 cửa sổ
# cmd đen mới cho MỖI lệnh (fetch/rebase/add/commit/push) vì không có
# console nào để gắn vào - cần cờ này để Windows không mở cửa sổ đó. Khi
# chạy bằng "python main.py" từ terminal thì không bị (đã có console sẵn)
# nên trước đây không phát hiện ra.
_CREATE_NO_WINDOW = subprocess.CREATE_NO_WINDOW if sys.platform == "win32" else 0


# Các thao tác git chạy ở nhiều thread (đăng web, gán ngày học, thêm ảnh...
# và tự lấy dữ liệu định kỳ 10 phút - xem main.py) - khóa để không 2 lệnh
# fetch/rebase/commit/push chạy chồng lên nhau (vướng .git/index.lock).
# RLock vì push_public_data gọi lại sync_from_remote bên trong.
_git_lock = threading.RLock()


def _locked(fn):
    @functools.wraps(fn)
    def wrapper(*args, **kwargs):
        with _git_lock:
            return fn(*args, **kwargs)
    return wrapper


def _run(args):
    return subprocess.run(
        ["git", *args],
        cwd=REPO_ROOT,
        capture_output=True,
        text=True,
        encoding="utf-8",
        errors="replace",
        creationflags=_CREATE_NO_WINDOW,
    )


@_locked
def sync_from_remote():
    """Kéo về + rebase commit cục bộ (nếu có) lên trên bản mới nhất trên
    GitHub - để biết/dùng dữ liệu mà máy khác vừa đăng, và để lần push sau
    không bị từ chối (non-fast-forward). --autostash để không vướng các file
    sửa dở khác (code...) không liên quan tới docs/.

    Gọi hàm này TRƯỚC KHI đọc/sửa docs/public_data.json (xem add_teacher_photo,
    remove_teacher_photo, run_pipeline trong publish_data.py) - để luôn sửa
    trên bản mới nhất, không ghi đè mất dữ liệu máy khác vừa thêm.
    Trả về (ok, message)."""
    fetch = _run(["fetch", "origin"])
    if fetch.returncode != 0:
        return False, f"Lỗi khi 'git fetch':\n{fetch.stderr}"

    branch = _run(["rev-parse", "--abbrev-ref", "HEAD"]).stdout.strip()
    rebase = _run(["rebase", "--autostash", f"origin/{branch}"])
    if rebase.returncode != 0:
        _run(["rebase", "--abort"])
        return False, (
            "Có xung đột dữ liệu với máy khác khi gộp (không tự gộp được) - "
            "đã hủy gộp, dữ liệu máy này vẫn còn nguyên, cần người biết git "
            "xử lý tay. Chi tiết:\n" + rebase.stderr
        )
    return True, ""


@_locked
def push_public_data(commit_message):
    """Trả về (ok: bool, message: str)."""
    if quyen.la_khach():
        return False, "Tài khoản khách chỉ được xem và xuất Excel."
    existing = [f for f in FILES_TO_PUBLISH if (REPO_ROOT / f).exists()]
    if not existing:
        return False, "Không có file dữ liệu công khai nào để cập nhật."

    add = _run(["add", "-A", "--", *existing])
    if add.returncode != 0:
        return False, f"Lỗi khi 'git add':\n{add.stderr}"

    status = _run(["status", "--porcelain", *existing])
    if not status.stdout.strip():
        return True, "Dữ liệu không có gì thay đổi so với lần cập nhật trước."

    commit = _run(["commit", "-m", commit_message])
    if commit.returncode != 0:
        return False, f"Lỗi khi 'git commit':\n{commit.stderr}"

    # Kéo về + gộp trước khi đẩy lên, để tránh bị từ chối (non-fast-forward)
    # nếu máy khác vừa đăng dữ liệu trước đó (bình thường đã gọi
    # sync_from_remote() trước khi sửa file rồi nên bước này thường chỉ là
    # fast-forward, không có gì để gộp).
    ok, err = sync_from_remote()
    if not ok:
        return False, err

    push = _run(["push"])
    if push.returncode != 0:
        # Có thể máy khác vừa đăng xong trong lúc mình rebase/push - thử lại
        # một lần nữa cho chắc trước khi báo lỗi.
        ok, err = sync_from_remote()
        if not ok:
            return False, err
        push = _run(["push"])
        if push.returncode != 0:
            return False, (
                "Đã lưu thay đổi ở máy này nhưng KHÔNG đẩy được lên GitHub "
                "(có thể do mất mạng hoặc cần đăng nhập lại). Chi tiết:\n"
                f"{push.stderr}"
            )

    return True, "Đã cập nhật và đăng lên web thành công."
