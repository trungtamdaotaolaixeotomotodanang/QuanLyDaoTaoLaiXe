"""Đồng bộ qua GitHub cho app cấp xăng:
- sync_from_remote(): lấy docs/cap_xang_data.json (xe/giáo viên/khóa, từ
  app lái xe) + shared_data/phieu_cap_xang.json, dinh_muc_xang.json (máy
  khác đã đẩy lên) mới nhất về.
- push_shared_data(): đẩy phiếu cấp xăng/định mức của MÁY NÀY lên - main.py
  tự gọi ngay sau mỗi lần thêm/sửa/xóa (không có nút bấm tay).

Cùng cơ chế/lý do với quanlygiaovien/git_publish.py - xem file đó để biết
chi tiết (--autostash, vì sao cần _CREATE_NO_WINDOW khi đóng gói .exe...)."""
import hashlib
import subprocess
import sys

from runtime_paths import app_dir

APP_DIR = app_dir()
REPO_ROOT = APP_DIR.parent  # git root thực tế là thư mục chứa cả quanlygiaovien/ lẫn quanlycapxang/

_CREATE_NO_WINDOW = subprocess.CREATE_NO_WINDOW if sys.platform == "win32" else 0
# Mạng chậm/rớt (vd wifi yếu, VPN treo) từng làm "git fetch"/"git push" treo
# VÔ THỜI HẠN, kéo theo cả app bị đơ (sync_from_remote() gọi lúc mở app, chưa
# kịp hiện cửa sổ) - đặt timeout để tệ nhất cũng chỉ chờ từng ấy giây rồi báo
# lỗi mạng, không treo app mãi.
_GIT_TIMEOUT_S = 20


class _TimedOutResult:
    """Giả lập subprocess.CompletedProcess khi timeout - để chỗ gọi _run()
    xử lý y như lỗi git bình thường (chỉ cần .returncode/.stdout/.stderr)."""

    def __init__(self, stderr):
        self.returncode = 1
        self.stdout = ""
        self.stderr = stderr


_FRIENDLY_PATTERNS = (
    (("could not resolve host", "unable to access", "could not connect", "network is unreachable"),
     "Không kết nối được tới GitHub - kiểm tra lại mạng."),
    (("permission denied", "authentication failed", "could not read username", "could not read password"),
     "GitHub từ chối đăng nhập - có thể cần đăng nhập lại Git trên máy này."),
    (("timed out", "timeout"), "Kết nối tới GitHub quá chậm hoặc bị treo."),
)


def _friendly_message(action, stderr):
    """Câu dễ hiểu cho người dùng không rành kỹ thuật, kèm thông tin kỹ
    thuật gốc (để báo lại cho người hỗ trợ nếu cần) - xem _FRIENDLY_PATTERNS."""
    low = (stderr or "").lower()
    for keywords, friendly in _FRIENDLY_PATTERNS:
        if any(k in low for k in keywords):
            return f"{friendly}\n\nChi tiết kỹ thuật ('git {action}'):\n{stderr}"
    return f"Lỗi khi 'git {action}':\n{stderr}"


def _run(args):
    try:
        return subprocess.run(
            ["git", *args],
            cwd=REPO_ROOT,
            capture_output=True,
            text=True,
            encoding="utf-8",
            errors="replace",
            creationflags=_CREATE_NO_WINDOW,
            timeout=_GIT_TIMEOUT_S,
        )
    except subprocess.TimeoutExpired:
        return _TimedOutResult(
            f"Lệnh 'git {' '.join(args)}' không phản hồi sau {_GIT_TIMEOUT_S}s "
            "(mạng chậm hoặc mất kết nối)."
        )



def sync_from_remote():
    """Kéo về + rebase commit cục bộ (nếu có, bình thường không có vì app
    này không tự tạo commit) lên trên bản mới nhất trên GitHub. Trả về
    (ok, message)."""
    fetch = _run(["fetch", "origin"])
    if fetch.returncode != 0:
        return False, _friendly_message("fetch", fetch.stderr)

    branch = _run(["rev-parse", "--abbrev-ref", "HEAD"]).stdout.strip()
    rebase = _run(["rebase", "--autostash", f"origin/{branch}"])
    if rebase.returncode != 0:
        _run(["rebase", "--abort"])
        return False, CONFLICT_MSG + " Chi tiết kỹ thuật:\n" + rebase.stderr
    return True, ""


# Đầu câu báo lỗi khi rebase xung đột (2 máy cùng sửa 1 file) - main.py dò
# chữ này (is_conflict) để báo đỏ rõ ràng thay vì bỏ qua âm thầm như lỗi mạng.
CONFLICT_MSG = (
    "Dữ liệu trên máy này XUNG ĐỘT với dữ liệu máy khác vừa đẩy lên GitHub "
    "(không tự gộp được) - đã hủy gộp, dữ liệu máy này vẫn còn nguyên."
)


def is_conflict(message):
    return (message or "").startswith(CONFLICT_MSG)


def _has_unpushed_commits():
    """Còn commit ở máy này chưa đẩy lên (vd lần đẩy trước thất bại vì mất
    mạng/xung đột) - để push_shared_data không báo "không có gì thay đổi"
    rồi bỏ quên chúng."""
    r = _run(["rev-list", "--count", "@{u}..HEAD"])
    try:
        return r.returncode == 0 and int(r.stdout.strip() or 0) > 0
    except ValueError:
        return False


DATA_FILES = ["docs/cap_xang_data.json"]  # + FILES_TO_PUSH (xem data_signature)


def data_signature():
    """Dấu vân tay NỘI DUNG các file dữ liệu app đọc - main.py so trước/sau
    mỗi lần sync/push, chỉ nạp lại + vẽ lại các tab khi thật sự có dữ liệu
    mới (tránh xóa mất form người dùng đang nhập dở mỗi 10 phút)."""
    h = hashlib.sha1()
    for rel in DATA_FILES + FILES_TO_PUSH:
        path = REPO_ROOT / rel
        h.update(rel.encode())
        if path.exists():
            h.update(path.read_bytes())
    return h.hexdigest()


FILES_TO_PUSH = [
    "shared_data/phieu_cap_xang.json",
    "shared_data/dinh_muc_xang.json",
    "shared_data/dinh_muc_override.json",
    "shared_data/khoa_hoc_them.json",
    "shared_data/xe_ngoai_le.json",
]


def push_shared_data(commit_message):
    """Đẩy phiếu cấp xăng/định mức nhiên liệu của máy này lên GitHub - trả
    về (ok: bool, message: str)."""
    existing = [f for f in FILES_TO_PUSH if (REPO_ROOT / f).exists()]
    if not existing:
        return False, "Chưa có phiếu/định mức nào để đẩy lên."

    add = _run(["add", "-A", "--", *existing])
    if add.returncode != 0:
        return False, _friendly_message("add", add.stderr)

    status = _run(["status", "--porcelain", *existing])
    if status.stdout.strip():
        commit = _run(["commit", "-m", commit_message])
        if commit.returncode != 0:
            return False, _friendly_message("commit", commit.stderr)
    elif not _has_unpushed_commits():
        return True, "Không có gì thay đổi so với lần đẩy lên trước."

    # Kéo về + gộp trước khi đẩy lên, để tránh bị từ chối (non-fast-forward)
    # nếu máy khác vừa đẩy phiếu trước đó.
    ok, err = sync_from_remote()
    if not ok:
        return False, err

    push = _run(["push"])
    if push.returncode != 0:
        ok, err = sync_from_remote()
        if not ok:
            return False, err
        push = _run(["push"])
        if push.returncode != 0:
            return False, (
                "Đã lưu ở máy này nhưng KHÔNG đẩy lên GitHub được (có thể "
                "do mất mạng hoặc cần đăng nhập lại). Chi tiết:\n"
                f"{push.stderr}"
            )

    return True, "Đã đẩy phiếu/định mức lên GitHub thành công."
