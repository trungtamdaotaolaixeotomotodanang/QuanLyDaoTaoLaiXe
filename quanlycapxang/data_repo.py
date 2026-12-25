"""(Chép từ quanlygiaovien/data_repo.py - 2 app build riêng nên mỗi app giữ
1 bản; sửa ở đây thì cân nhắc sửa cả bản bên kia.)

Đồng bộ (pull/push) thư mục dữ liệu riêng "DuLieuGTCC" - 1 git repo
RIÊNG (private), khác repo của app, chứa file nguồn: biên chế xe, lịch học,
XML giáo viên/xe, hồ sơ... dùng chung cho các máy cài app.

Vị trí: luôn nằm CÙNG CẤP với thư mục repo của app (vd repo app ở
D:\\QuanLyDaoTaoLaiXe thì dữ liệu ở D:\\DuLieuGTCC) - đường dẫn đầy đủ khác
nhau giữa các máy nên không cố định, mà dò ngược lên từ thư mục app.

Quy ước đồng bộ (xem sync()):
- Mọi thay đổi trên máy này (file chép vào/sửa/xóa) được commit cục bộ
  trước, rồi gộp (merge) với bản trên GitHub.
- File Excel/PDF là file nhị phân, git không gộp được. Nếu 2 máy cùng sửa
  1 file: GIỮ BẢN TRÊN GITHUB, bản của máy này được lưu sang
  _XUNG_DOT/<thời gian>/<đường dẫn cũ> để không mất dữ liệu.
"""
import socket
import subprocess
import sys
import threading
from datetime import datetime
from pathlib import Path

from runtime_paths import app_dir

DATA_REPO_NAME = "DuLieuGTCC"
CONFLICT_DIR_NAME = "_XUNG_DOT"

# Không đưa lên git: file tạm Excel/Word tạo ra khi đang mở file ("~$..."),
# file rác của Windows Explorer.
_GITIGNORE_LINES = ["~$*", "Thumbs.db", "desktop.ini"]

_CREATE_NO_WINDOW = subprocess.CREATE_NO_WINDOW if sys.platform == "win32" else 0

# Chỉ 1 thao tác git trên repo dữ liệu tại 1 thời điểm (đồng bộ lúc mở app,
# sau khi Thêm/Xóa, trước khi Đăng lên web có thể chạy chồng nhau ở các
# thread khác nhau - chạy song song sẽ vướng file khóa .git/index.lock).
_lock = threading.Lock()


def data_root():
    """Thư mục DuLieuGTCC: thư mục cùng cấp với repo app (dò ngược lên từ
    thư mục app, vì app có thể chạy từ quanlygiaovien/ hoặc 1 thư mục
    release khác bên trong repo). Trả None nếu không thấy."""
    for anc in app_dir().parents:
        p = anc / DATA_REPO_NAME
        if p.is_dir():
            return p
    return None


def is_git_repo():
    root = data_root()
    return root is not None and (root / ".git").exists()


def _env():
    import os

    env = dict(os.environ)
    # Không bao giờ chờ nhập user/password ở terminal (không có terminal
    # nào khi chạy .exe - sẽ treo mãi). Git Credential Manager vẫn hiện cửa
    # sổ đăng nhập riêng nếu cần.
    env["GIT_TERMINAL_PROMPT"] = "0"
    return env


def _git(args, text=True, timeout=600):
    root = data_root()
    base = ["git", "-c", "core.quotepath=off"]
    # Máy chưa cài user.name/email cho git thì commit sẽ lỗi - dùng tạm tên máy.
    if not _has_identity(root):
        host = socket.gethostname() or "may-tinh"
        base += ["-c", f"user.name={host}", "-c", f"user.email={host}@localhost"]
    kwargs = dict(
        cwd=root,
        capture_output=True,
        creationflags=_CREATE_NO_WINDOW,
        env=_env(),
        timeout=timeout,
    )
    if text:
        kwargs.update(text=True, encoding="utf-8", errors="replace")
    return subprocess.run([*base, *args], **kwargs)


_identity_cache = {}


def _has_identity(root):
    key = str(root)
    if key not in _identity_cache:
        r = subprocess.run(
            ["git", "config", "user.email"],
            cwd=root, capture_output=True, text=True,
            creationflags=_CREATE_NO_WINDOW,
        )
        _identity_cache[key] = bool(r.stdout.strip())
    return _identity_cache[key]


def _ensure_gitignore(root):
    path = root / ".gitignore"
    existing = path.read_text(encoding="utf-8").splitlines() if path.exists() else []
    missing = [l for l in _GITIGNORE_LINES if l not in existing]
    if missing:
        lines = existing + ([""] if existing and existing[-1].strip() else []) + [
            "# File tạm của Office / Windows - app quản lý giáo viên tự thêm"
        ] + missing
        path.write_text("\n".join(lines) + "\n", encoding="utf-8")


def _commit_local(reason):
    """Commit mọi thay đổi cục bộ (nếu có). Trả (ok, lỗi)."""
    add = _git(["add", "-A"])
    if add.returncode != 0:
        return False, f"Lỗi 'git add':\n{add.stderr}"
    if not _git(["status", "--porcelain"]).stdout.strip():
        return True, ""
    host = socket.gethostname() or "may-tinh"
    msg = f"{reason} - máy {host} ({datetime.now():%Y-%m-%d %H:%M:%S})"
    commit = _git(["commit", "-q", "-m", msg])
    if commit.returncode != 0:
        return False, f"Lỗi 'git commit':\n{commit.stderr or commit.stdout}"
    return True, ""


def _resolve_conflicts(root):
    """Đang merge dở vì xung đột: giữ bản trên GitHub, lưu bản máy này vào
    _XUNG_DOT/. Trả danh sách đường dẫn file đã sao lưu."""
    out = _git(["diff", "--name-only", "-z", "--diff-filter=U"]).stdout
    files = [f for f in out.split("\0") if f]
    stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    backups = []
    for f in files:
        ours = _git(["show", f":2:{f}"], text=False)
        if ours.returncode == 0:
            dst = root / CONFLICT_DIR_NAME / stamp / f
            dst.parent.mkdir(parents=True, exist_ok=True)
            dst.write_bytes(ours.stdout)
            backups.append(dst)
        if _git(["cat-file", "-e", f":3:{f}"]).returncode == 0:
            _git(["checkout", "--theirs", "--", f])
            _git(["add", "--", f])
        else:
            # Máy khác đã xóa file này - xóa theo (bản máy này đã sao lưu).
            _git(["rm", "-q", "--cached", "--", f])
            try:
                (root / f).unlink()
            except OSError:
                pass
    _git(["add", "-A"])
    commit = _git(["commit", "-q", "--no-edit"])
    if commit.returncode != 0:
        raise RuntimeError(f"Không gộp được dữ liệu:\n{commit.stderr or commit.stdout}")
    return backups


def _fetch_and_merge(root, branch):
    """Trả (ok, lỗi, backups)."""
    fetch = _git(["fetch", "origin"])
    if fetch.returncode != 0:
        return False, f"Lỗi khi lấy dữ liệu về (git fetch):\n{fetch.stderr}", []
    if _git(["rev-parse", "--verify", "-q", f"origin/{branch}"]).returncode != 0:
        return True, "", []  # nhánh chưa có trên GitHub - chưa có gì để gộp
    merge = _git(["merge", "--no-edit", f"origin/{branch}"])
    if merge.returncode == 0:
        return True, "", []
    if not (root / ".git" / "MERGE_HEAD").exists():
        return False, f"Lỗi khi gộp dữ liệu (git merge):\n{merge.stderr or merge.stdout}", []
    try:
        backups = _resolve_conflicts(root)
    except RuntimeError as e:
        _git(["merge", "--abort"])
        return False, str(e), []
    return True, "", backups


def sync(push=False, reason="Cập nhật dữ liệu"):
    """Lấy dữ liệu mới nhất về (và đẩy thay đổi của máy này lên nếu push).
    Trả dict: ok, message, backups (file bị xung đột đã sao lưu)."""
    root = data_root()
    if root is None:
        return {"ok": False, "message": f"Không tìm thấy thư mục {DATA_REPO_NAME} "
                "(phải nằm cùng cấp với thư mục phần mềm).", "backups": []}
    if not (root / ".git").exists():
        return {"ok": False, "message": f"{root} chưa phải git repo - không đồng bộ được.",
                "backups": []}
    with _lock:
        try:
            return _sync_locked(root, push, reason)
        except subprocess.TimeoutExpired:
            return {"ok": False, "message": "Quá thời gian chờ git (mạng chậm/mất mạng?).",
                    "backups": []}
        except OSError as e:
            return {"ok": False, "message": f"Không chạy được git: {e}", "backups": []}


def _sync_locked(root, push, reason):
    # Lần trước merge dở (vd tắt app giữa chừng) - hủy để làm lại từ đầu.
    if (root / ".git" / "MERGE_HEAD").exists():
        _git(["merge", "--abort"])

    _ensure_gitignore(root)
    # File tạm "~$..." lỡ đã được commit trước đây thì bỏ theo dõi.
    _git(["rm", "-r", "-q", "--cached", "--ignore-unmatch", "--", "~$*", "*/~$*"])

    ok, err = _commit_local(reason)
    if not ok:
        return {"ok": False, "message": err, "backups": []}

    branch = _git(["rev-parse", "--abbrev-ref", "HEAD"]).stdout.strip() or "main"
    ok, err, backups = _fetch_and_merge(root, branch)
    if not ok:
        return {"ok": False, "message": err, "backups": backups}

    pushed = False
    if push:
        ahead = _git(["rev-list", "--count", f"origin/{branch}..HEAD"])
        need_push = ahead.returncode != 0 or ahead.stdout.strip() not in ("", "0")
        if need_push:
            p = _git(["push", "origin", f"HEAD:{branch}"])
            if p.returncode != 0:
                # Máy khác vừa đẩy lên trước - gộp lại rồi thử thêm 1 lần.
                ok, err, more = _fetch_and_merge(root, branch)
                backups += more
                if not ok:
                    return {"ok": False, "message": err, "backups": backups}
                p = _git(["push", "origin", f"HEAD:{branch}"])
                if p.returncode != 0:
                    return {"ok": False, "backups": backups, "message": (
                        "Đã lưu thay đổi ở máy này nhưng CHƯA đẩy lên được GitHub "
                        "(mất mạng hoặc cần đăng nhập lại?). Chi tiết:\n" + p.stderr)}
            pushed = True

    msg = "Đã lấy dữ liệu mới nhất" + (" và đẩy thay đổi lên" if pushed else "") + "."
    if backups:
        msg += (f"\nCó {len(backups)} file bị sửa cùng lúc ở máy khác - đã giữ bản trên "
                f"GitHub, bản của máy này được lưu ở:\n" + "\n".join(str(b) for b in backups))
    return {"ok": True, "message": msg, "backups": backups}
