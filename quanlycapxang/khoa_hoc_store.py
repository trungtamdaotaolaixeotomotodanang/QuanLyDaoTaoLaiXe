"""Khóa học THÊM TAY ở tab KHÓA HỌC - shared_data/khoa_hoc_them.json. Cùng
cấu trúc 1 khóa trong docs/cap_xang_data.json (ma_khoa, lop, tu_ngay,
den_ngay, groups[giao_vien, xe, ca, so_hoc_vien]) + "dinh_muc" (lít/học viên)
ngay trên từng group.

KHÔNG ghi vào docs/cap_xang_data.json: file đó do app quản lý giáo viên xuất
ra và bị GHI ĐÈ mỗi lần đồng bộ, khóa thêm tay ở đó sẽ mất. CapXangModel.
reload() gộp 2 nguồn lại - khóa chính thức thắng nếu trùng mã khóa (xem
cap_xang_model.py), để khi app quản lý giáo viên đã có khóa đó thì dùng số
học viên/phân công chính thức.

Nằm trong shared_data/ + có trong git_sync.FILES_TO_PUSH để máy khác cũng
thấy khóa vừa thêm."""
import json
from datetime import datetime

from runtime_paths import app_dir

APP_DIR = app_dir()
REPO_ROOT = APP_DIR.parent
SHARED_DATA_DIR = REPO_ROOT / "shared_data"
STORE_FILE = SHARED_DATA_DIR / "khoa_hoc_them.json"


def load():
    if not STORE_FILE.exists():
        return {"courses": []}
    data = json.loads(STORE_FILE.read_text(encoding="utf-8"))
    data.setdefault("courses", [])
    return data


def _save(data):
    SHARED_DATA_DIR.mkdir(exist_ok=True)
    STORE_FILE.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")


def save_course(course, old_ma_khoa=None):
    """Thêm mới, hoặc thay khóa có mã `old_ma_khoa` (sửa - kể cả đổi mã khóa)."""
    data = load()
    key = old_ma_khoa or course["ma_khoa"]
    course = {**course, "updated_at": datetime.now().strftime("%d/%m/%Y %H:%M")}
    for i, c in enumerate(data["courses"]):
        if c["ma_khoa"] == key:
            data["courses"][i] = course
            break
    else:
        data["courses"].append(course)
    _save(data)


def delete_course(ma_khoa):
    data = load()
    data["courses"] = [c for c in data["courses"] if c["ma_khoa"] != ma_khoa]
    _save(data)
