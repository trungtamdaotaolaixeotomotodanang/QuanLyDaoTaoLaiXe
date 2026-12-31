"""Khóa học THÊM TAY (tab KHÓA HỌC) - shared_data/khoa_hoc_them.json:
- "courses": khóa chưa có bên app quản lý giáo viên, cùng cấu trúc 1 khóa trong
  docs/cap_xang_data.json (ma_khoa, lop, tu_ngay, den_ngay, groups).
- "da_ghi_de": nhật ký các khóa đã được khóa chính thức ghi đè (khoa_tay.py) -
  để báo người dùng ở mọi máy, và đổi mã cho phiếu máy khác gửi về trễ.
- "phan_cong": dòng giáo viên/xe thêm, sửa, xóa của các khóa từ app quản lý
  giáo viên (phan_cong.py).

KHÔNG ghi vào docs/cap_xang_data.json: file đó bị app quản lý giáo viên ghi đè
mỗi lần xuất. Có trong git_sync.FILES_TO_PUSH để máy khác cũng thấy."""
import json
from datetime import datetime

from runtime_paths import app_dir

SHARED_DATA_DIR = app_dir().parent / "shared_data"
STORE_FILE = SHARED_DATA_DIR / "khoa_hoc_them.json"


def load():
    data = json.loads(STORE_FILE.read_text(encoding="utf-8")) if STORE_FILE.exists() else {}
    data.setdefault("courses", [])
    data.setdefault("da_ghi_de", [])
    data.setdefault("phan_cong", {})
    return data


def save(data):
    SHARED_DATA_DIR.mkdir(exist_ok=True)
    STORE_FILE.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")


def save_course(course, ma_cu=None):
    """Thêm mới, hoặc thay khóa có mã `ma_cu` (sửa - kể cả đổi mã khóa)."""
    data = load()
    course = {**course, "updated_at": datetime.now().strftime("%d/%m/%Y %H:%M")}
    for i, c in enumerate(data["courses"]):
        if c["ma_khoa"] == (ma_cu or course["ma_khoa"]):
            data["courses"][i] = course
            break
    else:
        data["courses"].append(course)
    save(data)


def delete_course(ma_khoa):
    data = load()
    data["courses"] = [c for c in data["courses"] if c["ma_khoa"] != ma_khoa]
    save(data)
