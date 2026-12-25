"""Định mức GỐC (lít xăng/học viên) theo từng cặp (biển số xe, giáo viên) -
shared_data/dinh_muc_xang.json: {"rows": [{"stt", "so_xe", "ho_ten",
"dinh_muc"}, ...]}.

Trước đây đọc từ file Excel "BẢNG ĐỊNH MỨC NL.xlsx" mỗi lần người dùng chọn
file; nay đã lấy 1 LẦN thành JSON này (nguồn duy nhất, app không đọc Excel
định mức nữa). Muốn đổi định mức của 1 khóa thì sửa thẳng ô "Định mức/HV"
ở tab ĐỊNH MỨC XĂNG (lưu riêng theo khóa - xem dinh_muc_override_store.py),
không sửa file này.

Cùng 1 xe có thể có nhiều dòng (xe đổi giáo viên/định mức qua từng đợt) -
dòng CÀNG DƯỚI coi là càng MỚI, nên khi tra theo xe (không phân biệt giáo
viên) lấy định mức của dòng dưới cùng khớp biển số đó. Nếu có dòng khớp cả
đúng giáo viên đang dạy xe đó thì ưu tiên định mức của cặp (xe, giáo viên)."""
import json

import attach_files
from runtime_paths import app_dir

APP_DIR = app_dir()
REPO_ROOT = APP_DIR.parent
SHARED_DATA_DIR = REPO_ROOT / "shared_data"
CACHE_FILE = SHARED_DATA_DIR / "dinh_muc_xang.json"


def build_lookup(rows):
    """Trả về (by_plate, by_plate_teacher) - dict tra định mức theo biển số
    chuẩn hoá (dòng dưới cùng thắng nếu trùng) và theo cặp (biển
    số, tên giáo viên chuẩn hoá)."""
    by_plate = {}
    by_plate_teacher = {}
    for r in rows:
        plate = attach_files.normalize_plate(r["so_xe"])
        name = attach_files.normalize_name(r["ho_ten"])
        if plate:
            by_plate[plate] = r["dinh_muc"]
            if name:
                by_plate_teacher[(plate, name)] = r["dinh_muc"]
    return by_plate, by_plate_teacher


def load_rows():
    if not CACHE_FILE.exists():
        return []
    return json.loads(CACHE_FILE.read_text(encoding="utf-8")).get("rows", [])


def set_base(so_xe, ho_ten, dinh_muc):
    """Ghi/sửa định mức GỐC của cặp (xe, giáo viên) - áp dụng cho MỌI khóa
    chưa sửa tay riêng. Dòng cũ cùng cặp bị bỏ, dòng mới thêm XUỐNG CUỐI
    (dòng dưới cùng = mới nhất, cũng thành định mức mặc định của xe đó khi
    tra theo riêng biển số - xem build_lookup)."""
    plate = attach_files.normalize_plate(so_xe)
    name = attach_files.normalize_name(ho_ten)
    rows = [
        r for r in load_rows()
        if not (attach_files.normalize_plate(r["so_xe"]) == plate
                and attach_files.normalize_name(r["ho_ten"]) == name)
    ]
    rows.append({"stt": 0, "so_xe": so_xe, "ho_ten": ho_ten, "dinh_muc": float(dinh_muc)})
    for i, r in enumerate(rows, 1):
        r["stt"] = i
    # Giữ đúng định dạng file đang có (CRLF, không dòng trống cuối) cho diff gọn.
    with open(CACHE_FILE, "w", encoding="utf-8", newline="\r\n") as f:
        f.write(json.dumps({"rows": rows}, ensure_ascii=False, indent=2))
