"""Lưu trữ định mức SỬA TAY theo từng (mã khóa, xe, giáo viên) - shared_data/
dinh_muc_override.json - KHÁC với fuel_norm.py (định mức GỐC theo xe + giáo
viên, dùng chung mọi khóa). CapXangModel._allowance_breakdown() ưu tiên dùng
override ở đây (nếu có, cho TỪNG giáo viên/ca) thay cho định mức gốc.

Mỗi override là 1 trong 2 kiểu (ghi kiểu này thì xóa kiểu kia - lần sửa sau
cùng thắng):
- "dinh_muc": định mức LÍT/HỌC VIÊN mới - sửa thẳng ô "Định mức/HV" trên
  bảng tab ĐỊNH MỨC XĂNG; tổng vẫn = dinh_muc x số HV (số HV đổi thì tổng
  tự đổi theo).
- "tong_lit": TỔNG số lít cố định - nút "Sửa định mức..." ở tab CẤP XĂNG.

Có GIÁO VIÊN trong key (không chỉ mã khóa + xe) vì 1 xe có thể dùng chung
bởi NHIỀU giáo viên/ca trong cùng 1 khóa (vd ca 1 thầy A, ca 2 thầy B) - sửa
tay định mức của thầy A không được ảnh hưởng tới phần của thầy B; đồng thời
đã có mã khóa trong key nên định mức sửa tay cũng tự nhiên khác nhau được
giữa các khóa khác nhau, dù cùng 1 xe/giáo viên đó.

Ngoài ra "so_hoc_vien": SỐ HỌC VIÊN sửa tay theo (khóa, xe, giáo viên, ca)
- mục riêng (data["so_hoc_vien"]), độc lập với 2 kiểu định mức trên (sửa
số HV không xóa định mức đã sửa và ngược lại) - bấm đúp ô "Số HV" ở tab
KHÓA HỌC. CapXangModel áp số này thay số HV đọc từ cap_xang_data.json.

Và "dieu_chinh": ĐIỀU CHỈNH +/- số lít kèm lý do theo (khóa, xe, giáo viên,
ca) - vd "+5 dư của khóa trước" - cột "Điều chỉnh" tab KHÓA HỌC. Số lít này
CỘNG THÊM vào tổng định mức của phần đó (sau định mức/HV x số HV hoặc tổng
sửa tay), độc lập với các kiểu sửa tay khác.

Nằm trong shared_data/ (main.py tự đồng bộ qua git_sync.py) giống phieu_cap_xang.json/dinh_muc_xang.json, để máy khác cũng thấy
đúng định mức đã sửa tay."""
import json
from datetime import datetime

import attach_files
from runtime_paths import app_dir

APP_DIR = app_dir()
REPO_ROOT = APP_DIR.parent
SHARED_DATA_DIR = REPO_ROOT / "shared_data"
STORE_FILE = SHARED_DATA_DIR / "dinh_muc_override.json"


def _key(ma_khoa, xe, giao_vien, ca=""):
    base = (
        f"{ma_khoa}||{attach_files.normalize_plate(xe)}||"
        f"{attach_files.normalize_name(giao_vien)}"
    )
    # Có CA thì thêm vào key: 1 giáo viên dạy 2 ca trên cùng 1 xe trong 1
    # khóa (vd hạng nâng B-D2 và C-D2) có thể có định mức/HV khác nhau.
    ca = (ca or "").strip().upper()
    return f"{base}||{ca}" if ca else base


def load():
    if not STORE_FILE.exists():
        return {"overrides": {}, "so_hoc_vien": {}, "dieu_chinh": {}}
    data = json.loads(STORE_FILE.read_text(encoding="utf-8"))
    data.setdefault("overrides", {})
    data.setdefault("so_hoc_vien", {})
    data.setdefault("dieu_chinh", {})
    return data


def _save(data):
    SHARED_DATA_DIR.mkdir(exist_ok=True)
    STORE_FILE.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")


def find(overrides, ma_khoa, xe, giao_vien, ca=""):
    """Tra override của 1 (khóa, xe, giáo viên, ca) trong load()["overrides"]
    (đọc 1 lần rồi tra nhiều lần): ưu tiên mục RIÊNG ca đó, không có thì mục
    chung của giáo viên (không ghi ca - vd "Sửa định mức..." ở tab CẤP XĂNG)."""
    return overrides.get(_key(ma_khoa, xe, giao_vien, ca)) or overrides.get(_key(ma_khoa, xe, giao_vien))


def get_override(ma_khoa, xe, giao_vien):
    """-> {"tong_lit" HOẶC "dinh_muc", "ghi_chu", "updated_at"} hoặc None nếu
    (khóa, xe, giáo viên) này chưa bị sửa tay."""
    return load()["overrides"].get(_key(ma_khoa, xe, giao_vien))


def _set(ma_khoa, xe, giao_vien, field, value, ghi_chu, ca=""):
    data = load()
    data["overrides"][_key(ma_khoa, xe, giao_vien, ca)] = {
        "ma_khoa": ma_khoa, "xe": xe, "giao_vien": giao_vien, "ca": ca or "",
        field: float(value), "ghi_chu": ghi_chu.strip(),
        "updated_at": datetime.now().strftime("%d/%m/%Y %H:%M"),
    }
    _save(data)


def set_override(ma_khoa, xe, giao_vien, tong_lit, ghi_chu=""):
    """Tổng số lít cố định cho phần (khóa, xe, giáo viên) này."""
    _set(ma_khoa, xe, giao_vien, "tong_lit", tong_lit, ghi_chu)


def set_dinh_muc_hv(ma_khoa, xe, giao_vien, dinh_muc, ghi_chu="", ca=""):
    """Định mức lít/học viên riêng cho phần (khóa, xe, giáo viên, ca) này."""
    _set(ma_khoa, xe, giao_vien, "dinh_muc", dinh_muc, ghi_chu, ca)


def clear_override(ma_khoa, xe, giao_vien, ca=None):
    """ca=None: bỏ MỌI override của (khóa, xe, giáo viên) - kể cả riêng từng
    ca (nút "Dùng định mức gốc" ở tab CẤP XĂNG). Có ca: chỉ bỏ đúng mục của
    ca đó (xóa trống ô Định mức/HV ở tab ĐỊNH MỨC XĂNG)."""
    data = load()
    if ca is None:
        base = _key(ma_khoa, xe, giao_vien)
        for k in [k for k in data["overrides"] if k == base or k.startswith(base + "||")]:
            del data["overrides"][k]
    else:
        data["overrides"].pop(_key(ma_khoa, xe, giao_vien, ca), None)
    _save(data)


def co_ma(ma_khoa):
    data = load()
    return any(v.get("ma_khoa") == ma_khoa for muc in ("overrides", "so_hoc_vien", "dieu_chinh")
               for v in data[muc].values())


def chuyen(ma_cu, ma_moi, dich):
    """Chuyển mọi số sửa tay của khóa `ma_cu` sang `ma_moi`. dich(mục, xe, gv,
    ca) -> (xe, gv, ca) mới, None = bỏ. Chỗ mới đã có số thì giữ số đó."""
    data = load()
    doi = False
    for muc in ("overrides", "so_hoc_vien", "dieu_chinh"):
        cu = {k: v for k, v in data[muc].items() if v.get("ma_khoa") == ma_cu}
        for k in cu:
            del data[muc][k]
        for k, v in cu.items():
            kq = dich(muc, v.get("xe", ""), v.get("giao_vien", ""), v.get("ca", "") or "")
            if kq is not None:
                xe, gv, ca = kq
                data[muc].setdefault(_key(ma_moi, xe, gv, ca),
                                     {**v, "ma_khoa": ma_moi, "xe": xe, "giao_vien": gv, "ca": ca})
        doi = doi or bool(cu)
    if doi:
        _save(data)


# ---------------- số học viên sửa tay ----------------
def find_so_hoc_vien(so_hv_overrides, ma_khoa, xe, giao_vien, ca=""):
    """Tra số HV sửa tay trong load()["so_hoc_vien"] -> mục {"so_hoc_vien",
    ...} hoặc None. Ưu tiên mục riêng ca đó, không có thì mục chung."""
    return (so_hv_overrides.get(_key(ma_khoa, xe, giao_vien, ca))
            or so_hv_overrides.get(_key(ma_khoa, xe, giao_vien)))


def set_so_hoc_vien(ma_khoa, xe, giao_vien, ca, so_hoc_vien, ghi_chu=""):
    data = load()
    data["so_hoc_vien"][_key(ma_khoa, xe, giao_vien, ca)] = {
        "ma_khoa": ma_khoa, "xe": xe, "giao_vien": giao_vien, "ca": ca or "",
        "so_hoc_vien": int(so_hoc_vien), "ghi_chu": ghi_chu.strip(),
        "updated_at": datetime.now().strftime("%d/%m/%Y %H:%M"),
    }
    _save(data)


def clear_so_hoc_vien(ma_khoa, xe, giao_vien, ca=""):
    data = load()
    data["so_hoc_vien"].pop(_key(ma_khoa, xe, giao_vien, ca), None)
    data["so_hoc_vien"].pop(_key(ma_khoa, xe, giao_vien), None)
    _save(data)


# ---------------- điều chỉnh +/- lít (kèm lý do) ----------------
def find_dieu_chinh(dieu_chinh, ma_khoa, xe, giao_vien, ca=""):
    """Tra điều chỉnh trong load()["dieu_chinh"] -> {"lit", "ghi_chu", ...}
    hoặc None. Ưu tiên mục riêng ca đó, không có thì mục chung."""
    return (dieu_chinh.get(_key(ma_khoa, xe, giao_vien, ca))
            or dieu_chinh.get(_key(ma_khoa, xe, giao_vien)))


def set_dieu_chinh(ma_khoa, xe, giao_vien, ca, lit, ghi_chu=""):
    data = load()
    data["dieu_chinh"].pop(_key(ma_khoa, xe, giao_vien), None)
    data["dieu_chinh"][_key(ma_khoa, xe, giao_vien, ca)] = {
        "ma_khoa": ma_khoa, "xe": xe, "giao_vien": giao_vien, "ca": ca or "",
        "lit": float(lit), "ghi_chu": (ghi_chu or "").strip(),
        "updated_at": datetime.now().strftime("%d/%m/%Y %H:%M"),
    }
    _save(data)


def clear_dieu_chinh(ma_khoa, xe, giao_vien, ca=""):
    data = load()
    data["dieu_chinh"].pop(_key(ma_khoa, xe, giao_vien, ca), None)
    data["dieu_chinh"].pop(_key(ma_khoa, xe, giao_vien), None)
    _save(data)
