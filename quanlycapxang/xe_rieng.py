"""Xe NGOẠI LỆ (tab NGOẠI LỆ) - có cấp xăng nhưng không có trong phân công chính
thức - shared_data/xe_ngoai_le.json, đồng bộ qua git như phiếu:
- "rieng": xe riêng, không phải xe tập lái - không ghép với giáo viên/khóa nào;
- "noi_bo": xe chỉ dạy nội bộ ở trung tâm, Sở không quản lý - vẫn có thể ghi
  giáo viên/khóa, nhưng để trống khóa hay khóa không phân công xe này thì không
  coi là lỗi.

Repo công khai nên biển số XE RIÊNG không ghi ra file: chỉ lưu mã băm ("bam"),
phiếu của xe đó ghi NHAN thay biển số. Biển số thật nhớ ở từng máy (QSettings)
khi người dùng gõ vào hoặc gặp trong file sổ (ten_cua)."""
import hashlib
import json
import re
import uuid

import attach_files
from runtime_paths import app_dir

SHARED_DATA_DIR = app_dir().parent / "shared_data"
STORE_FILE = SHARED_DATA_DIR / "xe_ngoai_le.json"

RIENG, NOI_BO = "rieng", "noi_bo"
TEN_LOAI = {RIENG: "Xe riêng", NOI_BO: "Xe dạy nội bộ"}
NHAN = "Xe riêng"

# Có sẵn khi chưa có file (id cố định để các máy hiểu giống nhau).
_MAC_DINH = [
    {"id": "a-thanh", "loai": RIENG, "ten": "A Thanh", "ghi_chu": "",
     "bam": "a2cafcf48d031c9da2f2e572d272515c472f8366ca14bb2d550a366c9dd28132"},
    {"id": "43A27209", "loai": NOI_BO, "ten": "Nguyễn Văn Cường", "xe": "43A27209",
     "ghi_chu": "Xe số tự động, dùng chung cả khóa"},
]

_nho = {"chu_ky": None, "ds": [], "theo_xe": {}, "bien_so": {}}


def _bam(xe):
    return hashlib.sha256(f"capxang:{xe}".encode()).hexdigest()


# ---------------------------------------------------------------- danh sách xe
def ds():
    """-> [{"id", "loai", "ten", "ghi_chu", "xe" (nội bộ) | "bam" (riêng)}]"""
    st = STORE_FILE.stat() if STORE_FILE.exists() else None
    chu_ky = (str(STORE_FILE), st and st.st_mtime_ns, st and st.st_size)
    if _nho["chu_ky"] != chu_ky:
        _nho["ds"] = json.loads(STORE_FILE.read_text(encoding="utf-8"))["xe"] if st else [dict(m) for m in _MAC_DINH]
        _nho["theo_xe"], _nho["chu_ky"] = {}, chu_ky
    return _nho["ds"]


def _ghi(muc):
    SHARED_DATA_DIR.mkdir(exist_ok=True)
    STORE_FILE.write_text(json.dumps({"xe": muc}, ensure_ascii=False, indent=2), encoding="utf-8")
    _nho["chu_ky"] = None


def luu(loai, bien_so, ten, ghi_chu="", ma=None):
    """Thêm mới, hoặc sửa xe có id `ma` (bien_so trống = giữ biển số cũ). -> mục."""
    cu = theo_id(ma) if ma else None
    m = {"id": ma or uuid.uuid4().hex, "loai": loai, "ten": ten, "ghi_chu": ghi_chu}
    xe = attach_files.normalize_plate(bien_so) or (bien_so_cua(cu) if cu else "")
    if loai == NOI_BO:
        m["xe"] = xe
    else:
        m["bam"] = _bam(xe) if xe else cu["bam"]
        if xe:
            _nho_bien_so(m["bam"], xe)
    _ghi([m if x["id"] == ma else x for x in ds()] if cu else [*ds(), m])
    return m


def xoa(ma):
    _ghi([x for x in ds() if x["id"] != ma])


def theo_id(ma):
    return next((m for m in ds() if m["id"] == ma), None)


# ---------------------------------------------------------------- tra theo biển số
def tim(bien_so):
    """Mục ngoại lệ của biển số, None nếu là xe thường."""
    xe = attach_files.normalize_plate(str(bien_so or ""))
    if not xe:
        return None
    muc = ds()
    if xe not in _nho["theo_xe"]:
        bam = _bam(xe)
        m = next((m for m in muc if m.get("xe") == xe or m.get("bam") == bam), None)
        _nho["theo_xe"][xe] = m
        if m and m.get("bam"):
            _nho_bien_so(bam, xe)
    return _nho["theo_xe"][xe]


def ten_cua(bien_so):
    """Tên ghi ở cột GV quản lý nếu là XE RIÊNG, "" nếu không phải."""
    m = tim(bien_so)
    return m["ten"] if m and m["loai"] == RIENG else ""


def la_noi_bo(bien_so):
    m = tim(bien_so)
    return bool(m) and m["loai"] == NOI_BO


def lop_noi_bo(bien_so, khoa):
    """Xe dạy nội bộ ghi tên lớp tự đặt (hoặc để trống). Có 4 số như mã khóa
    ("STĐBK2826") mà app không nhận ra thì là gõ sai mã, vẫn phải báo lỗi."""
    return la_noi_bo(bien_so) and not re.search(r"\d{4}", str(khoa or ""))


def cac_xe_rieng():
    return [m for m in ds() if m["loai"] == RIENG]


def ly_do_khong_ghep(bien_so):
    """Vì sao hóa đơn của xe ngoại lệ không tính vào khóa, "" nếu xe thường."""
    m = tim(bien_so)
    if not m:
        return ""
    if m["loai"] == RIENG:
        return f"Xe riêng của {m['ten']} - không tính cho giáo viên/khóa nào"
    return "Xe dạy nội bộ (tab NGOẠI LỆ) - không thuộc phân công khóa nào"


# ---------------------------------------------------------------- biển số xe riêng
def _nho_bien_so(bam, xe):
    if _nho["bien_so"].get(bam) != xe:
        import so_cap_xang

        _nho["bien_so"][bam] = xe
        so_cap_xang._settings().setValue(f"xe_rieng/{bam}", xe)


def bien_so_cua(m):
    """Biển số (43A12345); "" nếu là xe riêng mà máy này chưa biết biển số."""
    if m.get("xe"):
        return m["xe"]
    bam = m.get("bam", "")
    if bam not in _nho["bien_so"]:
        import so_cap_xang

        xe = str(so_cap_xang._settings().value(f"xe_rieng/{bam}", "") or "")
        if xe:
            _nho["bien_so"][bam] = xe
    return _nho["bien_so"].get(bam, "")


def xe_cua_phieu(p):
    """Biển số thật của phiếu - phiếu xe riêng chỉ ghi NHAN (nếu máy này chưa
    biết biển số thì vẫn là NHAN)."""
    if p.get("xe") == NHAN:
        m = theo_id(p.get("ngoai_le"))
        return (bien_so_cua(m) if m else "") or NHAN
    return p.get("xe", "")


def phieu_cua(m, records):
    """Phiếu của 1 xe ngoại lệ: cấp ở tab NGOẠI LỆ + cấp theo khóa cho xe đó."""
    return [p for p in records if p.get("ngoai_le") == m["id"]
            or (m.get("xe") and attach_files.normalize_plate(p.get("xe", "")) == m["xe"])]


def dung_ten(gv, ten):
    """"A Thanh" / "ANH THANH" là một."""
    def chuan(t):
        chu = attach_files.normalize_name(t).replace(".", " ").split()
        return ["A" if c == "ANH" and i == 0 else c for i, c in enumerate(chu)]
    return chuan(gv) == chuan(ten)
