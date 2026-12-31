"""Logic tab ĐIỀN FILE - TONGHOP - dựng lại sheet "TONGHOP" của sổ Excel
"Cấp nhiên liệu cho xe tập lái ... tổng hợp" từ:
- Phân công khóa/xe/giáo viên + định mức (CapXangModel, gồm cả số sửa tay).
- Phiếu cấp xăng trong app (cap_xang_store) -> cột "Đã cấp".
- Hóa đơn sheet PETROLIMEX (đổ thật tại cây xăng) -> "Đổ tại cây xăng" +
  "Tổng tiền". File lấy tự động trong DuLieuGTCC\\Cấp Xăng.

Mỗi dòng = 1 cặp (khóa, xe, giáo viên) - xe dạy 2 ca cùng 1 giáo viên gộp
1 dòng, 2 giáo viên khác nhau dùng chung xe thì 2 dòng. "Còn lại" = Tổng
định mức - Đổ tại cây xăng. Xe số tự động dùng chung cả khóa (XE_SO_TU_DONG,
không có trong phân công) có dòng riêng "HỌC SỐ TĐ": định mức lít/HV của xe
x tổng học viên của khóa.

Sheet PETROLIMEX KHÔNG cùng bố cục cột trên mọi dòng (từ giữa sổ mất cột MST,
các cột số dịch trái 1 ô - công thức SUMPRODUCT trong Excel vì thế cộng
nhầm TIỀN thành số lít) - nên đọc theo NỘI DUNG từng dòng: tìm ô mặt hàng
(chứa "xăng"/"dầu"), 3 số ngay sau nó là giá, số lượng, tiền trước thuế
(kiểm tra giá x số lượng = tiền)."""
# Đọc file qua bộ nhớ (io.BytesIO): openpyxl read_only giữ file mở, không
# thay/xóa được file sổ sau đó.
import io
import re
import unicodedata
from functools import lru_cache
from datetime import date, datetime
from pathlib import Path

import attach_files
import cap_xang_store
import data_repo
import dinh_muc_override_store
import phan_cong
import xe_rieng

PETRO_SUBDIR = "Cấp Xăng"
PETRO_SHEET = "PETROLIMEX"
# Xe số tự động dùng chung cho cả khóa (học viên nào cũng tập) - không nằm
# trong phân công giáo viên/xe nên cần dòng riêng (như sheet TONGHOP cũ).
XE_SO_TU_DONG = {"43A27209", "43A27272"}
HANG_SO_TU_DONG = "HỌC SỐ TĐ"

# Kiểu ghép 1 hóa đơn/phiếu vào dòng tổng hợp.
GHEP_DUNG = "dung"          # đúng khóa + xe + giáo viên
GHEP_DOAN = "doan"          # phải đoán (mã lớp ghi sai/tắt, tên GV khác, xe thay thế)

_MAT_HANG_RE = re.compile(r"xăng|dầu|xang|dau", re.IGNORECASE)
_KHOA_SO_RE = re.compile(r"K(\d{4})")


def _nfc(text):
    return unicodedata.normalize("NFC", str(text or ""))


def _norm_lop(text):
    """'BK0926 ' -> 'BK0926'; 'NHDK1126(C-D)' -> 'NHDK1126'; bỏ khoảng trắng."""
    s = re.sub(r"\s+", "", _nfc(text)).upper()
    return re.sub(r"\(.*?\)$", "", s)


@lru_cache(maxsize=4096)
def _name_key(text):
    """Tên GV để so khớp: bỏ dấu (sổ hay gõ thiếu dấu: "Le Huỳnh Đức",
    "Nguyễn Van Lâm"), bỏ ghi chú trong ngoặc, viết hoa."""
    t = re.sub(r"\(.*?\)", " ", _nfc(text)).replace("đ", "d").replace("Đ", "D")
    t = "".join(ch for ch in unicodedata.normalize("NFD", t) if unicodedata.category(ch) != "Mn")
    return re.sub(r"\s+", " ", t).strip().upper()


def _to_date(value):
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    for fmt in ("%d/%m/%Y", "%d/%m/%y", "%Y-%m-%d"):
        try:
            return datetime.strptime(str(value or "").strip(), fmt).date()
        except ValueError:
            continue
    return None


# ---------------------------------------------------------------- file nguồn
def petro_dir():
    root = data_repo.data_root()
    return root / PETRO_SUBDIR if root else None


def _has_petro_sheet(path):
    import openpyxl
    try:
        wb = openpyxl.load_workbook(io.BytesIO(Path(path).read_bytes()), read_only=True)
        try:
            return PETRO_SHEET in wb.sheetnames
        finally:
            wb.close()
    except Exception:
        return False


def find_petrolimex_file():
    """File sổ cấp xăng CHÍNH (so_cap_xang.file_dang_dung) - app chỉ đọc/ghi đúng
    file này, KHÔNG lấy file mới sửa nhất trong thư mục (trước đây vậy nên
    từng đọc nhầm bản copy "..._Lai - Phương.xlsx" chỉ có 1 phần hóa đơn).
    None nếu chưa có file."""
    import so_cap_xang
    path = so_cap_xang.file_dang_dung()
    return path if path and path.is_file() else None


_cache = {}


def load_petrolimex(path, sheet=None, dong_tieu_de=1):
    """Đọc sheet PETROLIMEX -> list hóa đơn (dict). Cache theo (đường dẫn,
    giờ sửa, kích thước) - đọc lại khi file đổi. sheet: đọc sheet khác (file
    bảng kê tải về, có thể chưa có 3 cột GV/Khóa/Số phiếu -> để trống)."""
    import openpyxl
    path = Path(path)
    st = path.stat()
    key = (str(path), st.st_mtime, st.st_size, sheet, dong_tieu_de)
    if key in _cache:
        return _cache[key]
    wb = openpyxl.load_workbook(io.BytesIO(Path(path).read_bytes()), data_only=True, read_only=True)
    try:
        rows = list(wb[sheet or PETRO_SHEET].iter_rows(min_row=dong_tieu_de, values_only=True))
    finally:
        wb.close()
    out = phan_tich_hoa_don(rows, dong_tieu_de, co_dinh=not sheet)
    while len(_cache) >= 3:  # sổ tổng hợp + bảng kê đang điền
        _cache.pop(next(iter(_cache)))
    _cache[key] = out
    return out


def phan_tich_hoa_don(rows, dong_tieu_de, co_dinh):
    """rows: các dòng của sheet, dòng đầu là tiêu đề (dòng Excel số dong_tieu_de).
    co_dinh: không thấy tên cột GV/Khóa/Số phiếu thì lấy theo vị trí của sổ."""
    if not rows:
        return []
    header = [re.sub(r"\s+", " ", _nfc(h)).strip().lower() for h in rows[0]]

    def col(*keywords, default=None):
        for i, h in enumerate(header):
            if any(k in h for k in keywords):
                return i
        return default

    c_ngay = col("ngày hđ", default=0)
    c_so_hd = col("số hđ", default=1)
    c_ma_tc = col("mã tra cứu", default=9)
    c_bsx = col("bsx", "biển số", default=10)
    c_gv = col("gv", "giáo viên", default=11 if co_dinh else None)
    c_khoa = col("khóa", "khoá", default=12 if co_dinh else None)
    c_so_phieu = col("số phiếu", default=13 if co_dinh else None)

    def cell(r, i):
        return r[i] if i is not None and i < len(r) else None

    out = []
    for n, r in enumerate(rows[1:], start=dong_tieu_de + 1):
        ngay = _to_date(cell(r, c_ngay))
        if ngay is None:
            continue
        # Ô ngày gõ thiếu (vd "7") -> Excel hiểu thành 07/01/1900: vẫn tính
        # số lít, nhưng đánh dấu để báo và bỏ ra khi lọc theo ngày.
        ngay_sai = ngay.year < 2000
        hh = next((j for j in range(c_so_hd + 1, c_ma_tc)
                   if isinstance(cell(r, j), str) and _MAT_HANG_RE.search(r[j])), None)
        if hh is None:
            continue
        nums = [(j, r[j]) for j in range(hh + 1, c_ma_tc) if isinstance(cell(r, j), (int, float))]
        if len(nums) < 2:
            continue
        gia, so_luong = nums[0][1], nums[1][1]
        tien = nums[2][1] if len(nums) > 2 else gia * so_luong
        tong_tien = nums[-1][1] if len(nums) > 3 else tien
        bsx = _nfc(cell(r, c_bsx)).strip()
        out.append({
            "dong": n, "ngay": ngay, "ngay_sai": ngay_sai, "so_hd": _nfc(cell(r, c_so_hd)).strip(),
            "mat_hang": _nfc(r[hh]).strip(), "gia": gia, "so_luong": float(so_luong),
            "tong_tien": float(tong_tien or 0), "bsx": bsx,
            "xe": attach_files.normalize_plate(bsx),
            "gv": re.sub(r"\s+", " ", _nfc(cell(r, c_gv))).strip(),
            "khoa": re.sub(r"\s+", " ", _nfc(cell(r, c_khoa))).strip(),
            "so_phieu": _nfc(cell(r, c_so_phieu)).strip(),
            "ma_tc": _nfc(cell(r, c_ma_tc)).strip(),
        })
    return out


# ---------------------------------------------------------------- ghép dòng
class _Matcher:
    """Ghép 1 hóa đơn PETROLIMEX/phiếu cấp xăng vào dòng (mã khóa, xe, GV)."""

    def __init__(self, courses):
        self.courses = courses
        self.by_code = {c["ma_khoa"]: c for c in courses}
        self.by_lop = {}
        for c in courses:
            lop = _norm_lop(c.get("lop", ""))
            for k in {lop, lop.split(",")[0]}:
                self.by_lop.setdefault(k, []).append(c)

    @staticmethod
    def _plates(course):
        return {attach_files.normalize_plate(g.get("xe", "")) for g in course.get("groups", [])}

    @staticmethod
    def _teachers(course):
        return {_name_key(g.get("giao_vien", "")) for g in course.get("groups", [])}

    def course_of_lop(self, khoa_text, xe, gv_norm):
        """-> (course, kiểu ghép) hoặc (None, lý do)."""
        s = _norm_lop(khoa_text)
        if not s:
            return None, "Không ghi khóa"
        so_tu_dong = xe in XE_SO_TU_DONG
        for prefix in ("STĐ", "STD", "SĐT", "TĐ"):  # "học số tự động" ghi tắt
            if s.startswith(prefix):
                s, so_tu_dong = s[len(prefix):], True
                break
        exact = self.by_lop.get(s, [])
        if len(exact) == 1:
            return exact[0], GHEP_DUNG
        # Mã lớp ghi tắt/sai ("B0726", "HD2K1426", "B.01BK0726") hoặc khóa
        # tách L1/L2: lấy các khóa CÙNG SỐ "Kxxxx", chọn khóa có xe/giáo viên
        # này trong phân công (xe số tự động: khóa cùng chữ đầu hạng).
        m = _KHOA_SO_RE.search(s) or re.search(r"(\d{4})$", s)
        if not m:
            return None, f"Khóa '{khoa_text}' không có trong hệ thống"
        so = "K" + m.group(1)
        cands = exact or [c for c in self.courses if so in _norm_lop(c.get("lop", ""))]
        if so_tu_dong:
            head = re.sub(r"[^A-Z]", "", s.split(so)[0])[:1]
            hit = [c for c in cands if _norm_lop(c.get("lop", "")).startswith(head)] if head else []
        else:
            hit = [c for c in cands if xe in self._plates(c)]
            if len(hit) != 1:
                hit = [c for c in (hit or cands) if gv_norm in self._teachers(c)]
        if len(hit) == 1:
            return hit[0], GHEP_DOAN
        if not hit:
            return None, f"Khóa '{khoa_text}' không có trong hệ thống (hoặc xe/GV không thuộc khóa nào cùng số {so})"
        return None, f"Khóa '{khoa_text}' khớp nhiều khóa: " + ", ".join(c.get("lop", "") for c in hit)

    def row_key(self, course, xe, gv_norm):
        """Dòng (mã khóa, xe phân công, tên GV phân công) của 1 hóa đơn/phiếu
        đã biết khóa -> (key, kiểu ghép) hoặc (None, lý do)."""
        groups = course.get("groups", [])
        same_xe = [g for g in groups if attach_files.normalize_plate(g.get("xe", "")) == xe]
        same_gv = [g for g in groups if _name_key(g.get("giao_vien", "")) == gv_norm]
        both = [g for g in same_xe if g in same_gv]
        if both:
            g, kieu = both[0], GHEP_DUNG
        elif same_xe and len({_name_key(g.get("giao_vien", "")) for g in same_xe}) == 1:
            g, kieu = same_xe[0], GHEP_DOAN  # đúng xe, tên GV ghi khác
        elif same_gv:
            g, kieu = same_gv[0], GHEP_DOAN  # đúng GV, xe thay thế
        elif xe in XE_SO_TU_DONG:
            return (course["ma_khoa"], xe, ""), GHEP_DUNG
        else:
            return None, f"Xe/GV không thuộc phân công khóa {course.get('lop', '')}"
        return (course["ma_khoa"], g.get("xe", ""), g.get("giao_vien", "")), kieu


    def sibling_row_key(self, course, xe, gv_norm):
        """Sổ ghi nhầm lớp anh em cùng đợt (vd B.01K0726 <-> BK0726): tìm khóa
        KHÁC cùng số "Kxxxx" có xe/GV này trong phân công - chỉ nhận khi ra
        đúng 1 khóa. -> (key, course) hoặc (None, None)."""
        m = _KHOA_SO_RE.search(_norm_lop(course.get("lop", "")))
        if not m:
            return None, None
        so = "K" + m.group(1)
        found = []
        for c in self.courses:
            if c is course or so not in _norm_lop(c.get("lop", "")):
                continue
            key, kieu = self.row_key(c, xe, gv_norm)
            if key and key[2]:
                found.append((kieu, key, c))
        dung = [f for f in found if f[0] == GHEP_DUNG]
        pick = dung if dung else found
        if len(pick) == 1:
            return pick[0][1], pick[0][2]
        return None, None


def _hang_of(lop):
    m = re.match(r"^(.*?)K\d{4}", _norm_lop(lop))
    return m.group(1) if m else ""


def _ly_do_doan(h, course, key):
    """Vì sao hóa đơn phải ghép theo phỏng đoán (sổ ghi khác phân công ở đâu)."""
    parts = []
    if _norm_lop(h["khoa"]) != _norm_lop(course.get("lop", "")):
        parts.append(f"sổ ghi khóa '{h['khoa']}'")
    if key[2] and _name_key(h["gv"]) != _name_key(key[2]):
        parts.append(f"sổ ghi GV '{h['gv']}'" if h["gv"] else "sổ không ghi GV")
    if key[1] and h["xe"] != attach_files.normalize_plate(key[1]):
        parts.append(f"xe {h['bsx']} thay xe phân công")
    return ", ".join(parts) or "sổ ghi khác phân công"


def _ghi_chu(row):
    """Ghi chú những gì app TỰ ĐIỀN/TỰ ĐOÁN cho dòng (rỗng = số liệu khớp thẳng)."""
    notes = []
    if row["so_tu_dong"]:
        dm = row["dinh_muc"][0] if row["dinh_muc"] else None
        notes.append(f"Dòng {HANG_SO_TU_DONG} app tự tạo: Số HV = tổng HV cả khóa"
                     + (f", định mức {dm:g} lít/HV" if dm is not None else ""))
        if row["gv_tu_dien"]:
            notes.append("GV lấy theo phiếu/hóa đơn đầu tiên")
    if row["doan_chi_tiet"]:
        notes.append(f"App ghép {len(row['doan_chi_tiet'])} hóa đơn theo phỏng đoán: "
                     + "; ".join(row["doan_chi_tiet"]))
    if row["sua_tay"]:
        notes.append("Số HV/định mức đã sửa tay ở tab KHÓA HỌC")
    if row["tong"] is None:
        notes.append("Chưa có định mức - Tổng/Còn lại để trống")
    elif row["thieu_dinh_muc"]:
        notes.append("Một phần chưa có định mức - Tổng chỉ tính phần đã có")
    return ". ".join(notes)


def _in_range(d, tu, den, ngay_sai=False):
    if tu is None and den is None:
        return True
    return d is not None and not ngay_sai and (tu is None or d >= tu) and (den is None or d <= den)


def build(model, petro_rows, tu=None, den=None):
    """-> {"rows": [...], "chua_ghep": [hóa đơn + "ly_do"], "doan": [hóa đơn
    + "ghep_vao"], "phieu_chua_ghep": [phiếu + "ly_do"]}.
    tu/den (date|None): chỉ cộng phiếu/hóa đơn trong khoảng ngày đó."""
    matcher = _Matcher(model.courses)
    overrides = dinh_muc_override_store.load()["overrides"]
    rows = {}

    def new_row(course, xe, gv):
        return {
            "ma_khoa": course["ma_khoa"], "lop": course.get("lop", ""), "xe": xe, "giao_vien": gv,
            "hang": _hang_of(course.get("lop", "")), "den_ngay": course.get("den_ngay", ""),
            "trang_thai": model.status_of(course), "so_hoc_vien": 0, "dinh_muc": [], "tong": 0.0,
            "thieu_dinh_muc": False, "sua_tay": False, "da_cap": 0.0, "so_phieu": 0, "do_cay": 0.0,
            "tien": 0.0, "so_hd": 0, "nhien_lieu": set(), "doan": 0, "so_tu_dong": False,
            "doan_chi_tiet": [], "gv_tu_dien": False,
            # Từng lần cấp phiếu ("cap") / đổ tại cây xăng ("do") - tab QUÁ
            # TRÌNH CẤP XĂNG hiện theo ngày.
            "events": [],
        }

    for c in model.courses:
        for g in c.get("groups", []):
            key = (c["ma_khoa"], g.get("xe", ""), g.get("giao_vien", ""))
            row = rows.setdefault(key, new_row(c, *key[1:]))
            hv = g.get("so_hoc_vien", 0) or 0
            dm, _goc, ov = model.group_dinh_muc(c, g, overrides)
            row["so_hoc_vien"] += hv
            dieu_chinh = g.get("dieu_chinh_lit") or 0.0  # cột "Điều chỉnh" tab KHÓA HỌC
            row["sua_tay"] |= bool(ov) or bool(g.get("so_hoc_vien_sua_tay")) or bool(dieu_chinh)
            tong_co_dinh = (ov or {}).get("tong_lit")
            if tong_co_dinh is not None:
                row["tong"] += tong_co_dinh + dieu_chinh
            elif dm is not None:
                row["tong"] += dm * hv + dieu_chinh
            else:
                row["thieu_dinh_muc"] = True
            if dm is not None and dm not in row["dinh_muc"]:
                row["dinh_muc"].append(dm)

    def row_for_std(course, xe, gv_text):
        key = (course["ma_khoa"], xe, "")
        if key not in rows:
            row = new_row(course, xe, gv_text)
            row.update(hang=HANG_SO_TU_DONG, so_tu_dong=True, gv_tu_dien=bool(gv_text))
            hv = phan_cong.so_hv_lop(course.get("groups", []))
            dm, _ = model.lookup_dinh_muc(xe, "")
            row["so_hoc_vien"] = hv
            if dm is not None:
                row["dinh_muc"] = [dm]
                row["tong"] = dm * hv
            else:
                row["thieu_dinh_muc"] = True
            rows[key] = row
        elif not rows[key]["giao_vien"]:
            rows[key]["giao_vien"] = gv_text
            rows[key]["gv_tu_dien"] = bool(gv_text)
        return rows[key]

    # ---- phiếu trong app -> "Đã cấp"
    phieu_chua_ghep = []
    for p in cap_xang_store.load()["records"]:
        if not _in_range(_to_date(p.get("ngay_cap")), tu, den):
            continue
        course = matcher.by_code.get(p.get("ma_khoa", ""))
        xe = attach_files.normalize_plate(p.get("xe", ""))
        if course is None and p.get("ngoai_le"):
            phieu_chua_ghep.append({**p, "ly_do": "Phiếu cấp ở tab NGOẠI LỆ - không thuộc khóa nào"})
            continue
        if course is None:
            phieu_chua_ghep.append({**p, "ly_do": "Mã khóa không còn trong hệ thống"})
            continue
        key, kieu = matcher.row_key(course, xe, _name_key(model.ten_chuan(p.get("giao_vien", ""))))
        if key is None:
            phieu_chua_ghep.append({**p, "ly_do": kieu})
            continue
        row = row_for_std(course, xe, p.get("giao_vien", "")) if key[2] == "" else rows[key]
        row["da_cap"] += p.get("so_luong") or 0
        row["so_phieu"] += 1
        row["events"].append({
            "loai": "cap", "ngay": _to_date(p.get("ngay_cap")), "ngay_sai": False,
            "so": p.get("so_phieu") or "", "xe": p.get("xe", ""), "gv": p.get("giao_vien", ""),
            "mat_hang": p.get("mat_hang") or "", "lit": p.get("so_luong") or 0, "tien": 0,
            "ghi_chu": p.get("ghi_chu") or "",
        })
        if p.get("mat_hang"):
            row["nhien_lieu"].add(p["mat_hang"])

    # ---- hóa đơn PETROLIMEX -> "Đổ tại cây xăng" / "Tổng tiền"
    chua_ghep, doan = [], []
    for h in petro_rows:
        if not _in_range(h["ngay"], tu, den, h.get("ngay_sai")):
            continue
        ngoai_le = xe_rieng.ly_do_khong_ghep(h["bsx"])
        if xe_rieng.ten_cua(h["bsx"]):
            chua_ghep.append({**h, "ly_do": ngoai_le})
            continue
        h = {**h, "gv": model.ten_chuan(h["gv"])}
        gv_norm = _name_key(h["gv"])
        course, kieu = matcher.course_of_lop(h["khoa"], h["xe"], gv_norm)
        if course is None:
            ly_do = "Biển số ghi 'Can/Phuy'" if h["bsx"].upper() == "CAN/PHUY" else kieu
            chua_ghep.append({**h, "ly_do": ngoai_le if xe_rieng.lop_noi_bo(h["bsx"], h["khoa"]) else ly_do})
            continue
        key, kieu2 = matcher.row_key(course, h["xe"], gv_norm)
        if key is None:
            key, course2 = matcher.sibling_row_key(course, h["xe"], gv_norm)
            if key is None:
                chua_ghep.append({**h, "ly_do": ngoai_le or kieu2})
                continue
            course, kieu2 = course2, GHEP_DOAN
        row = row_for_std(course, h["xe"], h["gv"]) if key[2] == "" else rows[key]
        row["do_cay"] += h["so_luong"]
        row["tien"] += h["tong_tien"]
        row["so_hd"] += 1
        row["nhien_lieu"].add(h["mat_hang"])
        ev = {
            "loai": "do", "ngay": h["ngay"], "ngay_sai": h.get("ngay_sai", False),
            "so": h["so_hd"] + (f" (phiếu {h['so_phieu']})" if h.get("so_phieu") else ""),
            "xe": h["bsx"], "gv": h["gv"], "mat_hang": h["mat_hang"], "lit": h["so_luong"],
            "tien": h["tong_tien"], "ghi_chu": "",
        }
        row["events"].append(ev)
        if GHEP_DOAN in (kieu, kieu2):
            row["doan"] += 1
            ly_do = _ly_do_doan(h, course, key)
            ev["ghi_chu"] = f"App ghép theo phỏng đoán: {ly_do}"
            row["doan_chi_tiet"].append(f"dòng {h['dong']} ({ly_do})")
            doan.append({**h, "ghep_vao": f"{course.get('lop', '')} - {key[1]} - {key[2] or HANG_SO_TU_DONG} ({ly_do})",
                         "ly_do_doan": ly_do})

    out = []
    for row in rows.values():
        tong = None if row["thieu_dinh_muc"] and not row["tong"] else row["tong"]
        row["tong"] = tong
        row["con_lai"] = tong - row["do_cay"] if tong is not None else None
        row["nhien_lieu"] = ", ".join(sorted(row["nhien_lieu"]))
        row["co_so_lieu"] = bool(row["so_phieu"] or row["so_hd"])
        row["ghi_chu"] = _ghi_chu(row)
        out.append(row)
    out.sort(key=lambda r: (_to_date(r["den_ngay"]) or date.min, r["lop"], r["so_tu_dong"],
                            attach_files.given_name_sort_key(r["giao_vien"] or "")), reverse=False)
    return {"rows": out, "chua_ghep": chua_ghep, "doan": doan, "phieu_chua_ghep": phieu_chua_ghep}
