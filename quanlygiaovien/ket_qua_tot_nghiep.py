"""Đọc các lần TRƯỢT / VẮNG thi tốt nghiệp từ file "SỐ LƯỢNG THI ĐẠT TỐT
NGHIỆP ...xlsx" (sheet "TRƯỢT" và "VẮNG" - mỗi dòng là 1 lần trượt/vắng của
1 học viên; cột "Ghi chú" là ngày thi) để ghi vào báo cáo (tab TRA CỨU -
"Xuất báo cáo..."). Các học viên ĐÃ ĐẠT vẫn đọc ở sheet "TỔNGHỢP" như cũ
(convert_excel_to_json.load_ket_qua_thi).

Ghép theo (họ tên, ngày sinh) - CỐ Ý không theo mã khóa, cùng lý do với
load_ket_qua_thi (học viên bảo lưu thi ở khóa khác).
"""
import re
from datetime import date, datetime
from pathlib import Path

import ket_qua_sat_hach as kqsh

_SHEETS = {"TRUOT": "Trượt", "VANG": "Vắng"}
_COLS = {
    "ho_ten": ["HO VA TEN", "HO TEN"],
    "ngay_sinh": ["NGAY SINH"],
    "khoa": ["KHOA"],
    "noi_dung": ["NOI DUNG TRUOT", "NOI DUNG VANG", "NOI DUNG"],
    "ngay": ["GHI CHU", "NGAY THI", "NGAY"],
}
_DATE_RE = re.compile(r"\d{1,2}[/.\-]\d{1,2}[/.\-]\d{2,4}")


def _text(v):
    if v is None:
        return ""
    if isinstance(v, (datetime, date)):
        return v.strftime("%d/%m/%Y")
    if isinstance(v, float) and v == int(v):
        v = int(v)
    return " ".join(str(v).split())


def _ngay(v):
    """Ngày thi ở cột "Ghi chú": lấy phần ngày nếu có (chuẩn dd/mm/yyyy)."""
    t = _text(v)
    m = _DATE_RE.search(t)
    if not m:
        return t
    s = m.group(0).replace(".", "/").replace("-", "/")
    d, mo, y = s.split("/")
    if len(y) == 2:
        y = "20" + y
    return f"{int(d):02d}/{int(mo):02d}/{y}"


def _iter_sheets(path):
    """(tên sheet, các dòng) của những sheet TRƯỢT/VẮNG trong file."""
    if Path(path).suffix.lower() == ".xls":
        import xls_compat

        wb = xls_compat.load_workbook(path)
        for name, ws in zip(wb.sheetnames, wb.worksheets):
            if kqsh._fold(name).strip() in _SHEETS:
                yield name, list(ws.iter_rows(values_only=True))
        return
    import openpyxl

    # read_only: chỉ đọc đúng 2 sheet cần, không nạp cả chục sheet theo ngày
    # (load đầy đủ file này mất ~13 giây).
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    try:
        for name in wb.sheetnames:
            if kqsh._fold(name).strip() in _SHEETS:
                yield name, list(wb[name].iter_rows(values_only=True))
    finally:
        wb.close()


def _header(rows):
    for i, row in enumerate(rows[:15]):
        folded = [kqsh._fold(v) for v in row]
        cols = {}
        for key, names in _COLS.items():
            for c, h in enumerate(folded):
                if h in names and c not in cols.values():
                    cols[key] = c
                    break
        if "ho_ten" in cols and "ngay_sinh" in cols:
            return i, cols
    return None, None


_cache = {}


def load_truot_vang(paths):
    """Như _load_truot_vang nhưng nhớ kết quả theo (đường dẫn, ngày sửa,
    kích thước) các file - file to, mở mất hơn chục giây; không đổi thì lần
    xuất báo cáo sau dùng lại luôn."""
    sig = tuple(
        (str(p), Path(p).stat().st_mtime, Path(p).stat().st_size)
        for p in paths if p and Path(p).exists()
    )
    if sig not in _cache:
        _cache.clear()
        _cache[sig] = _load_truot_vang(paths)
    return _cache[sig]


def _load_truot_vang(paths):
    """Trả về (dict (họ tên, ngày sinh) -> list lần trượt/vắng sắp theo ngày,
    mỗi lần {loai: 'Trượt'/'Vắng', ngay, noi_dung, khoa}; cảnh báo)."""
    result, warnings, seen = {}, [], set()
    for p in paths:
        if not p or not Path(p).exists() or Path(p).name.startswith("~$"):
            continue
        try:
            sheets = list(_iter_sheets(p))
        except Exception as exc:
            warnings.append(f"Không đọc được sheet TRƯỢT/VẮNG trong {Path(p).name}: {exc}")
            continue
        for name, rows in sheets:
            loai = _SHEETS[kqsh._fold(name).strip()]
            h, cols = _header(rows)
            if h is None:
                warnings.append(f"Sheet '{name}' ({Path(p).name}): không thấy dòng tiêu đề Họ và tên/Ngày sinh.")
                continue
            get = lambda row, k: row[cols[k]] if k in cols and cols[k] < len(row) else None
            for row in rows[h + 1:]:
                ho_ten = _text(get(row, "ho_ten"))
                if not ho_ten:
                    continue
                key = kqsh.student_key(ho_ten, _text(get(row, "ngay_sinh")))
                lan = {
                    "loai": loai,
                    "ngay": _ngay(get(row, "ngay")),
                    "noi_dung": _text(get(row, "noi_dung")),
                    "khoa": _text(get(row, "khoa")),
                }
                # Cùng 1 lần có thể nằm ở 2 file (vd file gốc và bản "- Copy").
                dup = (key, lan["loai"], lan["ngay"], lan["noi_dung"])
                if dup in seen:
                    continue
                seen.add(dup)
                result.setdefault(key, []).append(lan)
    for lans in result.values():
        lans.sort(key=lambda l: kqsh._date_key(l["ngay"]))
    return result, warnings


def summarize(lans):
    """-> (số lần trượt, số lần vắng, ghi chú) cho báo cáo, vd ghi chú
    "Trượt 18/12/2026 (LT(LGTĐB)); Vắng 02/12/2026 (LT,TH)". Chưa có lần
    trượt/vắng nào -> (0, 0, "") - báo cáo để trống."""
    if not lans:
        return 0, 0, ""
    truot = sum(1 for l in lans if l["loai"] == "Trượt")
    vang = sum(1 for l in lans if l["loai"] == "Vắng")
    ghi_chu = "; ".join(
        f"{l['loai']} {l['ngay']}" + (f" ({l['noi_dung']})" if l["noi_dung"] else "")
        for l in lans
    )
    return truot, vang, ghi_chu
