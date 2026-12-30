"""Đọc/ghi file bảng kê hóa đơn tải từ Petrolimex (vd "BKeHDMST (19).xlsx") cho
tab PETROLIMEX (tab_petrolimex.py). File/sheet do người dùng chọn, dòng tiêu đề
nằm đâu trong 30 dòng đầu cũng được.

Ghi ra "<tên file> - đã điền.xlsx" (so_cap_xang.dich_ghi - file tải về giữ
nguyên): thêm 3 cột GV quản lý / Khóa / Số phiếu vào SAU cột cuối cùng. Không ghi
đè cột "Hình thức hóa đơn"/"Số HĐ gốc" dù gần như trống (hóa đơn thay thế có
ghi ở đó). File này để sếp duyệt nên KHÔNG tô màu, không có cột Ghi chú (app)."""
import copy
import io
from pathlib import Path

import data_repo
import so_cap_xang as so

_CAN_CO = {"ngay": ("ngày hđ",), "hang": ("hàng hóa",), "so_luong": ("số lượng",),
           "ma_tc": ("mã tra cứu",), "bsx": ("bsx", "biển số")}
# Khóa -> (tiêu đề ghi ra - như file sổ mẫu, đầu tiêu đề để nhận lại, độ rộng cột)
_COT_DIEN = {
    "gv": ("GV Quản lý*\n(Tự nhập)", ("gv", "giáo viên"), 24),
    "khoa": ("Khóa*\n(Tự nhập)", ("khóa", "khoá"), 14),
    "so_phieu": ("Số phiếu*\n(Tự nhập)", ("số phiếu",), 12),
}


def _tim(heads, dau):
    return next((i + 1 for i, h in enumerate(heads) if h.startswith(dau)), None)


def file_moi_nhat():
    """File BKeHDMST*.xlsx mới nhất trong DuLieuGTCC\\Cấp Xăng (None nếu không có)."""
    root = data_repo.data_root()
    if not root:
        return None
    ds = [p for p in (root / so.SO_SUBDIR).glob("BKeHDMST*.xlsx") if not so.la_file_da_dien(p)]
    return max(ds, key=lambda p: p.stat().st_mtime, default=None)


def file_dang_dung(goc):
    """File đã điền nếu có, chưa có thì chính file tải về."""
    dien = so.dich_ghi(goc)
    return dien if dien.is_file() else Path(goc)


def cac_sheet(path):
    """-> {tên sheet: dòng tiêu đề, None nếu sheet không phải bảng kê hóa đơn}."""
    import openpyxl

    wb = openpyxl.load_workbook(io.BytesIO(Path(path).read_bytes()), read_only=True)
    try:
        out = {}
        for ws in wb.worksheets:
            out[ws.title] = None
            for i, row in enumerate(ws.iter_rows(min_row=1, max_row=30, values_only=True), start=1):
                heads = [so._header_key(v) for v in row]
                if all(_tim(heads, dau) for dau in _CAN_CO.values()):
                    out[ws.title] = i
                    break
        return out
    finally:
        wb.close()


def ghi(path, sheet, dong_tieu_de, dong):
    """dong: {số dòng Excel: {"gv", "khoa", "so_phieu"}} -> (số dòng đổi, bản sao lưu)."""
    from openpyxl.styles import Alignment
    from openpyxl.utils import get_column_letter

    wb = so._open_for_write(path)
    ws = so._sheet(wb, sheet)
    heads = [so._header_key(c.value) for c in ws[dong_tieu_de]]
    cot = {k: _tim(heads, dau) for k, (_t, dau, _r) in _COT_DIEN.items()}
    c_bsx = _tim(heads, _CAN_CO["bsx"])
    cuoi = max(c.column for row in ws.iter_rows() for c in row if c.value not in (None, ""))
    them = [k for k in _COT_DIEN if cot[k] is None]
    for k in them:
        cuoi += 1
        cot[k] = cuoi
        tieu_de, _dau, rong = _COT_DIEN[k]
        for r in range(dong_tieu_de, ws.max_row + 1):  # kẻ khung/phông như cột BSX
            mau, o = ws.cell(r, c_bsx), ws.cell(r, cuoi)
            if mau.has_style:
                o._style = copy.copy(mau._style)
            o.number_format = "General"
        o = ws.cell(dong_tieu_de, cuoi)
        o.value = tieu_de
        o.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        ws.column_dimensions[get_column_letter(cuoi)].width = rong
    if them:
        ws.row_dimensions[dong_tieu_de].height = 32
        if not ws.print_area:  # thêm cột rồi vẫn in vừa bề ngang 1 trang
            ws.page_setup.orientation = "landscape"
            ws.sheet_properties.pageSetUpPr = ws.sheet_properties.pageSetUpPr or _fit()
            ws.sheet_properties.pageSetUpPr.fitToPage = True
            ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, 0
            ws.print_title_rows = f"{dong_tieu_de}:{dong_tieu_de}"
    n = 0
    for r, v in dong.items():
        doi = False
        for k, c in cot.items():
            moi = so._so_phieu_value(v[k]) if k == "so_phieu" else v[k].strip()
            if so._ws_norm(ws.cell(r, c).value) != so._ws_norm(moi):
                so._dat_gia_tri(ws, r, c, moi if moi != "" else None)
                doi = True
        n += doi
    return n, so._save(wb, path, "dien_bang_ke")


def _fit():
    from openpyxl.worksheet.properties import PageSetupProperties

    return PageSetupProperties()
