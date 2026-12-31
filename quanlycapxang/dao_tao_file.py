"""Đọc/ghi các sheet "ĐÀO TẠO ..." của file NHIÊN LIỆU XĂNG SÁT HẠCH - ĐÀO TẠO.xlsx
cho tab ĐÀO TẠO (tab_dao_tao.py). Mỗi sheet là 1 kỳ nửa tháng, cột/dòng tiêu đề
mỗi sheet một khác nên dò theo tên cột.

Ghi ra "<tên file> - đã điền.xlsx" (so_cap_xang.dich_ghi), file gốc giữ nguyên,
chỉ ghi đúng các ô người dùng đã sửa."""
import io
import re
from datetime import date
from pathlib import Path

import data_repo
import so_cap_xang as so
import tong_hop_petrolimex as th

TEN_FILE = "NHIÊN LIỆU XĂNG SÁT HẠCH - ĐÀO TẠO.xlsx"
_COT = {"ngay": "ngày hđ", "so_hd": "số hđ", "so_luong": "số lượng", "ma_tc": "mã tra cứu", "bsx": ("bsx", "biển số"),
        "gv": ("gv", "giáo viên"), "khoa": ("khóa", "khoá"), "so_phieu": "số phiếu",
        "mst": "mst", "tien_ct": "tiền ch", "thue": "tiền thuế"}
_SUM_RE = re.compile(r"=\s*SUM\(\s*\$?[A-Z]+\$?(\d+)\s*:\s*\$?[A-Z]+\$?(\d+)\s*\)\s*$", re.I)


def file_mac_dinh():
    root = data_repo.data_root()
    return root / so.SO_SUBDIR / TEN_FILE if root else None


def la_sheet_dao_tao(ten):
    return th._name_key(ten).startswith("DAO TAO")


def ky_cua_sheet(ten):
    """'ĐÀO TẠO 30.10.2026' -> (16/10/2026, 31/10/2026); None nếu tên không có ngày."""
    m = re.search(r"(\d{1,2})[./-](\d{1,2})[./-](\d{4})", ten)
    if not m:
        return None
    d, t, n = map(int, m.groups())
    try:
        date(n, t, 1)
    except ValueError:
        return None
    if d <= 15:
        return date(n, t, 1), date(n, t, 15)
    sau = date(n + (t == 12), t % 12 + 1, 1)
    return date(n, t, 16), date.fromordinal(sau.toordinal() - 1)


def _cot(heads):
    out = {}
    for k, chu in _COT.items():
        chu = (chu,) if isinstance(chu, str) else chu
        out[k] = next((i for i, h in enumerate(heads) if any(c in h for c in chu)), None)
    return out


def _tim_tieu_de(rows):
    for i, r in enumerate(rows[:30]):
        c = _cot([so._header_key(v) for v in r])
        if all(c[k] is not None for k in ("ngay", "so_luong", "ma_tc", "bsx")):
            return i, c
    return None, None


def _co(r, i):
    return i is not None and i < len(r) and r[i] not in (None, "")


def _dong_tong(f_rows, dong_tieu_de, hoa_don, cot):
    """Kiểm tra dòng "Tổng cộng" cuối sheet -> câu báo lệch, "" nếu đúng."""
    i, r = next(((i, r) for i, r in reversed(list(enumerate(f_rows, start=1)))
                 if i > dong_tieu_de and any(th._name_key(str(v or "")).startswith("TONG CONG") for v in r[:4])), (0, None))
    if r is None:
        return "Sheet không có dòng Tổng cộng."
    sot = set()
    for v in r:
        m = _SUM_RE.match(v) if isinstance(v, str) else None
        if m:
            tu, den = int(m.group(1)), int(m.group(2))
            sot |= {h["dong"] for h in hoa_don if not tu <= h["dong"] <= den}
    if sot:
        tien = sum(h["tong_tien"] for h in hoa_don if h["dong"] in sot)
        return (f"Dòng Tổng cộng (dòng {i}) cộng thiếu dòng {', '.join(map(str, sorted(sot)))} - thiếu {tien:,.0f} đ. "
                "Sửa công thức trong Excel.")
    v = r[cot["so_luong"]] if cot["so_luong"] < len(r) else None
    lit = sum(h["so_luong"] for h in hoa_don)
    if isinstance(v, (int, float)) and abs(v - lit) > 0.01:
        return f"Dòng Tổng cộng (dòng {i}) ghi {v:,.0f} lít, cộng các hóa đơn được {lit:,.0f} lít."
    return ""


def doc(path):
    """-> (sheets, bo_qua). sheets: list {"ten", "tieu_de", "ky", "hoa_don",
    "khong_doc": [dòng có số HĐ/mã tra cứu mà app không đọc được], "tong": câu
    báo, "loi"}; bo_qua: tên sheet cũng là bảng hóa đơn nhưng tên không bắt đầu
    bằng "Đào Tạo" (trừ sheet sát hạch)."""
    import openpyxl

    du_lieu = io.BytesIO(Path(path).read_bytes())
    wb = openpyxl.load_workbook(du_lieu, read_only=True, data_only=True)
    wf = openpyxl.load_workbook(du_lieu, read_only=True)
    try:
        sheets, bo_qua = [], []
        for ws in wb.worksheets:
            ten = ws.title
            if not la_sheet_dao_tao(ten):
                dau = list(ws.iter_rows(max_row=30, values_only=True))
                if not th._name_key(ten).startswith("SAT HACH") and _tim_tieu_de(dau)[0] is not None:
                    bo_qua.append(ten)
                continue
            rows = list(ws.iter_rows(values_only=True))
            s = {"ten": ten, "tieu_de": None, "ky": ky_cua_sheet(ten), "hoa_don": [], "khong_doc": [], "tong": "", "loi": ""}
            sheets.append(s)
            i, cot = _tim_tieu_de(rows)
            thieu = [t for t, k in (("GV", "gv"), ("Khóa", "khoa"), ("Số phiếu", "so_phieu")) if i is not None and cot[k] is None]
            if i is None or thieu:
                s["loi"] = "Không thấy cột " + (", ".join(thieu) if thieu else "Ngày HĐ, Số lượng, Mã tra cứu, BSX") + "."
                continue
            s["tieu_de"] = i + 1
            s["hoa_don"] = [dict(h, sheet=ten) for h in th.phan_tich_hoa_don(rows[i:], i + 1, co_dinh=False)]
            for h in s["hoa_don"]:  # chỉ để chép sang file tổng hợp
                r = rows[h["dong"] - 1]
                h.update({k: r[cot[k]] if _co(r, cot[k]) else None for k in ("mst", "tien_ct", "thue")})
            da_doc = {h["dong"] for h in s["hoa_don"]}
            s["khong_doc"] = [n for n, r in enumerate(rows[i + 1:], start=i + 2)
                              if n not in da_doc and (_co(r, cot["ma_tc"]) or (_co(r, cot["so_hd"]) and _co(r, cot["bsx"])))
                              # dòng "Xác nhận cửa hàng..." dưới chân bảng
                              and sum(v not in (None, "") for v in r) >= 4]
            s["tong"] = _dong_tong(list(wf[ten].iter_rows(values_only=True)), i + 1, s["hoa_don"], cot)
        return sheets, bo_qua
    finally:
        wb.close()
        wf.close()


def ghi(path, sua):
    """sua: {tên sheet: {dòng: {khóa cột: chữ}}} - chỉ các ô đã sửa.
    -> (số dòng đổi, bản sao lưu)."""
    wb = so._open_for_write(path)
    n = 0
    for ten, dong in sua.items():
        ws = so._sheet(wb, ten)
        i, cot = _tim_tieu_de([[c.value for c in r] for r in ws.iter_rows(max_row=30)])
        if i is None:
            raise so.SoCapXangError(f"Sheet \"{ten}\" không còn đủ cột - bấm Đọc lại.")
        for r, o in dong.items():
            for k, v in o.items():
                if k == "ngay":
                    d = so._to_date(v)
                    v = d if d else v
                elif k == "so_phieu":
                    v = so._so_phieu_value(v)
                so._dat_gia_tri(ws, r, cot[k] + 1, v if v != "" else None)
                if k == "ngay" and not isinstance(v, str):
                    ws.cell(r, cot[k] + 1).number_format = "dd/mm/yyyy"
            n += 1
    return n, so._save(wb, path, "dao_tao")
