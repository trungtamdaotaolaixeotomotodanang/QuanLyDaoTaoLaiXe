"""File sổ cấp xăng CHÍNH. File GỐC không bao giờ bị app ghi: mọi lần ghi đều
ra file "<tên file gốc> - đã điền.xlsx" cùng thư mục (dich_ghi, chặn ngay ở
_save), có file đó rồi thì app đọc và điền tiếp trên nó. File gốc mặc định:
DuLieuGTCC\\Cấp Xăng\\Re_ Cấp nhiên liệu cho xe tập lái Phương thực hiện và
tổng hợp.xlsx (thư mục DuLieuGTCC là git repo dữ liệu chung, xem data_repo).
Người dùng đổi được sang file khác ở tab ĐIỀN FILE (set_main_file, nhớ riêng
từng máy) - file đó phải có đủ 3 sheet đúng tên, đúng cột (kiem_tra_file).

3 sheet app quản lý:
- PETROLIMEX (sheet 1): hóa đơn đổ tại cây xăng. App thêm hóa đơn mới từ
  file bảng kê Petrolimex (bỏ hóa đơn đã có theo "Mã tra cứu") và ghi 3 cột
  GV quản lý / Khóa / Số phiếu + cột "Ghi chú (app)" (xem ghi_petrolimex).
  KHÔNG đụng các cột gốc của hóa đơn.
- NLDACAP (sheet 2): sổ phiếu đã cấp - sửa/thêm từng dòng (ghi_sua_nldacap),
  hoặc ghi đè toàn bộ từ phiếu trong app (cap_xang_store, ghi_nldacap).
- TONGHOP (sheet 3): tổng hợp theo khóa/xe/giáo viên - app ghi đè từ
  tong_hop_petrolimex.build(), xem ghi_tonghop. "Còn lại" = Tổng - Đổ tại
  cây xăng.

Mỗi lần ghi: báo lỗi nếu file đã điền đang mở trong Excel, sao lưu bản đã điền
cũ (nếu có) vào quanlycapxang/sao_luu_so_cap_xang/ trước, rồi ghi ra file tạm và
thay file thật (không bao giờ để lại file ghi dở)."""
import glob
import io
import os
import re
import shutil
import unicodedata
from contextlib import contextmanager
from datetime import date, datetime
from pathlib import Path

import attach_files
import data_repo
import xe_rieng
from runtime_paths import app_dir

SO_SUBDIR = "Cấp Xăng"
SO_FILE_NAME = "Re_ Cấp nhiên liệu cho xe tập lái Phương thực hiện và tổng hợp.xlsx"
SHEET_HOA_DON = "PETROLIMEX"
SHEET_PHIEU = "NLDACAP"
SHEET_TONG_HOP = "TONGHOP"
NOTE_HEADER = "Ghi chú (app)"

BACKUP_DIR_NAME = "sao_luu_so_cap_xang"
_GIU_BAN_SAO_LUU = 40  # giữ ngần ấy bản sao lưu gần nhất

# Màu ô app tô ở sheet PETROLIMEX (giống tab ĐIỀN DỮ LIỆU cũ). Ô đúng thì bỏ
# màu - nhưng chỉ bỏ màu do app tô, không xóa màu người dùng tự tô.
FILL_HEX = {"tu_dien": "DBEAFE", "loi": "F8D0D0", "canh_bao": "FFF3B0", "thieu": "FFF1DC"}


class SoCapXangError(Exception):
    """Lỗi báo thẳng cho người dùng (file đang mở, thiếu sheet...)."""


# ---------------------------------------------------------------- đường dẫn
SETTINGS_NAME = "QuanLyCapXang"
_SETTINGS_KEY = "so_file"


def _settings():
    from PySide6.QtCore import QSettings

    return QSettings(SETTINGS_NAME, SETTINGS_NAME)


def default_file():
    """File sổ mặc định (có thể chưa tồn tại) - None nếu máy này không có
    thư mục DuLieuGTCC."""
    root = data_repo.data_root()
    return root / SO_SUBDIR / SO_FILE_NAME if root else None


def main_file():
    """File sổ GỐC đang chọn: file người dùng đã đổi (nếu có), không thì file mặc
    định. Có thể chưa tồn tại - nơi gọi tự báo, KHÔNG âm thầm quay về mặc định
    (dễ ghi nhầm file)."""
    chon = str(_settings().value(_SETTINGS_KEY, "") or "")
    return Path(chon) if chon else default_file()


def set_main_file(path):
    """Đổi file sổ gốc (None = về file mặc định), nhớ cho lần mở app sau."""
    st = _settings()
    if path is not None and la_file_da_dien(path):
        # Chọn nhầm file đã điền: hiểu là file gốc của nó (nếu còn).
        goc = Path(path).with_name(Path(path).stem[:-len(HAU_TO_DA_DIEN)] + Path(path).suffix)
        path = goc if goc.is_file() else path
    if path is None or Path(path) == default_file():
        st.remove(_SETTINGS_KEY)
    else:
        st.setValue(_SETTINGS_KEY, str(Path(path)))
    st.sync()


HAU_TO_DA_DIEN = " - đã điền"


def la_file_da_dien(path):
    return unicodedata.normalize("NFC", Path(path).stem).endswith(HAU_TO_DA_DIEN)


def dich_ghi(path):
    """File sẽ nhận nội dung khi "ghi" sổ `path` - không bao giờ là file gốc."""
    path = Path(path)
    return path if la_file_da_dien(path) else path.with_name(path.stem + HAU_TO_DA_DIEN + path.suffix)


def file_dang_dung():
    """File app đang đọc/điền: file đã điền nếu có, chưa có thì file gốc."""
    goc = main_file()
    if goc is None:
        return None
    dien = dich_ghi(goc)
    return dien if dien.is_file() else goc


def lam_lai_tu_goc():
    """Bỏ file đã điền (sao lưu trước) để điền lại từ file gốc -> bản sao lưu."""
    goc = main_file()
    dien = dich_ghi(goc)
    if not goc.is_file() or dien == goc:
        raise SoCapXangError(f"Không thấy file gốc:\n{goc}")
    check_writable(dien)
    bak = backup(dien, "lam_lai")
    dien.unlink()
    return bak


def la_file_mac_dinh():
    return main_file() == default_file()


def trong_kho_du_lieu(path):
    """File nằm trong DuLieuGTCC (được đẩy lên cho máy khác) hay không."""
    root = data_repo.data_root()
    return bool(root and path and Path(path).resolve().is_relative_to(root.resolve()))


def chu_ky(path):
    """Dấu nhận biết file có bị sửa từ lúc đọc hay không."""
    st = Path(path).stat()
    return st.st_mtime_ns, st.st_size


def backup_dir():
    return app_dir() / BACKUP_DIR_NAME


def format_plate(text):
    """'43A29325' -> '43A-293.25' (cách sổ ghi biển số). Biển số lạ giữ nguyên."""
    p = attach_files.normalize_plate(text)
    if re.fullmatch(r"\d{2}[A-Z]\d{5}", p):
        return f"{p[:3]}-{p[3:6]}.{p[6:]}"
    if re.fullmatch(r"\d{2}[A-Z]{2}\d{5}", p):
        return f"{p[:4]}-{p[4:7]}.{p[7:]}"
    return text or ""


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


def _header_key(text):
    return re.sub(r"\s+", " ", unicodedata.normalize("NFC", str(text or ""))).strip().lower()


# Tiêu đề (phần đầu) từng cột, đúng thứ tự - app ghi 2 sheet này theo VỊ TRÍ cột.
_COT_NLDACAP = (("số phiếu",), ("ngày cấp",), ("biển số",), ("gv", "giáo viên"), ("khóa", "khoá"),
                ("mặt hàng",), ("số lượng",))
_COT_TONGHOP = (("stt",), ("biển số",), ("gv", "giáo viên"), ("khóa", "khoá"), ("hạng",), ("loại xe",),
                ("ngày kết thúc",), ("số học viên",), ("định mức",), ("tổng",), ("đã cấp",), ("còn lại",),
                ("đổ tại cây",), ("tổng tiền",))


def _loi_vi_tri_cot(ws, mau):
    heads = [_header_key(c.value) for c in next(ws.iter_rows(min_row=1, max_row=1), ())]
    loi = []
    for i, ten in enumerate(mau):
        h = heads[i] if i < len(heads) else ""
        if not h.startswith(ten):
            loi.append(f"Sheet {ws.title}: cột {_col(i + 1)} phải là \"{ten[0].capitalize()}\" "
                       f"(đang là \"{h or 'trống'}\").")
    return loi


def kiem_tra_file(path):
    """File có dùng làm sổ được không -> list lỗi (rỗng = được): phải là
    .xlsx, có đủ 3 sheet ĐÚNG TÊN và đúng cột như file mẫu."""
    import openpyxl

    path = Path(path)
    if path.suffix.lower() != ".xlsx":
        return ["Phải là file Excel .xlsx."]
    if not path.is_file():
        return [f"Không thấy file: {path}"]
    try:
        wb = openpyxl.load_workbook(io.BytesIO(Path(path).read_bytes()), read_only=True)
    except Exception as e:
        return [f"Không đọc được file: {e}"]
    try:
        thieu = [s for s in (SHEET_HOA_DON, SHEET_PHIEU, SHEET_TONG_HOP) if s not in wb.sheetnames]
        if thieu:
            return [f"Không có sheet \"{s}\" (tên sheet phải đúng y như vậy)." for s in thieu]
        loi = []
        try:
            petrolimex_columns(wb[SHEET_HOA_DON])
        except SoCapXangError as e:
            loi.append(str(e))
        return loi + _loi_vi_tri_cot(wb[SHEET_PHIEU], _COT_NLDACAP) + _loi_vi_tri_cot(wb[SHEET_TONG_HOP], _COT_TONGHOP)
    finally:
        wb.close()


def _chac_dung_cot(ws, mau):
    loi = _loi_vi_tri_cot(ws, mau)
    if loi:
        raise SoCapXangError("File sổ không đúng mẫu, chưa ghi gì:\n" + "\n".join(loi))


# ---------------------------------------------------------------- ghi an toàn
def check_writable(path):
    path = Path(path)
    if not path.exists():
        raise SoCapXangError(f"Không thấy file sổ:\n{path}")
    try:
        with open(path, "r+b"):
            pass
    except PermissionError:
        raise SoCapXangError(
            f"File sổ đang mở trong Excel (hoặc chương trình khác) - đóng file rồi thử lại:\n{path}")


def backup(path, reason=""):
    """Chép file sổ hiện tại sang thư mục sao lưu -> đường dẫn bản sao."""
    path = Path(path)
    folder = backup_dir()
    folder.mkdir(parents=True, exist_ok=True)
    tag = re.sub(r"[^\w]+", "_", reason).strip("_")
    dest = folder / f"{path.stem}__{datetime.now():%Y%m%d_%H%M%S}{'_' + tag if tag else ''}{path.suffix}"
    shutil.copy2(path, dest)
    olds = sorted(folder.glob(f"{glob.escape(path.stem)}__*{path.suffix}"), key=lambda p: p.stat().st_mtime)
    for p in olds[:-_GIU_BAN_SAO_LUU]:
        try:
            p.unlink()
        except OSError:
            pass
    return dest


def _open_for_write(path):
    import openpyxl

    dich = dich_ghi(path)
    if dich.exists():
        if dich != Path(path):  # vd máy khác vừa gửi về - ghi từ file gốc sẽ đè mất
            raise SoCapXangError(f"Đã có file đã điền, chưa ghi gì - bấm Đọc lại rồi làm tiếp:\n{dich}")
        check_writable(dich)
    # Đọc từ bộ nhớ: openpyxl giữ file mở suốt lúc workbook còn sống ->
    # không thay được file thật khi lưu (xem _replace).
    with _bo_loc_la():
        return openpyxl.load_workbook(io.BytesIO(Path(path).read_bytes()))


@contextmanager
def _bo_loc_la():
    """openpyxl từ chối cả file nếu có bộ lọc kiểu "khác khoảng trắng" (Excel
    ghi bình thường) - giữ nguyên giá trị đó thay vì báo lỗi."""
    from openpyxl.worksheet.filters import CustomFilterValueDescriptor as D

    cu = D.__set__

    def dat(self, instance, value):
        try:
            cu(self, instance, value)
        except ValueError:
            instance.__dict__[self.name] = value

    D.__set__ = dat
    try:
        yield
    finally:
        D.__set__ = cu


def _save(wb, path, reason):
    """Ghi ra file đã điền (KHÔNG BAO GIỜ ghi file gốc): sao lưu bản cũ nếu
    có, ghi file tạm rồi thay thế. -> bản sao lưu, None nếu là lần đầu."""
    path = dich_ghi(path)
    bak = None
    if path.exists():
        check_writable(path)
        bak = backup(path, reason)
    # "~$" đầu tên: data_repo bỏ qua (không đưa file tạm lên git) nếu lỡ còn sót.
    tmp = path.with_name(f"~$app_{path.name}")
    try:
        wb.save(tmp)
        _replace(tmp, path)
    except PermissionError:
        raise SoCapXangError(f"Không ghi được (file đang mở?) - đóng file rồi thử lại:\n{path}")
    finally:
        if tmp.exists():
            try:
                tmp.unlink()
            except OSError:
                pass
    return bak


def _replace(tmp, path):
    """Thay file thật bằng file tạm. Trình diệt virus/lập chỉ mục của Windows
    hay giữ file vừa đổi trong chốc lát (đổi tên bị từ chối) - thử lại vài
    lần, cuối cùng chép đè nội dung (vẫn được khi chỉ bị giữ để đọc)."""
    import time

    for _ in range(6):
        try:
            os.replace(tmp, path)
            return
        except PermissionError:
            time.sleep(0.5)
    shutil.copyfile(tmp, path)


def _sheet(wb, name):
    if name not in wb.sheetnames:
        raise SoCapXangError(f"File sổ không có sheet \"{name}\".")
    return wb[name]


def _fill(hex_color):
    from openpyxl.styles import PatternFill

    if not hex_color:
        return PatternFill(fill_type=None)
    return PatternFill(fill_type="solid", start_color=hex_color, end_color=hex_color)


def _fill_hex(cell):
    f = cell.fill
    if f is None or f.fill_type != "solid":
        return None
    rgb = f.start_color.rgb if f.start_color is not None else None
    return rgb[-6:].upper() if isinstance(rgb, str) else None


def _clear_rows(ws, first_row):
    """Xóa trắng mọi ô (giá trị + định dạng riêng) từ dòng first_row trở xuống."""
    if ws.max_row >= first_row:
        ws.delete_rows(first_row, ws.max_row - first_row + 1)


# ---------------------------------------------------------------- PETROLIMEX
def petrolimex_columns(ws):
    """Chỉ mục cột (1-based) của sheet PETROLIMEX theo dòng tiêu đề 1."""
    heads = [_header_key(c.value) for c in next(ws.iter_rows(min_row=1, max_row=1), ())]

    def find(pred):
        return next((i + 1 for i, h in enumerate(heads) if h and pred(h)), None)

    cols = {
        "ngay": find(lambda h: h.startswith("ngày hđ")),
        "so_hd": find(lambda h: h.startswith("số hđ")),
        "mst": find(lambda h: h == "mst"),
        "hang": find(lambda h: h.startswith("hàng hóa")),
        "gia": find(lambda h: h.startswith("giá")),
        "so_luong": find(lambda h: h.startswith("số lượng")),
        "tien_ct": find(lambda h: h.startswith("tiền ch")),
        "thue": find(lambda h: h.startswith("tiền thuế")),
        "tong_tien": find(lambda h: h.startswith("tổng tiền")),
        "ma_tc": find(lambda h: "mã tra cứu" in h),
        "bsx": find(lambda h: h.startswith("bsx") or h.startswith("biển số")),
        "gv": find(lambda h: h.startswith("gv") or "giáo viên" in h),
        "khoa": find(lambda h: h.startswith("khóa") or h.startswith("khoá")),
        "so_phieu": find(lambda h: h.startswith("số phiếu")),
    }
    missing = [k for k in ("ngay", "ma_tc", "bsx", "gv", "khoa", "so_phieu") if cols[k] is None]
    if missing:
        raise SoCapXangError("Sheet PETROLIMEX thiếu cột: " + ", ".join(missing))
    note = find(lambda h: h == _header_key(NOTE_HEADER))
    cols["note"] = note or cols["so_phieu"] + 1
    return cols


def _ws_norm(v):
    return re.sub(r"\s+", " ", str(v if v is not None else "")).strip()


def _last_data_row(ws, col):
    for r in range(ws.max_row, 1, -1):
        if ws.cell(r, col).value not in (None, ""):
            return r
    return 1


def _so_phieu_value(text):
    text = str(text or "").strip()
    return int(text) if text.isdigit() and len(text) < 10 else text


def _dat_gia_tri(ws, row, col, value):
    """Ghi 1 ô; ô nằm trong vùng gộp (vd L278:N278 của sổ thật) thì tách vùng
    đó ra trước - ô bị gộp không nhận giá trị."""
    from openpyxl.cell.cell import MergedCell

    if isinstance(ws.cell(row, col), MergedCell):
        if value is None:
            return
        for rng in list(ws.merged_cells.ranges):
            if ws.cell(row, col).coordinate in rng:
                ws.unmerge_cells(str(rng))
    ws.cell(row, col).value = value


def ghi_petrolimex(path, updates):
    """updates: {số dòng Excel: {"gv", "khoa", "so_phieu", "note", "muc":
    {"gv": muc, "khoa": muc, "so_phieu": muc}}} (muc = khóa FILL_HEX hoặc
    "ok"). -> (số dòng đổi giá trị, đường dẫn bản sao lưu)."""
    wb = _open_for_write(path)
    ws = _sheet(wb, SHEET_HOA_DON)
    cols = petrolimex_columns(ws)
    ws.cell(1, cols["note"]).value = NOTE_HEADER
    app_fills = set(FILL_HEX.values())
    changed = 0
    for row, u in updates.items():
        doi = False
        for key in ("gv", "khoa", "so_phieu"):
            cell = ws.cell(row, cols[key])
            new = _so_phieu_value(u.get(key)) if key == "so_phieu" else (u.get(key) or "").strip()
            # Chỉ khác khoảng trắng/xuống dòng (app đọc gộp khoảng trắng) thì
            # giữ nguyên chữ người dùng đã gõ.
            if _ws_norm(cell.value) != _ws_norm(new):
                _dat_gia_tri(ws, row, cols[key], new if new != "" else None)
                cell = ws.cell(row, cols[key])
                doi = True
            muc = (u.get("muc") or {}).get(key)
            if muc in FILL_HEX:
                cell.fill = _fill(FILL_HEX[muc])
            elif _fill_hex(cell) in app_fills:
                cell.fill = _fill(None)
        _dat_gia_tri(ws, row, cols["note"], u.get("note") or None)
        changed += doi
    bak = _save(wb, path, "ghi_PETROLIMEX")
    return changed, bak


def ma_tra_cuu_da_co(path):
    """Tập "Mã tra cứu" (+ "Số HĐ" cho dòng không có mã) đã có trong sheet."""
    import openpyxl

    wb = openpyxl.load_workbook(io.BytesIO(Path(path).read_bytes()), read_only=True, data_only=True)
    try:
        ws = wb[SHEET_HOA_DON]
        rows = ws.iter_rows(values_only=True)
        head = [_header_key(h) for h in next(rows, ())]
        i_ma = next((i for i, h in enumerate(head) if "mã tra cứu" in h), None)
        i_hd = next((i for i, h in enumerate(head) if h.startswith("số hđ")), None)
        out = set()
        for r in rows:
            ma = str(r[i_ma]).strip().upper() if i_ma is not None and i_ma < len(r) and r[i_ma] else ""
            hd = str(r[i_hd]).strip() if i_hd is not None and i_hd < len(r) and r[i_hd] else ""
            if ma:
                out.add(("ma", ma))
            elif hd:
                out.add(("hd", hd))
        return out
    finally:
        wb.close()


# Tên cột trong file bảng kê Petrolimex (vd BKeHDMST.xlsx) -> cột sổ.
_NGUON_COT = {
    "ngay": ("ngày hđ",), "so_hd": ("số hđ",), "mst": ("mst",), "hang": ("hàng hóa",),
    "gia": ("giá",), "so_luong": ("số lượng",), "tien_ct": ("tiền ch",), "thue": ("tiền thuế",),
    "tong_tien": ("tổng tiền",), "ma_tc": ("mã tra cứu",), "bsx": ("bsx", "biển số"),
    # Có khi file đã điền ở tab PETROLIMEX (tab_petrolimex.py).
    "gv": ("gv", "giáo viên"), "khoa": ("khóa", "khoá"), "so_phieu": ("số phiếu",),
}


def doc_bang_ke(path):
    """Đọc file bảng kê hóa đơn Petrolimex -> list dict theo khóa _NGUON_COT
    (chỉ dòng có ngày HĐ + mặt hàng + số lượng)."""
    import excel_validate

    sheets = excel_validate.list_sheets(path)
    for sheet in sheets:
        header_row = excel_validate.guess_header_row(path, sheet, max_scan=30)
        headers, rows, _nums = excel_validate.read_sheet(path, sheet, header_row)
        heads = [_header_key(h) for h in headers]
        idx = {}
        for key, kws in _NGUON_COT.items():
            # "Số HĐ gốc" đứng sau "Số HĐ" - lấy cột khớp ĐẦU TIÊN; "Ngày HĐ"
            # phải khớp đầu chuỗi (tránh "Ngày-giờ CTỪ").
            idx[key] = next((i for i, h in enumerate(heads)
                             if any(h == k or h.startswith(k) for k in kws)), None)
        if idx["ngay"] is None or idx["so_luong"] is None or idx["hang"] is None:
            continue
        out = []
        for r in rows:
            v = {k: (r[i] if i is not None and i < len(r) else None) for k, i in idx.items()}
            if _to_date(v["ngay"]) is None or not v["hang"] or not isinstance(v["so_luong"], (int, float)):
                continue
            v["ngay"] = datetime.combine(_to_date(v["ngay"]), datetime.min.time())
            out.append(v)
        if out:
            return out
    raise SoCapXangError("Không tìm thấy bảng hóa đơn (cần các cột Ngày HĐ, Hàng hóa dv, Số lượng...).")


def them_hoa_don(path, hoa_don):
    """Nối các hóa đơn (dict như doc_bang_ke) CHƯA có trong sheet PETROLIMEX
    vào cuối sheet. -> (số đã thêm, số bỏ qua vì đã có, bản sao lưu|None)."""
    da_co = ma_tra_cuu_da_co(path)
    moi, bo = [], 0
    seen = set()
    for h in hoa_don:
        ma = str(h.get("ma_tc") or "").strip().upper()
        key = ("ma", ma) if ma else ("hd", str(h.get("so_hd") or "").strip())
        if key in da_co or key in seen:
            bo += 1
            continue
        seen.add(key)
        moi.append(h)
    if not moi:
        return 0, bo, None
    moi.sort(key=lambda h: (h["ngay"], str(h.get("so_hd") or "")))
    wb = _open_for_write(path)
    ws = _sheet(wb, SHEET_HOA_DON)
    _noi_hoa_don(ws, petrolimex_columns(ws), moi)
    bak = _save(wb, path, "them_hoa_don")
    return len(moi), bo, bak


def dua_dao_tao(path, sua, them):
    """Từ tab ĐÀO TẠO: sua = {mã tra cứu: {"ngay"/"bsx"/"gv"/"khoa"/"so_phieu": giá
    trị}} sửa hóa đơn đã có trong sheet PETROLIMEX (tìm theo mã, không theo số
    dòng), them = hóa đơn chưa có. -> (số đã sửa, số đã thêm, bản sao lưu)."""
    wb = _open_for_write(path)
    ws = _sheet(wb, SHEET_HOA_DON)
    cols = petrolimex_columns(ws)
    n, da_co = 0, set()
    for row in range(2, ws.max_row + 1):
        ma = _ws_norm(ws.cell(row, cols["ma_tc"]).value)
        da_co.add(ma.upper())
        if ma in sua:
            for k, v in sua[ma].items():
                _dat_gia_tri(ws, row, cols[k], _so_phieu_value(v) if k == "so_phieu" else v)
                if k == "ngay":
                    ws.cell(row, cols[k]).number_format = "dd/mm/yyyy"
            n += 1
    moi = [h for h in them if str(h["ma_tc"]).upper() not in da_co]
    moi.sort(key=lambda h: (h["ngay"], str(h.get("so_hd") or "")))
    _noi_hoa_don(ws, cols, moi)
    return n, len(moi), _save(wb, path, "dua_dao_tao")


def _noi_hoa_don(ws, cols, moi):
    """Nối hóa đơn (dict theo khóa _NGUON_COT) vào dưới dòng cuối."""
    row = _last_data_row(ws, cols["ngay"])
    for h in moi:
        row += 1
        for key in _NGUON_COT:
            col = cols.get(key)
            if col is None:
                continue
            val = h.get(key)
            if key == "so_hd" and val is not None:
                val = str(val).strip()
            elif key == "so_phieu":
                val = _so_phieu_value(val)
            cell = ws.cell(row, col)
            cell.value = val if val != "" else None
            if key == "ngay":
                cell.number_format = "dd/mm/yyyy"
            elif key in ("gia", "so_luong", "tien_ct", "thue", "tong_tien"):
                cell.number_format = "#,##0.###"


# ---------------------------------------------------------------- NLDACAP
PHIEU_COLUMNS = ("so_phieu", "ngay", "xe", "gv", "lop", "mat_hang", "so_luong",
                 "quyen", "ghi_chu", "phan_loai_so")


def phieu_rows(records):
    """Phiếu trong app -> dòng sheet NLDACAP (theo PHIEU_COLUMNS), sắp theo
    ngày cấp, khóa, xe."""
    out = []
    for p in records:
        out.append({
            "so_phieu": _so_phieu_value(p.get("so_phieu")),
            "ngay": _to_date(p.get("ngay_cap")),
            "xe": format_plate(xe_rieng.xe_cua_phieu(p)),
            "gv": p.get("giao_vien", "") or "",
            "lop": p.get("lop", "") or "",
            "mat_hang": p.get("mat_hang", "") or "",
            "so_luong": p.get("so_luong") or 0,
            "quyen": p.get("quyen", "") or "",
            "ghi_chu": p.get("ghi_chu", "") or "",
            "phan_loai_so": p.get("phan_loai_so", "") or "",
        })
    out.sort(key=lambda r: (r["ngay"] or date.min, r["lop"], r["xe"], str(r["so_phieu"])))
    return out


def tom_tat_nldacap(path):
    """Sheet NLDACAP hiện tại trong file -> (số dòng có dữ liệu, tổng lít)."""
    import openpyxl

    wb = openpyxl.load_workbook(io.BytesIO(Path(path).read_bytes()), read_only=True, data_only=True)
    try:
        ws = wb[SHEET_PHIEU]
        n, lit = 0, 0.0
        for r in ws.iter_rows(min_row=2, values_only=True):
            if len(r) < 7 or not (r[1] or r[2]):
                continue
            n += 1
            if isinstance(r[6], (int, float)):
                lit += r[6]
        return n, lit
    finally:
        wb.close()


def ghi_nldacap(path, records):
    """Ghi đè sheet NLDACAP bằng phiếu trong app. -> (số dòng, bản sao lưu)."""
    rows = phieu_rows(records)
    wb = _open_for_write(path)
    ws = _sheet(wb, SHEET_PHIEU)
    _chac_dung_cot(ws, _COT_NLDACAP)
    ncol = 11
    _clear_rows(ws, 2)
    for i, r in enumerate(rows, start=2):
        for j, key in enumerate(PHIEU_COLUMNS, start=1):
            val = r[key]
            cell = ws.cell(i, j)
            cell.value = val if val not in ("", None) else None
            if key == "ngay" and val:
                cell.number_format = "dd/mm/yyyy"
            elif key == "so_luong":
                cell.number_format = "#,##0.##"
    last = len(rows) + 1
    for tbl in ws.tables.values():
        end = max(last, 2)
        if tbl.totalsRowCount:
            tbl.ref = f"A1:{_col(ncol)}{end + 1}"
        else:
            tbl.ref = f"A1:{_col(ncol)}{end}"
        if tbl.autoFilter is not None:
            tbl.autoFilter.ref = f"A1:{_col(ncol)}{end}"
            tbl.autoFilter.filterColumn = []
            tbl.autoFilter.sortState = None
    bak = _save(wb, path, "ghi_NLDACAP")
    return len(rows), bak


def _chu(v):
    """Giá trị ô -> chữ hiện trong app (công thức giữ nguyên "=2*30")."""
    if v is None:
        return ""
    if isinstance(v, (datetime, date)):
        return f"{v:%d/%m/%Y}"
    if isinstance(v, float):
        return f"{v:g}"
    return _ws_norm(v)


_PHEP_TINH_RE = re.compile(r"=?\s*\d+(?:[.,]\d+)?(?:\s*[*xX+]\s*\d+(?:[.,]\d+)?)*")


def so_lit(text):
    """Số lít của 1 ô: '30', '30,5', '2x30', '=2*30+20' -> float; None nếu
    không phải số."""
    s = str(text or "").strip()
    if not _PHEP_TINH_RE.fullmatch(s):
        return None
    tong = 0.0
    for hang in s.lstrip("= ").replace(",", ".").lower().replace("x", "*").split("+"):
        tich = 1.0
        for t in hang.split("*"):
            tich *= float(t)
        tong += tich
    return tong


def _gia_tri_phieu(key, text):
    """Chữ trong app -> giá trị ghi vào ô sheet NLDACAP."""
    text = str(text or "").strip()
    if not text:
        return None
    if key == "so_phieu":
        return _so_phieu_value(text)
    if key == "ngay":
        d = _to_date(text)
        return datetime.combine(d, datetime.min.time()) if d else text
    if key == "xe":
        return format_plate(text)
    if key == "so_luong":
        lit = so_lit(text)
        if lit is None:
            return text
        if re.search(r"[*xX+]", text):
            return "=" + re.sub(r"\s+", "", text.lstrip("= ")).replace(",", ".").lower().replace("x", "*")
        return int(lit) if lit == int(lit) else lit
    return text


def doc_nldacap(path):
    """Sheet NLDACAP -> [{"dong": số dòng Excel, <PHIEU_COLUMNS>: chữ}], bỏ
    dòng trống (sheet có nhiều quãng trống giữa các dòng)."""
    import openpyxl

    wb = openpyxl.load_workbook(io.BytesIO(Path(path).read_bytes()), read_only=True)
    try:
        out = []
        n = len(PHIEU_COLUMNS)
        for i, r in enumerate(wb[SHEET_PHIEU].iter_rows(min_row=2, max_col=n, values_only=True), start=2):
            vals = [_chu(v) for v in r] + [""] * (n - len(r))
            if any(vals):
                out.append({"dong": i, **dict(zip(PHIEU_COLUMNS, vals))})
        return out
    finally:
        wb.close()


def ghi_sua_nldacap(path, sua, them, xoa=()):
    """Sửa/thêm từng dòng sheet NLDACAP, KHÔNG đụng các dòng/ô khác.
    sua: {số dòng: {khóa PHIEU_COLUMNS: chữ mới}}; them: [dict theo
    PHIEU_COLUMNS] nối sau dòng cuối có dữ liệu; xoa: số dòng cần xóa trắng
    (không dồn dòng). -> bản sao lưu."""
    from copy import copy

    wb = _open_for_write(path)
    ws = _sheet(wb, SHEET_PHIEU)
    _chac_dung_cot(ws, _COT_NLDACAP)
    ncol = 11

    def dat(row, key, text):
        col = PHIEU_COLUMNS.index(key) + 1
        _dat_gia_tri(ws, row, col, _gia_tri_phieu(key, text))
        cell = ws.cell(row, col)
        if key == "ngay" and isinstance(cell.value, datetime):
            cell.number_format = "dd/mm/yyyy"

    for row, u in sua.items():
        for key, text in u.items():
            dat(row, key, text)
    for row in xoa:
        for c in range(1, ncol + 1):
            _dat_gia_tri(ws, row, c, None)
    if them:
        tbl = next(iter(ws.tables.values()), None)
        dong_tong = 0  # dòng tổng (totals row) của bảng Excel, 0 = không có
        if tbl is not None:
            end = int(re.search(r"(\d+)$", tbl.ref).group(1))
            dong_tong = end if tbl.totalsRowCount else 0
        last = max((_last_data_row_truoc(ws, c, dong_tong) for c in range(1, len(PHIEU_COLUMNS) + 1)), default=1)
        cuoi = last + len(them)
        if tbl is not None:
            can = cuoi + (1 if dong_tong else 0)
            if can > end:
                if dong_tong:
                    ws.move_range(f"A{end}:{_col(ncol)}{end}", rows=can - end)
                cot_cuoi = re.search(r":([A-Z]+)", tbl.ref).group(1)
                tbl.ref = f"A1:{cot_cuoi}{can}"
                if tbl.autoFilter is not None:
                    tbl.autoFilter.ref = f"A1:{cot_cuoi}{cuoi}"
        for i, r in enumerate(them, start=last + 1):
            for c in range(1, ncol + 1):  # cùng kiểu chữ/viền với dòng cuối
                if last > 1:
                    ws.cell(i, c)._style = copy(ws.cell(last, c)._style)
            for key in PHIEU_COLUMNS:
                if r.get(key):
                    dat(i, key, r[key])
    return _save(wb, path, "sua_NLDACAP")


def _last_data_row_truoc(ws, col, dong_tong):
    for r in range((dong_tong or ws.max_row + 1) - 1, 1, -1):
        if ws.cell(r, col).value not in (None, ""):
            return r
    return 1


def _col(n):
    from openpyxl.utils import get_column_letter

    return get_column_letter(n)


# ---------------------------------------------------------------- TONGHOP
TONG_HOP_HEADERS = (
    " Stt", "Biển số", "GV Quản lý", "Khóa học", "Hạng", "Loại xe", "Ngày kết thúc",
    "Số học viên", "Định mức", "Tổng", "Đã cấp", "Còn lại", "Đổ tại cây xăng", "Tổng tiền (VNĐ)",
)


def tong_hop_rows(rows):
    """Dòng tong_hop_petrolimex.build() -> list giá trị 14 cột sheet TONGHOP.
    Còn lại = Tổng - Đổ tại cây xăng."""
    out = []
    for i, r in enumerate(rows, start=1):
        dm = r["dinh_muc"]
        dinh_muc = dm[0] if len(dm) == 1 else (" / ".join(f"{d:g}" for d in dm) if dm else None)
        out.append([
            i, format_plate(r["xe"]), r["giao_vien"], r["lop"], r["hang"],
            None, _to_date(r["den_ngay"]), r["so_hoc_vien"], dinh_muc,
            r["tong"], r["da_cap"], r["con_lai"], r["do_cay"], r["tien"],
        ])
    return out


def ghi_tonghop(path, rows):
    """Ghi đè sheet TONGHOP (giá trị, không còn công thức). -> (số dòng, sao lưu)."""
    data = tong_hop_rows(rows)
    wb = _open_for_write(path)
    ws = _sheet(wb, SHEET_TONG_HOP)
    _chac_dung_cot(ws, _COT_TONGHOP)
    ncol = len(TONG_HOP_HEADERS)
    _clear_rows(ws, 2)
    for i, vals in enumerate(data, start=2):
        for j, val in enumerate(vals, start=1):
            cell = ws.cell(i, j)
            cell.value = val if val not in ("", None) else None
            if j == 7 and val:
                cell.number_format = "dd/mm/yyyy"
            elif j in (10, 11, 12, 13):
                cell.number_format = "#,##0.##"
            elif j == 14:
                cell.number_format = "#,##0"
    end = max(len(data) + 1, 2)
    for tbl in ws.tables.values():
        tbl.ref = f"A1:{_col(ncol)}{end}"
        if tbl.autoFilter is not None:
            tbl.autoFilter.ref = tbl.ref
            tbl.autoFilter.filterColumn = []
        # Bỏ công thức tự điền của bảng (Stt/Tổng/Đã cấp... nay là số app tính).
        for tc in tbl.tableColumns:
            tc.calculatedColumnFormula = None
    bak = _save(wb, path, "ghi_TONGHOP")
    return len(data), bak


def doc_tonghop(path):
    """Sheet TONGHOP đang có trong file -> (tiêu đề, các dòng có biển số/GV)
    dạng chữ. Ô công thức chưa được Excel tính lại hiện "(công thức)"."""
    import openpyxl

    wb_gt = openpyxl.load_workbook(io.BytesIO(Path(path).read_bytes()), read_only=True, data_only=True)
    wb_ct = openpyxl.load_workbook(io.BytesIO(Path(path).read_bytes()), read_only=True)
    try:
        ncol = len(TONG_HOP_HEADERS)
        gt = wb_gt[SHEET_TONG_HOP].iter_rows(max_col=ncol, values_only=True)
        ct = wb_ct[SHEET_TONG_HOP].iter_rows(max_col=ncol, values_only=True)
        heads = [_chu(v) for v in next(gt, ())]
        next(ct, None)
        rows = []
        for a, b in zip(gt, ct):
            if len(a) < 3 or not (a[1] or a[2]):
                continue
            rows.append([_chu(v) if v is not None or b[i] is None else "(công thức)" for i, v in enumerate(a)])
        return heads, rows
    finally:
        wb_gt.close()
        wb_ct.close()
