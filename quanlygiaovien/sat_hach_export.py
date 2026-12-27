"""Tab KẾT QUẢ SÁT HẠCH - "Xuất Excel...": dialog chọn KỲ SÁT HẠCH (ngày sát
hạch) + GIÁO VIÊN rồi xuất theo mẫu "TRƯỜNG_GTCC_DS RỚT LẦN ĐẦU NGÀY_..._GVHD":

- Dòng 1 "Phụ lục I", dòng 2-3 tiêu đề "DANH SÁCH HỌC VIÊN THI KHÔNG ĐẠT LẦN
  ĐẦU VÀ GIÁO VIÊN PHỤ TRÁCH GIẢNG DẠY KỲ SÁT HẠCH ÔTÔ NGÀY dd/mm/yyyy",
  dòng 4 "(Kèm theo tờ trình số ...)", dòng 5 "GVLT : ... - MS : ...".
- Bảng: TT | HỌ VÀ TÊN | N.SINH | NƠI CƯ TRÚ | KHÓA | HẠNG | NỘI DUNG KHÔNG
  ĐẠT (LT/H/Đ) | GVHD | MÃ SỐ GV | GHI CHÚ - Times New Roman, kẻ ô, khổ
  ngang vừa 1 trang bề rộng, lặp dòng tiêu đề khi in.
- Sheet "GVHD RỚT HÌNH": các học viên rớt hình, gộp ô theo GVHD, cột GHI CHÚ
  = số học viên của GV đó.

Học viên rớt LÝ THUYẾT: GVHD ghi GIÁO VIÊN LÝ THUYẾT (GVLT) chọn trong dialog
(như file mẫu), các nội dung khác ghi giáo viên dạy xe trong biên chế.
Chỉ dùng trong app - file có thông tin cá nhân học viên."""
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, Side
from PySide6.QtCore import Qt
from PySide6.QtWidgets import (
    QCheckBox,
    QComboBox,
    QDialog,
    QDialogButtonBox,
    QFormLayout,
    QGroupBox,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QListWidget,
    QListWidgetItem,
    QMessageBox,
    QPushButton,
    QVBoxLayout,
)

import attach_files
import ket_qua_sat_hach as kqsh
import publish_data

LIST_LAN_DAU = "lan_dau"
LIST_KHONG_DAT = "khong_dat"
LIST_TAT_CA = "tat_ca"
LIST_BANG = "bang"
LIST_CHOICES = [
    ("Học viên không đạt LẦN ĐẦU (theo mẫu tờ trình)", LIST_LAN_DAU),
    ("Học viên không đạt (mọi lần thi: lần đầu + thi lại)", LIST_KHONG_DAT),
    ("Tất cả học viên dự thi (đạt + không đạt)", LIST_TAT_CA),
    ("Bảng đang hiển thị trên tab (dạng bảng lọc như cũ)", LIST_BANG),
]
CHUA_GHEP = "(Chưa ghép được với biên chế xe)"
_SETTINGS_KEY = "sat_hach_export"
DEFAULT_TO_TRINH = "(Kèm theo tờ trình số ...... /TTr-TTĐT ngày ...../...../.......)"

HEADERS = ["TT", "HỌ VÀ TÊN", "N.SINH", "NƠI CƯ TRÚ", "KHÓA", "HẠNG",
           "NỘI DUNG \nKHÔNG ĐẠT", "GVHD", "MÃ SỐ GV", "GHI CHÚ"]
_WIDTHS = {"A": 4.3, "B": 34.7, "C": 11.7, "D": 48.3, "E": 16.9, "F": 6.1,
           "G": 9.6, "H": 27.4, "I": 10.6, "J": 9.0}
_FONT = "Times New Roman"
_THIN = Side(style="thin")
_BORDER = Border(left=_THIN, right=_THIN, top=_THIN, bottom=_THIN)


# ---------------- chọn dữ liệu ----------------
def la_lan_dau(r):
    return "LAN DAU" in kqsh._fold(r.get("noi_dung", ""))


def noi_dung_khong_dat(r):
    """"LT" / "H" / "Đ" (môn rớt), "Vắng", hoặc "Đạt"."""
    if r["trang_thai"] == "Vắng":
        return "Vắng"
    if r["trang_thai"] == "Đạt":
        return "Đạt"
    parts = [ten for ten, k in (("LT", "lt"), ("H", "h"), ("Đ", "d")) if r.get(k) == "Rớt"]
    return ", ".join(parts) or "Rớt"


def select_records(records, ngay_sh, list_type, include_vang=False):
    out = []
    for r in records:
        if r["ngay_sh"] != ngay_sh:
            continue
        if list_type == LIST_TAT_CA:
            out.append(r)
            continue
        if r["trang_thai"] == "Đạt" or (r["trang_thai"] == "Vắng" and not include_vang):
            continue
        if list_type == LIST_LAN_DAU and not la_lan_dau(r):
            continue
        out.append(r)
    return out


def gvhd_of(r, gvlt="", lt_to_gvlt=True):
    """GV phụ trách: rớt lý thuyết -> GVLT (nếu có), không thì GV dạy xe
    (khóa mới nhất trong biên chế có học viên này)."""
    if lt_to_gvlt and gvlt and r.get("lt") == "Rớt":
        return gvlt
    return r["khoa"][-1]["giao_vien"] if r.get("khoa") else ""


def name_to_ma_gv(dsgv):
    return {attach_files.normalize_name(rec.get("ten", "")): ma for ma, rec in (dsgv or {}).items()}


def hang_ngan(hang):
    """Hạng ghi gọn như mẫu: "B.01" -> "B", "Cm" -> "C" (bỏ phần sau dấu chấm
    và chữ "m" thường ở cuối)."""
    h = (hang or "").strip().split(".")[0].strip()
    if len(h) > 1 and h.endswith("m"):
        h = h[:-1]
    return h


def _ma_so(ma):
    return int(ma) if ma and str(ma).isdigit() else (ma or "")


def _name_key(name):
    return tuple(kqsh._fold(x) for x in attach_files.given_name_sort_key(name or ""))


def build_rows(records, opts, dsgv):
    """-> list dict {ho_ten, ngay_sinh, noi_cu_tru, khoa, hang, noi_dung,
    gvhd, ma_gv} (đã lọc giáo viên), sắp theo TÊN học viên."""
    by_name = name_to_ma_gv(dsgv)
    teachers = set(opts.get("teachers") or [])
    rows = []
    for r in select_records(records, opts["ngay_sh"], opts["list_type"], opts.get("include_vang")):
        gv = gvhd_of(r, opts.get("gvlt", ""), opts.get("lt_to_gvlt", True))
        if teachers and (gv or CHUA_GHEP) not in teachers:
            continue
        rows.append({
            "ho_ten": r["ho_ten"],
            "ngay_sinh": r["ngay_sinh"],
            "noi_cu_tru": r.get("noi_cu_tru", ""),
            "khoa": r["khoa"][-1]["ma_khoa"] if r.get("khoa") else "",
            "hang": hang_ngan(r.get("hang", "")),
            "noi_dung": noi_dung_khong_dat(r),
            "gvhd": gv,
            "ma_gv": _ma_so(by_name.get(attach_files.normalize_name(gv))),
        })
    rows.sort(key=lambda x: (_name_key(x["ho_ten"]), kqsh._date_key(x["ngay_sinh"])))
    return rows


def teachers_of(records, ngay_sh, list_type, include_vang, gvlt, lt_to_gvlt):
    names = {
        gvhd_of(r, gvlt, lt_to_gvlt) or CHUA_GHEP
        for r in select_records(records, ngay_sh, list_type, include_vang)
    }
    return sorted(names, key=lambda n: (n == CHUA_GHEP, _name_key(n)))


# ---------------- ghi Excel theo mẫu ----------------
def _title(opts):
    ngay = opts["ngay_sh"]
    dau = {
        LIST_LAN_DAU: "DANH SÁCH HỌC VIÊN THI KHÔNG ĐẠT LẦN ĐẦU ",
        LIST_KHONG_DAT: "DANH SÁCH HỌC VIÊN THI KHÔNG ĐẠT ",
        LIST_TAT_CA: "DANH SÁCH KẾT QUẢ SÁT HẠCH CỦA HỌC VIÊN ",
    }[opts["list_type"]]
    return f"{dau}\nVÀ GIÁO VIÊN PHỤ TRÁCH GIẢNG DẠY KỲ SÁT HẠCH ÔTÔ NGÀY {ngay}"


def _write_sheet(ws, rows, opts, dsgv, gop_theo_gv=False):
    for col, w in _WIDTHS.items():
        ws.column_dimensions[col].width = w
    if gop_theo_gv:
        ws.column_dimensions["D"].width = 37.0
        ws.column_dimensions["J"].width = 12.3
    for r, h in {1: 16.8, 2: 20.25, 3: 20.25, 4: 16.8, 5: 33.0, 6: 54.0}.items():
        ws.row_dimensions[r].height = h

    ws.merge_cells("C1:H1")
    ws["C1"] = opts.get("phu_luc", "Phụ lục I")
    ws["C1"].font = Font(name=_FONT, size=13, bold=True)
    ws["C1"].alignment = Alignment(horizontal="center", vertical="center")
    ws.merge_cells("A2:J3")
    ws["A2"] = _title(opts)
    ws["A2"].font = Font(name=_FONT, size=14, bold=True)
    ws["A2"].alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.merge_cells("A4:J4")
    ws["A4"] = opts.get("to_trinh", "")
    ws["A4"].font = Font(name=_FONT, size=13)
    ws["A4"].alignment = Alignment(horizontal="center", vertical="center")
    ws.merge_cells("A5:J5")
    gvlt = opts.get("gvlt", "")
    if gvlt and not gop_theo_gv:
        ma = name_to_ma_gv(dsgv).get(attach_files.normalize_name(gvlt), "")
        ws["A5"] = f" GVLT : {gvlt}" + (f" - MS : {ma}" if ma else "") + "\n"
    ws["A5"].font = Font(name=_FONT, size=12)
    ws["A5"].alignment = Alignment(horizontal="right", vertical="center", wrap_text=True)

    headers = list(HEADERS)
    if opts["list_type"] == LIST_TAT_CA:
        headers[6] = "KẾT QUẢ /\nNỘI DUNG \nKHÔNG ĐẠT"
    for c, text in enumerate(headers, start=1):
        cell = ws.cell(row=6, column=c, value=text)
        cell.font = Font(name=_FONT, size=10, bold=True)
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = _BORDER

    first = 7
    for i, row in enumerate(rows):
        r = first + i
        ws.row_dimensions[r].height = 23.1
        values = [i + 1, row["ho_ten"], row["ngay_sinh"], row["noi_cu_tru"], row["khoa"],
                  row["hang"], row["noi_dung"], row["gvhd"], row["ma_gv"], ""]
        for c, val in enumerate(values, start=1):
            cell = ws.cell(row=r, column=c, value=val)
            cell.font = Font(name=_FONT, size=12)
            cell.border = _BORDER
            center = c in (1, 7, 9, 10)
            cell.alignment = Alignment(horizontal="center" if center else None,
                                       vertical="center", wrap_text=True)
    last = first + len(rows) - 1

    if gop_theo_gv and rows:
        # Gộp ô GVHD / MÃ SỐ GV / GHI CHÚ (= số học viên) theo từng GV liên tiếp.
        start = first
        for i in range(1, len(rows) + 1):
            if i == len(rows) or rows[i]["gvhd"] != rows[start - first]["gvhd"]:
                end = first + i - 1
                ws.cell(row=start, column=10, value=end - start + 1)
                if end > start:
                    for col in "HIJ":
                        ws.merge_cells(f"{col}{start}:{col}{end}")
                ws.cell(row=start, column=8).alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
                start = end + 1

    ws.auto_filter.ref = f"A6:J{max(last, 6)}"
    ws.print_title_rows = "6:6"
    ws.page_setup.orientation = "landscape"
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_margins.left = ws.page_margins.right = 0.2
    ws.page_margins.top = ws.page_margins.bottom = 0.5


def write_workbook(path, records, opts, dsgv):
    """Ghi file theo mẫu. -> (số dòng sheet chính, số dòng sheet rớt hình)."""
    rows = build_rows(records, opts, dsgv)
    wb = Workbook()
    ws = wb.active
    ws.title = "GVHD"
    _write_sheet(ws, rows, opts, dsgv)
    n_hinh = 0
    if opts.get("sheet_hinh", True) and opts["list_type"] != LIST_TAT_CA:
        hinh = [r for r in rows if "H" in r["noi_dung"].split(", ")]
        hinh.sort(key=lambda x: (_name_key(x["gvhd"]), _name_key(x["ho_ten"])))
        _write_sheet(wb.create_sheet("GVHD RỚT HÌNH"), hinh, opts, dsgv, gop_theo_gv=True)
        n_hinh = len(hinh)
    wb.save(path)
    return len(rows), n_hinh


# ---------------- dialog ----------------
class SatHachExportDialog(QDialog):
    """Chọn kỳ sát hạch, loại danh sách, giáo viên, GVLT, dòng tờ trình."""

    def __init__(self, records, dsgv, current_ngay=None, parent=None):
        super().__init__(parent)
        self.setWindowTitle("Xuất danh sách sát hạch (theo mẫu tờ trình)")
        self.resize(620, 720)
        self.records = records
        self.dsgv = dsgv or {}
        saved = publish_data.load_app_settings().get(_SETTINGS_KEY, {})
        v = QVBoxLayout(self)

        form = QFormLayout()
        self.cbo_ky = QComboBox()
        ngays = sorted({r["ngay_sh"] for r in records}, key=kqsh._date_key, reverse=True)
        for ngay in ngays:
            rs = [r for r in records if r["ngay_sh"] == ngay]
            dat = sum(1 for r in rs if r["trang_thai"] == "Đạt")
            rot = sum(1 for r in rs if r["trang_thai"] == "Rớt")
            vang = len(rs) - dat - rot
            self.cbo_ky.addItem(f"{ngay} - {dat} đạt, {rot} rớt" + (f", {vang} vắng" if vang else ""), ngay)
        if current_ngay:
            idx = self.cbo_ky.findData(current_ngay)
            if idx >= 0:
                self.cbo_ky.setCurrentIndex(idx)
        form.addRow("Kỳ sát hạch (ngày SH):", self.cbo_ky)
        self.cbo_list = QComboBox()
        for label, key in LIST_CHOICES:
            self.cbo_list.addItem(label, key)
        form.addRow("Danh sách:", self.cbo_list)
        self.chk_vang = QCheckBox("Kèm học viên VẮNG thi (nội dung ghi \"Vắng\")")
        self.chk_vang.setChecked(bool(saved.get("include_vang", False)))
        form.addRow("", self.chk_vang)

        self.cbo_gvlt = QComboBox()
        self.cbo_gvlt.setEditable(True)
        self.cbo_gvlt.setInsertPolicy(QComboBox.NoInsert)
        self.cbo_gvlt.addItem("")
        for name in sorted({rec.get("ten", "") for rec in self.dsgv.values() if rec.get("ten")},
                           key=_name_key):
            self.cbo_gvlt.addItem(name)
        self.cbo_gvlt.setCurrentText(saved.get("gvlt", ""))
        self.cbo_gvlt.setToolTip("Giáo viên lý thuyết - ghi ở dòng 5 \"GVLT : ... - MS : ...\".")
        form.addRow("GV lý thuyết (GVLT):", self.cbo_gvlt)
        self.chk_lt = QCheckBox("Học viên rớt LÝ THUYẾT: cột GVHD ghi GVLT (như mẫu)")
        self.chk_lt.setChecked(bool(saved.get("lt_to_gvlt", True)))
        form.addRow("", self.chk_lt)
        self.txt_phu_luc = QLineEdit(saved.get("phu_luc", "Phụ lục I"))
        form.addRow("Dòng 1:", self.txt_phu_luc)
        self.txt_to_trinh = QLineEdit(saved.get("to_trinh", DEFAULT_TO_TRINH))
        form.addRow("Dòng dưới tiêu đề:", self.txt_to_trinh)
        self.chk_hinh = QCheckBox("Thêm sheet \"GVHD RỚT HÌNH\" (gộp theo giáo viên, đếm số học viên)")
        self.chk_hinh.setChecked(bool(saved.get("sheet_hinh", True)))
        form.addRow("", self.chk_hinh)
        v.addLayout(form)

        self.box_gv = QGroupBox("Giáo viên (GVHD) - bỏ tick để không xuất học viên của giáo viên đó")
        gl = QVBoxLayout(self.box_gv)
        row = QHBoxLayout()
        self.txt_search = QLineEdit()
        self.txt_search.setPlaceholderText("Tìm giáo viên (gõ không dấu được)...")
        self.txt_search.setClearButtonEnabled(True)
        self.txt_search.textChanged.connect(self._on_search)
        row.addWidget(self.txt_search, 1)
        btn_all = QPushButton("Chọn hết")
        btn_all.clicked.connect(lambda: self._check_visible(True))
        btn_none = QPushButton("Bỏ chọn")
        btn_none.clicked.connect(lambda: self._check_visible(False))
        row.addWidget(btn_all)
        row.addWidget(btn_none)
        gl.addLayout(row)
        self.lst_gv = QListWidget()
        self.lst_gv.itemChanged.connect(self._update_count)
        gl.addWidget(self.lst_gv, 1)
        self.lbl_count = QLabel()
        gl.addWidget(self.lbl_count)
        v.addWidget(self.box_gv, 1)

        buttons = QDialogButtonBox(QDialogButtonBox.Ok | QDialogButtonBox.Cancel)
        buttons.button(QDialogButtonBox.Ok).setText("Xuất...")
        buttons.button(QDialogButtonBox.Cancel).setText("Hủy")
        buttons.accepted.connect(self._on_accept)
        buttons.rejected.connect(self.reject)
        v.addWidget(buttons)

        self._unchecked = set()  # GV người dùng đã bỏ tick (giữ khi danh sách đổi)
        for w in (self.cbo_ky, self.cbo_list):
            w.currentIndexChanged.connect(self._refresh_teachers)
        self.chk_vang.toggled.connect(self._refresh_teachers)
        self.chk_lt.toggled.connect(self._refresh_teachers)
        self.cbo_gvlt.currentTextChanged.connect(self._refresh_teachers)
        self._refresh_teachers()

    def _list_type(self):
        return self.cbo_list.currentData()

    def _refresh_teachers(self, *_):
        bang = self._list_type() == LIST_BANG
        for w in (self.cbo_ky, self.chk_vang, self.cbo_gvlt, self.chk_lt, self.txt_phu_luc,
                  self.txt_to_trinh, self.chk_hinh, self.box_gv):
            w.setEnabled(not bang)
        self.chk_vang.setEnabled(not bang and self._list_type() != LIST_TAT_CA)
        names = teachers_of(
            self.records, self.cbo_ky.currentData(), self._list_type(), self.chk_vang.isChecked(),
            self.cbo_gvlt.currentText().strip(), self.chk_lt.isChecked(),
        ) if not bang else []
        self.lst_gv.blockSignals(True)
        self.lst_gv.clear()
        for name in names:
            it = QListWidgetItem(name)
            it.setFlags(it.flags() | Qt.ItemIsUserCheckable)
            it.setCheckState(Qt.Unchecked if name in self._unchecked else Qt.Checked)
            self.lst_gv.addItem(it)
        self.lst_gv.blockSignals(False)
        self._on_search(self.txt_search.text())
        self._update_count()

    def _on_search(self, text):
        needle = kqsh._fold(text)
        for i in range(self.lst_gv.count()):
            it = self.lst_gv.item(i)
            it.setHidden(bool(needle) and needle not in kqsh._fold(it.text()))

    def _check_visible(self, checked):
        self.lst_gv.blockSignals(True)
        for i in range(self.lst_gv.count()):
            it = self.lst_gv.item(i)
            if not it.isHidden():
                it.setCheckState(Qt.Checked if checked else Qt.Unchecked)
        self.lst_gv.blockSignals(False)
        self._update_count()

    def _update_count(self, *_):
        self._unchecked = {
            self.lst_gv.item(i).text() for i in range(self.lst_gv.count())
            if self.lst_gv.item(i).checkState() != Qt.Checked
        } | (self._unchecked - {self.lst_gv.item(i).text() for i in range(self.lst_gv.count())})
        total = self.lst_gv.count()
        chon = len(self.selected_teachers())
        if self._list_type() == LIST_BANG:
            self.lbl_count.setText("Xuất đúng các dòng đang hiện trên bảng (theo bộ lọc và lọc cột ▼).")
        else:
            so_hv = len(build_rows(self.records, self._opts_base(), self.dsgv)) if total else 0
            self.lbl_count.setText(f"Đã chọn {chon}/{total} giáo viên - {so_hv} học viên sẽ được xuất.")

    def selected_teachers(self):
        return [
            self.lst_gv.item(i).text() for i in range(self.lst_gv.count())
            if self.lst_gv.item(i).checkState() == Qt.Checked
        ]

    def _opts_base(self):
        return {
            "ngay_sh": self.cbo_ky.currentData(),
            "list_type": self._list_type(),
            "include_vang": self.chk_vang.isChecked(),
            "gvlt": self.cbo_gvlt.currentText().strip(),
            "lt_to_gvlt": self.chk_lt.isChecked(),
            "phu_luc": self.txt_phu_luc.text().strip(),
            "to_trinh": self.txt_to_trinh.text().strip(),
            "sheet_hinh": self.chk_hinh.isChecked(),
            "teachers": self.selected_teachers(),
        }

    def _on_accept(self):
        if self._list_type() != LIST_BANG:
            if self.cbo_ky.currentData() is None:
                QMessageBox.warning(self, "Chưa có kỳ sát hạch", "Chưa có file kết quả sát hạch nào.")
                return
            if not self.selected_teachers():
                QMessageBox.warning(self, "Chưa chọn giáo viên", "Tick chọn ít nhất 1 giáo viên.")
                return
        settings = publish_data.load_app_settings()
        o = self._opts_base()
        settings[_SETTINGS_KEY] = {k: o[k] for k in
                                   ("include_vang", "gvlt", "lt_to_gvlt", "phu_luc", "to_trinh", "sheet_hinh")}
        publish_data.save_app_settings(settings)
        self.accept()

    def options(self):
        return self._opts_base()
