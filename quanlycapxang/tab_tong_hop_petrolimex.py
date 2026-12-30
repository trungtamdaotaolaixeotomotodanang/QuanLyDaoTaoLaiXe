"""Tab con TONGHOP của tab ĐIỀN FILE - tính sẵn và tạo sheet "TONGHOP" của sổ
Excel (nút "Tạo sheet TONGHOP", ghi bằng so_cap_xang.ghi_tonghop): mỗi dòng 1
cặp khóa + xe + giáo viên, so định mức với phiếu đã cấp trong app và số
lít đổ thật tại cây xăng (sheet PETROLIMEX). Logic ở tong_hop_petrolimex.py."""
from datetime import date, datetime

from PySide6.QtCore import QDate, Qt, Signal
from PySide6.QtGui import QColor
from PySide6.QtWidgets import (
    QAbstractItemView,
    QCheckBox,
    QComboBox,
    QDateEdit,
    QDialog,
    QFrame,
    QGroupBox,
    QHBoxLayout,
    QHeaderView,
    QLabel,
    QLineEdit,
    QMessageBox,
    QPushButton,
    QScrollArea,
    QSplitter,
    QTableWidget,
    QTabWidget,
    QVBoxLayout,
    QWidget,
)

import excel_export
import so_cap_xang as so
import tong_hop_petrolimex as th
from excel_filter import SORT_ROLE as _SORT_ROLE
from excel_filter import SortItem as _SortItem
from excel_filter import TableFilter, num_sort_key
from table_expand import add_expand_button

COLUMNS = [
    "Biển số", "GV quản lý", "Khóa học", "Mã khóa", "Hạng", "Nhiên liệu",
    "Ngày kết thúc", "Trạng thái", "Số HV", "Định mức (lít/HV)", "Tổng (lít)",
    "Đã cấp (lít)", "Đổ tại cây xăng (lít)", "Còn lại (lít)",
    "Tổng tiền (VNĐ)", "Số hóa đơn", "Ghi chú (app tự điền)",
]
(C_XE, C_GV, C_LOP, C_MA, C_HANG, C_NL, C_KT, C_TT, C_HV, C_DM, C_TONG,
 C_CAP, C_DO, C_CON, C_TIEN, C_SOHD, C_GHICHU) = range(len(COLUMNS))
HD_COLUMNS = ["Dòng sổ", "Ngày HĐ", "Số HĐ", "BSX", "GV (sổ ghi)", "Khóa (sổ ghi)",
              "Mặt hàng", "Số lượng (lít)", "Tổng tiền (VNĐ)"]
PHIEU_COLUMNS = ["Ngày cấp", "Giáo viên", "Khóa", "Xe", "Số lượng (lít)", "Lý do"]

_TRANG_THAI_TAT_CA = "Tất cả"
_TRANG_THAI = [_TRANG_THAI_TAT_CA, "Đang đào tạo", "Đã đào tạo", "Chưa đào tạo"]
_MAU_AM = QColor("#b3261e")       # còn lại âm (đổ vượt định mức)
_MAU_DOAN = QColor("#fff3b0")     # có hóa đơn ghép theo phỏng đoán
_MAU_STD = QColor("#e8f0fe")      # dòng xe số tự động


def _so(v):
    if v is None:
        return ""
    return f"{v:,.0f}".replace(",", ".") if abs(v) >= 1000 else f"{v:g}"


def _tien(v):
    return f"{v:,.0f}".replace(",", ".") if v else ""


def _table(columns):
    tbl = QTableWidget()
    tbl.col_filter = TableFilter(tbl)
    tbl.setColumnCount(len(columns))
    tbl.setHorizontalHeaderLabels(columns)
    tbl.setEditTriggers(QTableWidget.NoEditTriggers)
    tbl.setSelectionBehavior(QAbstractItemView.SelectRows)
    tbl.setAlternatingRowColors(True)
    tbl.verticalHeader().setVisible(False)
    tbl.setSortingEnabled(True)
    return tbl


def _begin_fill(tbl, n):
    """Đổ lại bảng nhanh: xóa hết dòng cũ + tắt tự giãn cột trong lúc đổ
    (để ResizeToContents thì MỖI ô thay đổi Qt lại đo lại cả cột - 400 dòng
    mất cả phút), giãn 1 lần ở _end_fill."""
    tbl.setUpdatesEnabled(False)
    tbl.setSortingEnabled(False)
    tbl.setRowCount(0)
    tbl.horizontalHeader().setSectionResizeMode(QHeaderView.Interactive)
    tbl.setRowCount(n)


def _end_fill(tbl, stretch_col=None):
    tbl.setSortingEnabled(True)
    tbl.resizeColumnsToContents()
    if stretch_col is not None:
        tbl.horizontalHeader().setSectionResizeMode(stretch_col, QHeaderView.Stretch)
    tbl.setUpdatesEnabled(True)
    tbl.col_filter.apply()


def _item(text, key=None, right=False):
    it = _SortItem(text)
    if key is not None:
        it.setData(_SORT_ROLE, key)
    if right:
        it.setTextAlignment(Qt.AlignRight | Qt.AlignVCenter)
    return it


def _date_key(text):
    d = th._to_date(text)
    return d.toordinal() if d else 0


class TongHopPetrolimexTab(QWidget):
    da_ghi = Signal()  # vừa tạo sheet TONGHOP trong file sổ

    def __init__(self, model, parent=None):
        super().__init__(parent)
        self.model = model
        self._file = None          # file PETROLIMEX đang dùng
        self.truoc_khi_ghi = lambda: True  # tab_dien_file gắn vào: hỏi nếu còn dòng chưa ghi
        self._hoa_don = []
        self._result = None
        self._build_ui()

    # ---------------- UI ----------------
    def _build_ui(self):
        top = QGroupBox("Tạo sheet TONGHOP")
        tv = QVBoxLayout(top)
        row = QHBoxLayout()
        self.btn_tao = QPushButton("Tạo sheet TONGHOP trong file")
        self.btn_tao.setObjectName("primary")
        self.btn_tao.setToolTip("Thay toàn bộ sheet TONGHOP trong file sổ bằng bảng app tính ở dưới.")
        self.btn_tao.clicked.connect(self._tao_sheet)
        row.addWidget(self.btn_tao)
        self.btn_xem = QPushButton("Xem sheet đang có trong file")
        self.btn_xem.clicked.connect(self._xem_sheet)
        row.addWidget(self.btn_xem)
        self.lbl_file = QLabel("Chưa đọc file PETROLIMEX.")
        self.lbl_file.setWordWrap(True)
        row.addWidget(self.lbl_file, 1)
        tv.addLayout(row)

        loc = QHBoxLayout()
        loc.addWidget(QLabel("Tìm:"))
        self.txt_tim = QLineEdit()
        self.txt_tim.setPlaceholderText("Biển số, giáo viên, khóa...")
        self.txt_tim.textChanged.connect(self._apply_filters)
        loc.addWidget(self.txt_tim, 1)
        loc.addWidget(QLabel("Trạng thái khóa:"))
        self.cbo_tt = QComboBox()
        self.cbo_tt.addItems(_TRANG_THAI)
        self.cbo_tt.currentIndexChanged.connect(self._apply_filters)
        loc.addWidget(self.cbo_tt)
        self.chk_ngay = QCheckBox("Chỉ tính phiếu/hóa đơn từ")
        self.chk_ngay.toggled.connect(self._on_date_changed)
        loc.addWidget(self.chk_ngay)
        today = QDate.currentDate()
        self.date_tu = QDateEdit(QDate(today.year(), today.month(), 1))
        self.date_den = QDateEdit(today)
        for d in (self.date_tu, self.date_den):
            d.setCalendarPopup(True)
            d.setDisplayFormat("dd/MM/yyyy")
            d.setEnabled(False)
            d.dateChanged.connect(self._on_date_changed)
        loc.addWidget(self.date_tu)
        loc.addWidget(QLabel("đến"))
        loc.addWidget(self.date_den)
        self.chk_an_trong = QCheckBox("Ẩn dòng chưa có phiếu/hóa đơn")
        self.chk_an_trong.setChecked(True)
        self.chk_an_trong.toggled.connect(self._apply_filters)
        loc.addWidget(self.chk_an_trong)
        tv.addLayout(loc)

        # ---- bảng chính
        main_box = QGroupBox("Tổng hợp theo xe + giáo viên (app tính sẵn)")
        mv = QVBoxLayout(main_box)
        hint = QLabel(
            "Còn lại = Tổng định mức − Đổ tại cây xăng. Chữ đỏ = đổ vượt định mức. Nền vàng = có hóa đơn ghép theo phỏng đoán "
            "(xem tab dưới). Nền xanh = xe số tự động dùng chung cả khóa."
        )
        hint.setWordWrap(True)
        hint.setStyleSheet("color: #5b6372;")
        mv.addWidget(hint)
        self.lbl_tong = QLabel("")
        self.lbl_tong.setStyleSheet("font-weight: 700;")
        self.lbl_tong.setWordWrap(True)
        mv.addWidget(self.lbl_tong)
        self.tbl = _table(COLUMNS)
        self.tbl.sortByColumn(C_KT, Qt.DescendingOrder)  # khóa kết thúc gần nhất lên đầu
        self.tbl.col_filter.extra_predicate = self._row_visible
        self.tbl.col_filter.changed.connect(self._update_totals)
        self.tbl.setMinimumHeight(220)
        mv.addWidget(self.tbl, 1)
        btn_mo_to = add_expand_button(self.tbl, "Tổng hợp theo xe + giáo viên")
        # Mở to + Xóa lọc cột + Xuất Excel chung 1 hàng.
        btns = QHBoxLayout()
        btns.addStretch()
        if btn_mo_to is not None:
            mv.removeWidget(btn_mo_to)
            btns.addWidget(btn_mo_to)
        self.btn_xoa_loc = QPushButton("Xóa lọc cột")
        self.btn_xoa_loc.clicked.connect(self.tbl.col_filter.clear_all)
        btns.addWidget(self.btn_xoa_loc)
        self.btn_xuat = QPushButton("Xuất ra file Excel riêng...")
        self.btn_xuat.clicked.connect(self._on_export)
        btns.addWidget(self.btn_xuat)
        mv.addLayout(btns)

        # ---- các danh sách cần xem lại
        self.tabs_xem = QTabWidget()
        self.tbl_chua_ghep = self._sub_table(HD_COLUMNS + ["Lý do chưa ghép"], "Hóa đơn chưa ghép")
        self.tbl_doan = self._sub_table(HD_COLUMNS + ["Đã ghép vào (lớp - xe - GV)"], "Ghép theo phỏng đoán")
        self.tbl_phieu = self._sub_table(PHIEU_COLUMNS, "Phiếu chưa ghép")
        for w in (self.tbl_chua_ghep, self.tbl_doan, self.tbl_phieu):
            self.tabs_xem.addTab(w._wrap, "")

        splitter = QSplitter(Qt.Vertical)
        splitter.addWidget(main_box)
        splitter.addWidget(self.tabs_xem)
        splitter.setStretchFactor(0, 3)
        splitter.setStretchFactor(1, 1)
        splitter.setChildrenCollapsible(False)

        content = QWidget()
        cv = QVBoxLayout(content)
        cv.addWidget(top)
        cv.addWidget(splitter, 1)
        content.setMinimumHeight(640)
        scroll = QScrollArea()
        scroll.setWidgetResizable(True)
        scroll.setFrameShape(QFrame.NoFrame)
        scroll.setWidget(content)
        root = QVBoxLayout(self)
        root.setContentsMargins(0, 0, 0, 0)
        root.addWidget(scroll)

    def _sub_table(self, columns, title):
        wrap = QWidget()
        v = QVBoxLayout(wrap)
        v.setContentsMargins(0, 4, 0, 0)
        tbl = _table(columns)
        tbl.setMinimumHeight(120)
        v.addWidget(tbl, 1)
        add_expand_button(tbl, title)
        tbl._wrap = wrap
        tbl._title = title
        return tbl

    # ---------------- nạp dữ liệu ----------------
    def file_vua_ghi(self, path):
        self.dat_file(path)

    def dat_file(self, path):
        self._file = path
        for b in (self.btn_tao, self.btn_xem):
            b.setEnabled(path is not None)
        self.refresh()

    def refresh(self):
        """Gọi sau đồng bộ/đổi phiếu/định mức - tính lại ngay nếu tab đang
        hiện, không thì lúc mở tab (showEvent luôn tính lại: phiếu có thể
        vừa đổi ở tab khác; file Excel đã cache nên nhanh)."""
        if self.isVisible():
            self._reload()

    def showEvent(self, event):
        super().showEvent(event)
        self._reload()

    def _reload(self):
        try:
            self._hoa_don = th.load_petrolimex(self._file) if self._file else []
        except Exception as e:  # file đang mở dở/hỏng - vẫn hiện phần phiếu
            self._hoa_don = []
            self.lbl_file.setText(f"Không đọc được file PETROLIMEX: {e}")
        else:
            self.lbl_file.setText(self._file_text())
        self._recompute()

    def _file_text(self):
        if not self._file:
            return "Chưa có file sổ dùng được - xem khung trên cùng."
        hd = self._hoa_don
        ds = [h["ngay"] for h in hd if not h.get("ngay_sai")]
        ngay = f", từ {min(ds):%d/%m/%Y} đến {max(ds):%d/%m/%Y}" if ds else ""
        sai = [str(h["dong"]) for h in hd if h.get("ngay_sai")]
        if sai:
            ngay += f" - <span style='color:#b3261e'>ô Ngày HĐ ghi sai ở dòng {', '.join(sai)} (vẫn tính số lít)</span>"
        return (f"Tính từ sheet PETROLIMEX ({len(hd)} hóa đơn{ngay}, "
                f"{_so(sum(h['so_luong'] for h in hd))} lít, {_tien(sum(h['tong_tien'] for h in hd))} đ), "
                "phiếu cấp trong app và định mức ở tab ĐỊNH MỨC XĂNG/KHÓA HỌC.")

    def _on_date_changed(self, *_):
        on = self.chk_ngay.isChecked()
        self.date_tu.setEnabled(on)
        self.date_den.setEnabled(on)
        self._recompute()

    def _date_range(self):
        if not self.chk_ngay.isChecked():
            return None, None
        return self.date_tu.date().toPython(), self.date_den.date().toPython()

    def _recompute(self):
        tu, den = self._date_range()
        self._result = th.build(self.model, self._hoa_don, tu, den)
        self._fill_main(self._result["rows"])
        self._fill_hoa_don(self.tbl_chua_ghep, self._result["chua_ghep"], "ly_do")
        self._fill_hoa_don(self.tbl_doan, self._result["doan"], "ghep_vao")
        self._fill_phieu(self._result["phieu_chua_ghep"])

    # ---------------- bảng chính ----------------
    def _fill_main(self, rows):
        t = self.tbl
        _begin_fill(t, len(rows))
        for r, row in enumerate(rows):
            dm = row["dinh_muc"]
            dm_text = " / ".join(f"{d:g}" for d in dm)
            values = [
                (row["xe"], None, False),
                (row["giao_vien"], None, False),
                (row["lop"], None, False),
                (row["ma_khoa"], None, False),
                (row["hang"], None, False),
                (row["nhien_lieu"], None, False),
                (row["den_ngay"], _date_key(row["den_ngay"]), False),
                (row["trang_thai"], None, False),
                (str(row["so_hoc_vien"]), row["so_hoc_vien"], True),
                (dm_text, num_sort_key(dm[0] if dm else None), True),
                (_so(row["tong"]), num_sort_key(row["tong"]), True),
                (_so(row["da_cap"]), row["da_cap"], True),
                (_so(row["do_cay"]), row["do_cay"], True),
                (_so(row["con_lai"]), num_sort_key(row["con_lai"]), True),
                (_tien(row["tien"]), row["tien"], True),
                (str(row["so_hd"]), row["so_hd"], True),
                (row["ghi_chu"], None, False),
            ]
            for c, (text, key, right) in enumerate(values):
                it = _item(text, key, right)
                if row["so_tu_dong"]:
                    it.setBackground(_MAU_STD)
                if c == C_CON and row["con_lai"] is not None and row["con_lai"] < 0:
                    it.setForeground(_MAU_AM)
                elif c == C_DO and row["doan"]:
                    it.setBackground(_MAU_DOAN)
                    it.setToolTip(f"{row['doan']} hóa đơn ghép theo phỏng đoán - xem tab \"Ghép theo phỏng đoán\".")
                elif c == C_TONG and row["tong"] is None:
                    it.setToolTip("Chưa có định mức cho xe/giáo viên này.")
                elif c == C_DM and row["sua_tay"]:
                    it.setToolTip("Có số HV/định mức sửa tay cho khóa này (tab KHÓA HỌC).")
                elif c == C_GHICHU and row["ghi_chu"]:
                    it.setToolTip(row["ghi_chu"].replace(". ", ".\n"))
                if c == C_XE:
                    it.setData(Qt.UserRole, r)
                t.setItem(r, c, it)
        _end_fill(t)
        t.setColumnWidth(C_GHICHU, min(t.columnWidth(C_GHICHU), 420))
        self._update_totals()

    def _row_data(self, table_row):
        it = self.tbl.item(table_row, C_XE)
        idx = it.data(Qt.UserRole) if it else None
        return self._result["rows"][idx] if idx is not None else None

    def _row_visible(self, table_row):
        row = self._row_data(table_row)
        if row is None:
            return False
        tt = self.cbo_tt.currentText()
        if tt != _TRANG_THAI_TAT_CA and row["trang_thai"] != tt:
            return False
        if self.chk_an_trong.isChecked() and not row["co_so_lieu"]:
            return False
        needle = th._name_key(self.txt_tim.text())
        if needle:
            hay = th._name_key(" ".join([row["xe"], row["giao_vien"], row["lop"], row["ma_khoa"]]))
            if needle not in hay:
                return False
        return True

    def _apply_filters(self, *_):
        self.tbl.col_filter.apply()
        self._update_totals()

    def _visible_rows(self):
        return [self._row_data(r) for r in self.tbl.col_filter.visible_rows()]

    def _update_totals(self, *_):
        rows = [r for r in self._visible_rows() if r]
        tong = sum(r["tong"] or 0 for r in rows)
        cap = sum(r["da_cap"] for r in rows)
        do = sum(r["do_cay"] for r in rows)
        tien = sum(r["tien"] for r in rows)
        vuot = sum(1 for r in rows if r["con_lai"] is not None and r["con_lai"] < 0)
        res = self._result or {}
        self.lbl_tong.setText(
            f"{len(rows)} dòng - Tổng định mức {_so(tong)} lít · Đã cấp {_so(cap)} lít · "
            f"Đổ tại cây {_so(do)} lít · Còn lại {_so(tong - do)} lít · Tiền {_tien(tien) or 0} đ"
            + (f" · {vuot} dòng đổ vượt định mức" if vuot else "")
        )
        for tbl, key in ((self.tbl_chua_ghep, "chua_ghep"), (self.tbl_doan, "doan"),
                         (self.tbl_phieu, "phieu_chua_ghep")):
            n = len(res.get(key, []))
            self.tabs_xem.setTabText(self.tabs_xem.indexOf(tbl._wrap), f"{tbl._title} ({n})")

    # ---------------- bảng phụ ----------------
    def _fill_hoa_don(self, tbl, items, extra_key):
        _begin_fill(tbl, len(items))
        for r, h in enumerate(items):
            values = [
                (str(h["dong"]), h["dong"], True),
                ("(ngày sai)" if h.get("ngay_sai") else h["ngay"].strftime("%d/%m/%Y"), h["ngay"].toordinal(), False),
                (h["so_hd"], None, False), (h["bsx"], None, False), (h["gv"], None, False),
                (h["khoa"], None, False), (h["mat_hang"], None, False),
                (_so(h["so_luong"]), h["so_luong"], True), (_tien(h["tong_tien"]), h["tong_tien"], True),
                (h[extra_key], None, False),
            ]
            for c, (text, key, right) in enumerate(values):
                tbl.setItem(r, c, _item(text, key, right))
        _end_fill(tbl)

    def _fill_phieu(self, items):
        tbl = self.tbl_phieu
        _begin_fill(tbl, len(items))
        for r, p in enumerate(items):
            values = [
                (p.get("ngay_cap", ""), _date_key(p.get("ngay_cap")), False),
                (p.get("giao_vien", ""), None, False), (p.get("lop", "") or p.get("ma_khoa", ""), None, False),
                (p.get("xe", ""), None, False),
                (_so(p.get("so_luong") or 0), p.get("so_luong") or 0, True), (p["ly_do"], None, False),
            ]
            for c, (text, key, right) in enumerate(values):
                tbl.setItem(r, c, _item(text, key, right))
        _end_fill(tbl)

    # ---------------- nút ----------------
    def _tao_sheet(self):
        """Ghi sheet TONGHOP: đủ mọi khóa/xe đã có phiếu/hóa đơn hoặc đang đào
        tạo; đang lọc bảng thì hỏi ghi đủ hay chỉ các dòng đang hiện."""
        if self._file is None or not self.truoc_khi_ghi():
            return
        try:
            self._hoa_don = th.load_petrolimex(self._file)
        except Exception as e:
            QMessageBox.warning(self, "Không đọc được", str(e))
            return
        du = [r for r in th.build(self.model, self._hoa_don)["rows"]
              if r["co_so_lieu"] or r["trang_thai"] == "Đang đào tạo"]
        self._recompute()
        hien = [r for r in self._visible_rows() if r]
        theo_ngay = self.chk_ngay.isChecked()
        dang_loc = bool(theo_ngay or self.txt_tim.text().strip() or self.cbo_tt.currentIndex()
                        or self.tbl.col_filter.is_active())
        box = QMessageBox(QMessageBox.Question, "Tạo sheet TONGHOP",
                          "Thay TOÀN BỘ sheet TONGHOP trong file sổ bằng bảng app tính?\n"
                          "Còn lại = Tổng - Đổ tại cây xăng. Các ô là số, không còn công thức.\n\n"
                          f"Lưu vào file:\n{so.dich_ghi(self._file).name}\n\nFile gốc giữ nguyên, không bị sửa.", parent=self)
        b_du = box.addButton(f"Ghi đủ {len(du)} dòng", QMessageBox.AcceptRole)
        b_hien = None
        if dang_loc and hien:
            b_hien = box.addButton(f"Chỉ {len(hien)} dòng đang hiện", QMessageBox.ActionRole)
            box.setInformativeText("Bảng đang lọc" + (" theo khoảng ngày (số liệu chỉ tính trong khoảng đó)."
                                                       if theo_ngay else "."))
        b_huy = box.addButton("Hủy", QMessageBox.RejectRole)
        box.setDefaultButton(b_huy)
        box.setEscapeButton(b_huy)
        box.exec()
        chon = box.clickedButton()
        if chon is b_du:
            rows = du
        elif b_hien is not None and chon is b_hien:
            rows = hien
        else:
            return
        try:
            n, bak = so.ghi_tonghop(self._file, rows)
        except (so.SoCapXangError, OSError) as e:
            QMessageBox.warning(self, "Không ghi được", str(e))
            return
        self._file = so.dich_ghi(self._file)
        self.da_ghi.emit()
        excel_export.show_export_done(self, f"Đã tạo sheet TONGHOP với {n} dòng.\n\nĐã lưu vào file:\n{self._file}"
                                      + (f"\n\nBản trước đó đã sao lưu ở:\n{bak}" if bak else ""),
                                      str(self._file), title="Đã ghi file")

    def _xem_sheet(self):
        try:
            heads, rows = so.doc_tonghop(self._file)
        except Exception as e:
            QMessageBox.warning(self, "Không đọc được", str(e))
            return
        dlg = QDialog(self, Qt.Window)
        dlg.setWindowTitle("Sheet TONGHOP đang có trong file")
        dlg.resize(1200, 700)
        v = QVBoxLayout(dlg)
        v.addWidget(QLabel(f"{len(rows)} dòng. Ô \"(công thức)\" là ô Excel chưa tính lại - mở file bằng Excel để xem số."))
        tbl = _table(heads)
        _begin_fill(tbl, len(rows))
        for r, vals in enumerate(rows):
            for c, text in enumerate(vals):
                ngay = th._to_date(text) if c == 6 else None
                key = ngay.toordinal() if ngay else (num_sort_key(text) if c in (0, 7, 8, 9, 10, 11, 12, 13) else None)
                tbl.setItem(r, c, _item(text, key, c >= 7))
        _end_fill(tbl)
        v.addWidget(tbl, 1)
        dlg.exec()
        dlg.deleteLater()

    def _on_export(self):
        rows = [r for r in self._visible_rows() if r]
        if not rows:
            QMessageBox.information(self, "Không có dữ liệu", "Bảng đang trống (kiểm tra bộ lọc).")
            return
        folder = th.petro_dir()
        if folder is None:
            QMessageBox.warning(self, "Không có thư mục",
                                "Không tìm thấy thư mục DuLieuGTCC (phải nằm cùng cấp với thư mục phần mềm).")
            return
        path = excel_export.new_report_path(f"TONGHOP_{datetime.now():%d-%m-%Y_%Hh%M}.xlsx", folder)
        header = ["Stt"] + COLUMNS
        data = []
        for i, r in enumerate(rows, 1):
            data.append([
                i, r["xe"], r["giao_vien"], r["lop"], r["ma_khoa"], r["hang"], r["nhien_lieu"],
                th._to_date(r["den_ngay"]) or r["den_ngay"], r["trang_thai"], r["so_hoc_vien"],
                r["dinh_muc"][0] if len(r["dinh_muc"]) == 1 else " / ".join(f"{d:g}" for d in r["dinh_muc"]),
                r["tong"], r["da_cap"], r["do_cay"], r["con_lai"], r["tien"], r["so_hd"], r["ghi_chu"],
            ])
        tu, den = self._date_range()
        note = (f"Phiếu/hóa đơn từ {tu:%d/%m/%Y} đến {den:%d/%m/%Y}. " if tu else "") + (
            "Còn lại = Tổng - Đổ tại cây xăng. Dòng tô đỏ = đổ vượt định mức. "
            "Cột Ghi chú = những gì app tự điền/tự đoán, cần kiểm tra lại.")
        wb = excel_export.ReportWorkbook()
        wb.add_sheet("TONGHOP", header, data,
                     highlight=[r["con_lai"] is not None and r["con_lai"] < 0 for r in rows], sort_note=note)
        res = self._result
        hd_head = HD_COLUMNS
        for title, key, extra, label in (("Hóa đơn chưa ghép", "chua_ghep", "ly_do", "Lý do chưa ghép"),
                                         ("Ghép theo phỏng đoán", "doan", "ghep_vao", "Đã ghép vào")):
            if res[key]:
                wb.add_sheet(title, hd_head + [label], [
                    [h["dong"], h["ngay"], h["so_hd"], h["bsx"], h["gv"], h["khoa"], h["mat_hang"],
                     h["so_luong"], h["tong_tien"], h[extra]] for h in res[key]])
        if res["phieu_chua_ghep"]:
            wb.add_sheet("Phiếu chưa ghép", PHIEU_COLUMNS, [
                [th._to_date(p.get("ngay_cap")) or p.get("ngay_cap", ""), p.get("giao_vien", ""),
                 p.get("lop", ""), p.get("xe", ""), p.get("so_luong") or 0, p["ly_do"]]
                for p in res["phieu_chua_ghep"]])
        try:
            wb.save(path)
        except PermissionError:
            QMessageBox.warning(self, "Không lưu được", f"File đang mở trong Excel? Đóng file rồi thử lại:\n{path}")
            return
        excel_export.show_export_done(self, f"Đã tạo file mới với {len(rows)} dòng:\n{path}", path, title="Đã xuất")
