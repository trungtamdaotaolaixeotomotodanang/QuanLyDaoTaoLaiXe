"""Tab TỔNG HỢP PETROLIMEX - thay sheet "TONGHOP" của sổ Excel: mỗi dòng 1
cặp khóa + xe + giáo viên, so định mức với phiếu đã cấp trong app và số
lít đổ thật tại cây xăng (sheet PETROLIMEX). Logic ở tong_hop_petrolimex.py."""
import os
from datetime import date, datetime

from PySide6.QtCore import QDate, Qt
from PySide6.QtGui import QColor
from PySide6.QtWidgets import (
    QAbstractItemView,
    QCheckBox,
    QComboBox,
    QDateEdit,
    QFileDialog,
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
    def __init__(self, model, parent=None):
        super().__init__(parent)
        self.model = model
        self._file = None          # file PETROLIMEX đang dùng
        self._file_chon_tay = None  # người dùng chọn file khác (chỉ trong phiên)
        self._hoa_don = []
        self._result = None
        self._dirty = True
        self._build_ui()

    # ---------------- UI ----------------
    def _build_ui(self):
        top = QGroupBox("Nguồn dữ liệu")
        tv = QVBoxLayout(top)
        row = QHBoxLayout()
        self.lbl_file = QLabel("Chưa đọc file PETROLIMEX.")
        self.lbl_file.setWordWrap(True)
        row.addWidget(self.lbl_file, 1)
        self.btn_doc_lai = QPushButton("Đọc lại")
        self.btn_doc_lai.clicked.connect(lambda: self._reload(force=True))
        row.addWidget(self.btn_doc_lai)
        self.btn_chon = QPushButton("Chọn file khác...")
        self.btn_chon.clicked.connect(self._on_chon_file)
        row.addWidget(self.btn_chon)
        self.btn_thu_muc = QPushButton("Mở thư mục")
        self.btn_thu_muc.clicked.connect(self._on_mo_thu_muc)
        row.addWidget(self.btn_thu_muc)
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
        main_box = QGroupBox("Tổng hợp theo xe + giáo viên (thay sheet TONGHOP)")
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
        btn_mo_to = add_expand_button(self.tbl, "Tổng hợp PETROLIMEX")
        # Mở to + Xóa lọc cột + Xuất Excel chung 1 hàng.
        btns = QHBoxLayout()
        btns.addStretch()
        if btn_mo_to is not None:
            mv.removeWidget(btn_mo_to)
            btns.addWidget(btn_mo_to)
        self.btn_xoa_loc = QPushButton("Xóa lọc cột")
        self.btn_xoa_loc.clicked.connect(self.tbl.col_filter.clear_all)
        btns.addWidget(self.btn_xoa_loc)
        self.btn_xuat = QPushButton("Xuất Excel TONGHOP...")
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
    def refresh(self):
        """Gọi sau đồng bộ/đổi phiếu/định mức - tính lại ngay nếu tab đang
        hiện, không thì lúc mở tab (showEvent luôn tính lại: phiếu có thể
        vừa đổi ở tab khác; file Excel đã cache nên nhanh)."""
        if self.isVisible():
            self._reload()

    def showEvent(self, event):
        super().showEvent(event)
        self._reload()

    def _reload(self, force=False):
        self._dirty = False
        try:
            path = self._file_chon_tay or th.find_petrolimex_file()
            if force:
                th._cache.clear()
            self._file = path
            self._hoa_don = th.load_petrolimex(path) if path else []
        except Exception as e:  # file đang mở dở/hỏng - vẫn hiện phần phiếu
            self._hoa_don = []
            self.lbl_file.setText(f"Không đọc được file PETROLIMEX: {e}")
        else:
            self.lbl_file.setText(self._file_text())
        self._recompute()

    def _file_text(self):
        if not self._file:
            folder = th.petro_dir()
            return ("Không tìm thấy file Excel có sheet PETROLIMEX trong "
                    f"{folder or 'DuLieuGTCC/' + th.PETRO_SUBDIR} - copy file sổ vào đó rồi bấm Đọc lại.")
        hd = self._hoa_don
        ds = [h["ngay"] for h in hd if not h.get("ngay_sai")]
        ngay = f", từ {min(ds):%d/%m/%Y} đến {max(ds):%d/%m/%Y}" if ds else ""
        sai = [str(h["dong"]) for h in hd if h.get("ngay_sai")]
        if sai:
            ngay += f" - <span style='color:#b3261e'>ô Ngày HĐ ghi sai ở dòng {', '.join(sai)} (vẫn tính số lít)</span>"
        nguon = "chọn tay" if self._file_chon_tay else "tự lấy file mới nhất"
        return (f"<b>{self._file.name}</b> ({nguon}) - {len(hd)} hóa đơn{ngay}, "
                f"{_so(sum(h['so_luong'] for h in hd))} lít, {_tien(sum(h['tong_tien'] for h in hd))} đ.")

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
    def _on_chon_file(self):
        start = str(self._file.parent if self._file else (th.petro_dir() or ""))
        path, _ = QFileDialog.getOpenFileName(self, "Chọn file sổ có sheet PETROLIMEX", start,
                                              "Excel Files (*.xlsx)")
        if not path:
            return
        from pathlib import Path
        if not th._has_petro_sheet(path):
            QMessageBox.warning(self, "Không có sheet PETROLIMEX", f"File này không có sheet \"{th.PETRO_SHEET}\".")
            return
        self._file_chon_tay = Path(path)
        self._reload(force=True)

    def _on_mo_thu_muc(self):
        folder = self._file.parent if self._file else th.petro_dir()
        if folder and folder.is_dir():
            os.startfile(str(folder))
        else:
            QMessageBox.information(self, "Không có thư mục", "Không tìm thấy thư mục DuLieuGTCC/Cấp Xăng.")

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
        box = QMessageBox(QMessageBox.Information, "Đã xuất",
                          f"Đã tạo file mới với {len(rows)} dòng:\n{path}", parent=self)
        btn_file = box.addButton("Mở file", QMessageBox.AcceptRole)
        btn_dir = box.addButton("Mở thư mục", QMessageBox.ActionRole)
        box.addButton("Đóng", QMessageBox.RejectRole)
        box.exec()
        if box.clickedButton() is btn_file:
            os.startfile(path)
        elif box.clickedButton() is btn_dir:
            os.startfile(os.path.dirname(path))
