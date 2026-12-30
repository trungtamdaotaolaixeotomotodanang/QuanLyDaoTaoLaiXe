"""Bảng cảnh báo dùng chung cho tab CẢNH BÁO (toàn app) và ĐIỀN FILE - CẢNH
BÁO: lọc theo mức/loại, chọn dòng xem giải thích đầy đủ, xuất Excel."""
from datetime import datetime

from PySide6.QtCore import Qt, Signal
from PySide6.QtWidgets import (
    QAbstractItemView,
    QComboBox,
    QHBoxLayout,
    QHeaderView,
    QLabel,
    QLineEdit,
    QMessageBox,
    QPushButton,
    QTableWidget,
    QVBoxLayout,
    QWidget,
)

import canh_bao as cb
import excel_export
import so_cap_xang_logic as lg
import tong_hop_petrolimex as th
from dien_file_grid import _MAU, _MAU_CHU, fmt_so
from excel_filter import SORT_ROLE, SortItem, TableFilter
from fast_fill import fast_fill
from table_expand import add_expand_button

COT = ["Mức", "Loại cảnh báo", "Nằm ở", "Đang ghi", "App hiểu là / gợi ý", "Số dòng", "Số lít", "Các dòng",
       "Giải thích và cách sửa"]
_TAT_CA = "Tất cả"


class BangCanhBao(QWidget):
    mo = Signal(dict)      # bấm đúp/nút "Tới chỗ sửa": cảnh báo đang chọn
    chon_doi = Signal()

    def __init__(self, ten_file, parent=None):
        super().__init__(parent)
        self._ten_file = ten_file
        self._ds = []
        v = QVBoxLayout(self)
        v.setContentsMargins(0, 0, 0, 0)
        self.lbl = QLabel("")
        self.lbl.setWordWrap(True)
        self.lbl.setStyleSheet("font-weight: 700;")
        v.addWidget(self.lbl)
        self.hang = QHBoxLayout()  # nơi dùng chèn thêm nút vào đầu hàng
        self.btn_mo = QPushButton("Tới chỗ sửa")
        self.btn_mo.clicked.connect(self._mo_dang_chon)
        self.hang.addWidget(self.btn_mo)
        b = QPushButton("Xuất Excel...")
        b.clicked.connect(self._xuat)
        self.hang.addWidget(b)
        self.hang.addWidget(QLabel("Mức:"))
        self.cbo_muc = QComboBox()
        self.cbo_muc.addItem(_TAT_CA, None)
        for m in (cb.LOI, cb.CANH_BAO, cb.THIEU, cb.LUU_Y):
            self.cbo_muc.addItem(cb.TEN_MUC[m], m)
        self.hang.addWidget(self.cbo_muc)
        self.hang.addWidget(QLabel("Loại:"))
        self.cbo_loai = QComboBox()
        self.cbo_loai.setMinimumWidth(250)
        self.hang.addWidget(self.cbo_loai)
        self.txt = QLineEdit()
        self.txt.setPlaceholderText("Tìm tên, biển số, khóa...")
        self.txt.setClearButtonEnabled(True)
        self.hang.addWidget(self.txt, 1)
        v.addLayout(self.hang)

        self.tbl = QTableWidget(0, len(COT))
        self.tbl.setHorizontalHeaderLabels(COT)
        self.filter = TableFilter(self.tbl)
        self.filter.extra_predicate = self._hien
        self.filter.sort_column = self._sap_xep
        self.tbl.horizontalHeader().sectionClicked.connect(self._bam_tieu_de)
        self._sap = (-1, Qt.SortOrder.AscendingOrder)
        self.tbl.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers)
        self.tbl.setSelectionBehavior(QAbstractItemView.SelectionBehavior.SelectRows)
        self.tbl.setWordWrap(False)
        self.tbl.verticalHeader().setVisible(False)
        hdr = self.tbl.horizontalHeader()
        hdr.setSectionResizeMode(QHeaderView.ResizeMode.Interactive)
        hdr.setStretchLastSection(True)
        for c, w in enumerate((100, 230, 170, 290, 260, 85, 85, 170)):
            self.tbl.setColumnWidth(c, w)
        self.tbl.doubleClicked.connect(lambda *_: self._mo_dang_chon())
        self.tbl.itemSelectionChanged.connect(self._chon_doi)
        v.addWidget(self.tbl, 1)
        add_expand_button(self.tbl, "Cảnh báo")
        self.lbl_chi_tiet = QLabel("")
        self.lbl_chi_tiet.setWordWrap(True)
        self.lbl_chi_tiet.setTextFormat(Qt.TextFormat.PlainText)
        self.lbl_chi_tiet.setTextInteractionFlags(Qt.TextInteractionFlag.TextSelectableByMouse)
        self.lbl_chi_tiet.setMinimumHeight(60)
        self.lbl_chi_tiet.setAlignment(Qt.AlignmentFlag.AlignTop)
        v.addWidget(self.lbl_chi_tiet)
        for s in (self.cbo_muc.currentIndexChanged, self.cbo_loai.currentIndexChanged, self.txt.textChanged):
            s.connect(self._loc)

    def dat(self, ds):
        self._ds = ds
        loai = self.cbo_loai.currentData()
        dem = {}
        for w in ds:
            dem[w["loai"]] = dem.get(w["loai"], 0) + 1
        self.cbo_loai.blockSignals(True)
        self.cbo_loai.clear()
        self.cbo_loai.addItem(_TAT_CA, None)
        for ten in sorted(dem):
            self.cbo_loai.addItem(f"{ten} ({dem[ten]})", ten)
        self.cbo_loai.setCurrentIndex(max(self.cbo_loai.findData(loai), 0) if loai else 0)
        self.cbo_loai.blockSignals(False)
        cuon = self.tbl.verticalScrollBar().value()
        with fast_fill(self.tbl):
            self.tbl.setRowCount(0)
            self.tbl.setRowCount(len(ds))
            for i, w in enumerate(ds):
                n = len(w["dong"])
                for c, (text, key) in enumerate((
                        (cb.TEN_MUC[w["muc"]], lg.RANK[w["muc"]]), (w["loai"], None), (w["nguon"], None), (w["ghi"], None),
                        (w["hieu"], None), (str(n), n), (fmt_so(w["lit"]) if w["lit"] else "", w["lit"]), (w["o_dau"], None),
                        (w["giai_thich"], None))):
                    it = SortItem(text)
                    if key is not None:
                        it.setData(SORT_ROLE, key)
                    if c in (5, 6):
                        it.setTextAlignment(Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignVCenter)
                    if c == 0:
                        it.setData(Qt.ItemDataRole.UserRole, i)
                        it.setBackground(_MAU[w["muc"]])
                        it.setForeground(_MAU_CHU[w["muc"]])
                    it.setToolTip(text if len(text) < 600 else text[:600] + "...")
                    self.tbl.setItem(i, c, it)
        if self._sap[0] >= 0:
            self.tbl.sortItems(*self._sap)
        self._loc()
        self.tbl.verticalScrollBar().setValue(cuon)
        self._chon_doi()

    def so_can_sua(self):
        return sum(1 for w in self._ds if w["muc"] != cb.LUU_Y)

    def _cua_dong(self, t):
        it = self.tbl.item(t, 0)
        i = it.data(Qt.ItemDataRole.UserRole) if it else None
        return self._ds[i] if i is not None and i < len(self._ds) else None

    def dang_hien(self):
        return [w for w in map(self._cua_dong, self.filter.visible_rows()) if w]

    def dang_chon(self):
        ts = sorted({i.row() for i in self.tbl.selectedIndexes() if not self.tbl.isRowHidden(i.row())})
        return [w for w in map(self._cua_dong, ts) if w]

    def _hien(self, t):
        w = self._cua_dong(t)
        if w is None:
            return True
        muc, loai = self.cbo_muc.currentData(), self.cbo_loai.currentData()
        if (muc and w["muc"] != muc) or (loai and w["loai"] != loai):
            return False
        can = th._name_key(self.txt.text())
        return not can or can in th._name_key(" ".join((w["ghi"], w["hieu"], w["nguon"], w["o_dau"])).replace("(", " ").replace(")", " "))

    def _loc(self, *_):
        self.filter.apply()

    def _bam_tieu_de(self, col):
        nguoc = self._sap == (col, Qt.SortOrder.AscendingOrder)
        self._sap_xep(col, Qt.SortOrder.DescendingOrder if nguoc else Qt.SortOrder.AscendingOrder)

    def _sap_xep(self, col, order):
        self._sap = (col, order)
        self.tbl.sortItems(col, order)
        self.filter.apply()

    def _chon_doi(self):
        ds = self.dang_chon()
        self.btn_mo.setEnabled(len(ds) == 1)
        if len(ds) == 1:
            w = ds[0]
            o = w["o_dau"] if len(w["o_dau"]) < 500 else w["o_dau"][:500] + "..."
            self.lbl_chi_tiet.setText(f"{w['loai']}: {w['ghi']}" + (f"  →  {w['hieu']}" if w["hieu"] else "")
                                      + f"\n{w['giai_thich']}" + (f"\nCác dòng: {o}" if o else ""))
        else:
            self.lbl_chi_tiet.setText(f"Đang chọn {len(ds)} cảnh báo." if ds else
                                      "Chọn 1 cảnh báo để xem đầy đủ. Bấm đúp để tới chỗ sửa.")
        self.chon_doi.emit()

    def _mo_dang_chon(self):
        ds = self.dang_chon()
        if len(ds) == 1:
            self.mo.emit(ds[0])

    def _xuat(self):
        ds = self.dang_hien()
        if not ds:
            QMessageBox.information(self, "Không có dữ liệu", "Không có cảnh báo nào đang hiện.")
            return
        path = excel_export.ask_report_path(self, "Xuất cảnh báo", f"{self._ten_file}_{datetime.now():%d-%m-%Y}.xlsx")
        if not path:
            return
        wb = excel_export.ReportWorkbook()
        wb.add_sheet("Cảnh báo", COT, [
            [cb.TEN_MUC[w["muc"]], w["loai"], w["nguon"], w["ghi"], w["hieu"], len(w["dong"]), w["lit"], w["o_dau"],
             w["giai_thich"]] for w in ds])
        try:
            wb.save(path)
        except PermissionError:
            QMessageBox.warning(self, "Không lưu được", f"File đang mở trong Excel? Đóng file rồi thử lại:\n{path}")
            return
        excel_export.show_export_done(self, f"Đã xuất {len(ds)} cảnh báo:\n{path}", str(path), title="Đã xuất")
