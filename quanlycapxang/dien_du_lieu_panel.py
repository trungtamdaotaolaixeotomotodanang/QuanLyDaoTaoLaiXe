"""Panel cho tab "Điền dữ liệu" (xem dien_du_lieu_logic.py) - chọn file/sheet
nguồn (mặc định quanlycapxang/data/BKeHDMST.xlsx, sheet Sheet1), bấm
"Điền dữ liệu" để tự suy luận Giáo viên quản lý/Khóa cho từng dòng dựa vào
docs/cap_xang_data.json: CHẮC CHẮN thì điền, mơ hồ/không khớp thì để trống
(tô CAM) - bấm vào ô trống đó để xem các khả năng khớp (biển số + ngày hóa
đơn của dòng) và chọn 1 trong số đó (xem dien_du_lieu_logic.candidates_for_row/
autofill_for_row). Cột Số phiếu luôn để trống sẵn, gõ tay trực tiếp. Cả 3 cột
mới đều SỬA TAY được ngay trong bảng (kể cả sau khi đã tự điền) - các cột gốc
chỉ xem, không sửa.

Xuất kết quả (gồm mọi chỉnh sửa tay) ra file Excel mới - dòng nào còn thiếu
Giáo viên quản lý hoặc Khóa thì tô đỏ, để biết ngay cần bổ sung thêm."""
from datetime import datetime
from pathlib import Path

from PySide6.QtCore import Qt
from PySide6.QtGui import QColor
from PySide6.QtWidgets import (
    QComboBox,
    QDialog,
    QDialogButtonBox,
    QFileDialog,
    QFrame,
    QGroupBox,
    QHBoxLayout,
    QHeaderView,
    QLabel,
    QListWidget,
    QListWidgetItem,
    QMessageBox,
    QPushButton,
    QScrollArea,
    QSpinBox,
    QStyle,
    QTableWidget,
    QTableWidgetItem,
    QVBoxLayout,
    QWidget,
)

import excel_validate
import dien_du_lieu_logic as logic
from column_toggle import ColumnToggle
from excel_filter import SORT_ROLE, SortItem, TableFilter, raw_sort_key
from excel_export import ReportWorkbook, ask_new_output_path
from table_expand import add_expand_button
from style import icon as _icon
from fast_fill import fast_fill
import tong_hop_petrolimex as th

_MAU_CAN_DIEN = QColor("#fff1dc")  # cam nhạt - ô Giáo viên/Khóa còn trống, cần bấm chọn
_MAU_TRANG = QColor("#ffffff")
_MAU_TU_DIEN = QColor("#dbeafe")   # xanh - ô APP TỰ ĐIỀN (người dùng chưa nhập)
_MAU_LOI = QColor("#f8d0d0")       # đỏ - ô người dùng nhập SAI (khóa không có, xe/GV không thuộc khóa)
_MAU_CANH_BAO = QColor("#fff3b0")  # vàng - ô cần xem lại (mã khóa ghi tắt/sai, tên GV khác, ngoài thời gian khóa)
# màu tương ứng khi xuất Excel
_HEX = {"tu_dien": "DBEAFE", "loi": "F8D0D0", "canh_bao": "FFF3B0", "thieu": "FFF1DC"}


def _preview_text(value):
    if value is None:
        return ""
    if isinstance(value, datetime):
        return value.strftime("%d/%m/%Y")
    return str(value)


class _CandidateDialog(QDialog):
    """Hộp thoại chọn 1 trong các cặp (giáo viên, khóa) khớp biển số + ngày
    của 1 dòng - xem ValidateFillPanel._on_result_cell_clicked."""

    def __init__(self, candidates, parent=None):
        super().__init__(parent)
        self.setWindowTitle("Chọn Giáo viên / Khóa")
        self.selected = None
        layout = QVBoxLayout(self)
        layout.addWidget(QLabel("Các khả năng khớp biển số + ngày hóa đơn của dòng này:"))
        self.list_widget = QListWidget()
        for c in candidates:
            text = f"{c['giao_vien']}  —  {c['khoa_lop']}  ({c['tu_ngay']} - {c['den_ngay']})"
            item = QListWidgetItem(text)
            item.setData(Qt.ItemDataRole.UserRole, c)
            self.list_widget.addItem(item)
        self.list_widget.setCurrentRow(0)
        self.list_widget.itemDoubleClicked.connect(lambda _it: self.accept())
        layout.addWidget(self.list_widget)
        buttons = QDialogButtonBox(QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel)
        buttons.accepted.connect(self.accept)
        buttons.rejected.connect(self.reject)
        layout.addWidget(buttons)
        self.resize(480, 280)

    def accept(self):
        item = self.list_widget.currentItem()
        if item is not None:
            self.selected = item.data(Qt.ItemDataRole.UserRole)
        super().accept()


class DienDuLieuPanel(QWidget):
    def __init__(self, model, default_data_dir, default_file, default_sheet, parent=None):
        super().__init__(parent)
        self.model = model
        self.default_data_dir = Path(default_data_dir)
        self.default_file = Path(default_file)
        self.default_sheet = default_sheet
        self._source_headers, self._source_rows, self._source_row_numbers = [], [], []
        self._output_headers = []
        self._candidates_by_row = []
        self._gv_col = self._khoa_col = self._sp_col = None
        self._note_col = None
        self._ngay_idx = self._bsx_idx = None
        self._out_rows = []      # giá trị từng dòng theo output_headers (để kiểm tra lại khi sửa ô)
        self._auto = []          # [{"gv": giá trị app điền | None, "khoa": ...}] theo dòng gốc
        self._checks = []        # kết quả check_row theo dòng gốc
        self._matcher = None
        self._map_combos = {}
        self._build_ui()
        self._scan_folder()

    # ---------------- UI ----------------
    def _build_ui(self):
        # Bọc trong QScrollArea - lưới an toàn cho màn hình nhỏ/cũ (xem
        # tab_cap_xang.py cho lý do).
        content = QWidget()
        outer = QVBoxLayout(content)

        file_box = QGroupBox(f"Chọn file && sheet nguồn (mặc định: {self.default_file.name} / {self.default_sheet})")
        file_layout = QVBoxLayout(file_box)

        row1 = QHBoxLayout()
        row1.addWidget(QLabel("File Excel:"))
        self.cbo_file = QComboBox()
        self.cbo_file.setMinimumWidth(360)
        self.cbo_file.currentIndexChanged.connect(self._on_file_changed)
        row1.addWidget(self.cbo_file, 1)
        btn_browse = QPushButton(_icon(self, QStyle.StandardPixmap.SP_DialogOpenButton), "Duyệt file khác...")
        btn_browse.clicked.connect(self._on_browse_file)
        row1.addWidget(btn_browse)
        file_layout.addLayout(row1)

        row2 = QHBoxLayout()
        row2.addWidget(QLabel("Sheet:"))
        self.cbo_sheet = QComboBox()
        self.cbo_sheet.currentIndexChanged.connect(self._on_sheet_changed)
        row2.addWidget(self.cbo_sheet, 1)
        row2.addSpacing(16)
        row2.addWidget(QLabel("Dòng tiêu đề:"))
        self.spin_header = QSpinBox()
        self.spin_header.setRange(1, 1000)
        self.spin_header.valueChanged.connect(self._reload_source)
        row2.addWidget(self.spin_header)
        file_layout.addLayout(row2)

        row3 = QHBoxLayout()
        row3.addWidget(QLabel("Cột Ngày HĐ:"))
        self.cbo_ngay = QComboBox()
        self.cbo_ngay.setMinimumWidth(160)
        row3.addWidget(self.cbo_ngay)
        row3.addSpacing(16)
        row3.addWidget(QLabel("Cột Biển số (BSX):"))
        self.cbo_bsx = QComboBox()
        self.cbo_bsx.setMinimumWidth(160)
        row3.addWidget(self.cbo_bsx)
        row3.addStretch(1)
        file_layout.addLayout(row3)

        self.lbl_info = QLabel("Chưa chọn file nào.")
        self.lbl_info.setWordWrap(True)
        file_layout.addWidget(self.lbl_info)

        outer.addWidget(file_box)

        action_row = QHBoxLayout()
        self.btn_fill = QPushButton(_icon(self, QStyle.StandardPixmap.SP_DialogApplyButton), "Điền dữ liệu")
        self.btn_fill.clicked.connect(self._on_fill)
        action_row.addWidget(self.btn_fill)
        self.btn_export = QPushButton(_icon(self, QStyle.StandardPixmap.SP_DialogSaveButton), "Xuất Excel...")
        self.btn_export.setEnabled(False)
        self.btn_export.clicked.connect(self._on_export)
        action_row.addWidget(self.btn_export)
        action_row.addStretch(1)
        outer.addLayout(action_row)

        self.lbl_summary = QLabel("")
        self.lbl_summary.setStyleSheet("font-weight: 700; font-size: 11pt;")
        self.lbl_summary.setWordWrap(True)
        outer.addWidget(self.lbl_summary)

        self.tbl_result = QTableWidget()
        # Lọc kiểu Excel (nút ▼) + sắp xếp - gắn TRƯỚC ColumnToggle (lọc thay
        # header mới, ColumnToggle gắn menu chuột phải vào header đó).
        self.result_filter = TableFilter(self.tbl_result)
        # Bảng rất nhiều cột (cả file nguồn + 3 cột mới) - cho ẩn bớt cột
        # trên màn hình; xuất Excel vẫn đủ (xem column_toggle.py).
        self.col_toggle = ColumnToggle(self.tbl_result, "dien_du_lieu")
        action_row.insertWidget(
            action_row.count() - 1,
            self.col_toggle.make_button(_icon(self, QStyle.StandardPixmap.SP_FileDialogListView)),
        )
        self.tbl_result.setAlternatingRowColors(True)
        self.tbl_result.setSortingEnabled(True)
        self.tbl_result.horizontalHeader().setSectionResizeMode(QHeaderView.ResizeToContents)
        self.tbl_result.cellClicked.connect(self._on_result_cell_clicked)
        self.tbl_result.cellChanged.connect(self._on_result_cell_changed)
        self.tbl_result.setToolTip(
            "Cột Giáo viên/Khóa/Số phiếu gõ tay được trực tiếp. Ô XANH = app tự điền, ĐỎ = nhập sai, "
            "VÀNG = cần xem lại, CAM = chưa xác định được (bấm vào để chọn). Xem cột \"Ghi chú (app)\"."
        )
        outer.addWidget(self.tbl_result, 1)
        add_expand_button(self.tbl_result, "Kết quả điền dữ liệu")

        scroll = QScrollArea()
        scroll.setWidgetResizable(True)
        scroll.setFrameShape(QFrame.NoFrame)
        scroll.setWidget(content)
        root = QVBoxLayout(self)
        root.setContentsMargins(0, 0, 0, 0)
        root.addWidget(scroll)

    # ---------------- chọn file/sheet ----------------
    def _scan_folder(self):
        self.cbo_file.blockSignals(True)
        self.cbo_file.clear()
        files = []
        if self.default_data_dir.exists():
            files = sorted(
                [p for p in self.default_data_dir.iterdir() if p.suffix.lower() in (".xlsx", ".xlsm")],
                key=lambda p: p.name.lower(),
            )
        for p in files:
            self.cbo_file.addItem(str(p), str(p))
        if not files:
            self.lbl_info.setText(
                f"Không tìm thấy file Excel nào trong:\n{self.default_data_dir}\n"
                "Bấm \"Duyệt file khác...\" để chọn file ở nơi khác."
            )
        idx = self.cbo_file.findData(str(self.default_file))
        self.cbo_file.blockSignals(False)
        target_idx = idx if idx >= 0 else self.cbo_file.currentIndex()
        if target_idx == self.cbo_file.currentIndex():
            # setCurrentIndex() không phát tín hiệu nếu chỉ số không đổi (vd
            # file mặc định tình cờ đứng đầu danh sách sau khi sắp xếp) - gọi
            # thẳng handler để vẫn nạp sheet/cột, không để trống combo.
            self._on_file_changed(target_idx)
        else:
            self.cbo_file.setCurrentIndex(target_idx)

    def _on_browse_file(self):
        path, _ = QFileDialog.getOpenFileName(
            self, "Chọn file Excel", str(self.default_data_dir), "Excel Files (*.xlsx *.xlsm)"
        )
        if not path:
            return
        idx = self.cbo_file.findData(path)
        if idx < 0:
            self.cbo_file.insertItem(0, str(Path(path)), path)
            idx = 0
        self.cbo_file.setCurrentIndex(idx)

    def _on_file_changed(self, _index):
        path = self.cbo_file.currentData()
        self.cbo_sheet.blockSignals(True)
        self.cbo_sheet.clear()
        if path:
            try:
                sheets = excel_validate.list_sheets(path)
            except Exception as exc:
                self.cbo_sheet.blockSignals(False)
                self.lbl_info.setText(f"Không đọc được file: {exc}")
                self._clear_result()
                return
            self.cbo_sheet.addItems(sheets)
        self.cbo_sheet.blockSignals(False)
        default_idx = self.cbo_sheet.findText(self.default_sheet)
        start_idx = default_idx if default_idx >= 0 else self.cbo_sheet.currentIndex()
        if start_idx == self.cbo_sheet.currentIndex():
            self._on_sheet_changed(start_idx)
        else:
            self.cbo_sheet.setCurrentIndex(start_idx)

    def _on_sheet_changed(self, _index):
        path, sheet = self.cbo_file.currentData(), self.cbo_sheet.currentText()
        if not path or not sheet:
            self._clear_result()
            return
        try:
            guess = excel_validate.guess_header_row(path, sheet)
        except Exception as exc:
            self.lbl_info.setText(f"Không đọc được sheet: {exc}")
            self._clear_result()
            return
        self.spin_header.blockSignals(True)
        self.spin_header.setValue(guess)
        self.spin_header.blockSignals(False)
        self._reload_source()

    def _clear_result(self):
        self._source_headers, self._source_rows, self._source_row_numbers = [], [], []
        self._output_headers = []
        self._candidates_by_row = []
        self._out_rows, self._auto, self._checks = [], [], []
        self.tbl_result.setRowCount(0)
        self.tbl_result.setColumnCount(0)
        self.btn_export.setEnabled(False)
        self.lbl_summary.setText("")

    def _reload_source(self):
        path, sheet = self.cbo_file.currentData(), self.cbo_sheet.currentText()
        if not path or not sheet:
            self._clear_result()
            return
        try:
            self._source_headers, rows, row_numbers = excel_validate.read_sheet(
                path, sheet, self.spin_header.value()
            )
        except Exception as exc:
            self.lbl_info.setText(f"Không đọc được sheet với dòng tiêu đề này: {exc}")
            self._clear_result()
            return
        self._source_rows, self._source_row_numbers, skipped = excel_validate.filter_substantive_rows(
            rows, row_numbers
        )

        self.lbl_info.setText(
            f"{Path(path).name}  —  sheet \"{sheet}\"  —  {len(self._source_rows)} dòng dữ liệu "
            f"(đã bỏ {skipped} dòng trống/mẫu), {len(self._source_headers)} cột nguồn "
            f"(dòng tiêu đề: {self.spin_header.value()})."
        )
        self._fill_column_combos()
        self._clear_result_table_only()

    def _clear_result_table_only(self):
        self._output_headers = []
        self._candidates_by_row = []
        self._out_rows, self._auto, self._checks = [], [], []
        self.tbl_result.setRowCount(0)
        self.tbl_result.setColumnCount(0)
        self.btn_export.setEnabled(False)
        self.lbl_summary.setText("Bấm \"Điền dữ liệu\" để xử lý.")

    def _fill_column_combos(self):
        guesses = logic.detect_columns(self._source_headers)
        for combo, key in ((self.cbo_ngay, "ngay"), (self.cbo_bsx, "bien_so")):
            combo.blockSignals(True)
            combo.clear()
            combo.addItems(self._source_headers)
            guess_idx = guesses.get(key)
            if guess_idx is not None:
                combo.setCurrentIndex(guess_idx)
            combo.blockSignals(False)

    # ---------------- điền dữ liệu ----------------
    def _on_fill(self):
        """2 chế độ (tự nhận theo tiêu đề cột của sổ):
        - Sổ ĐÃ có cột GV/Khóa tự nhập (vd sheet PETROLIMEX): giữ nguyên các
          cột đó - ô đã nhập thì KIỂM TRA (đỏ = sai, vàng = cần xem lại), ô
          trống mà đoán chắc được thì app TỰ ĐIỀN (xanh).
        - Sổ gốc chưa ai nhập (BKeHDMST): bỏ 2 cột cuối rỗng, thêm 3 cột Giáo
          viên/Khóa/Số phiếu rồi app tự điền (xanh).
        Cả 2 thêm cột cuối "Ghi chú (app)" nói rõ app điền gì / sai ở đâu."""
        if not self._source_headers:
            QMessageBox.information(self, "Chưa có dữ liệu", "Chọn file/sheet có dữ liệu trước.")
            return
        ngay_idx = self.cbo_ngay.currentIndex()
        bsx_idx = self.cbo_bsx.currentIndex()
        if ngay_idx < 0 or bsx_idx < 0:
            QMessageBox.information(self, "Chưa chọn cột", "Chọn cột Ngày HĐ và Biển số trước.")
            return
        self._ngay_idx, self._bsx_idx = ngay_idx, bsx_idx
        self._matcher = th._Matcher(self.model.courses)

        entered = logic.detect_entered_columns(self._source_headers)
        width = len(self._source_headers)
        if entered["gv"] is not None and entered["khoa"] is not None:
            self._output_headers = list(self._source_headers) + [logic.NOTE_COL_NAME]
            self._gv_col, self._khoa_col, self._sp_col = entered["gv"], entered["khoa"], entered["so_phieu"]
            self._out_rows = [list(r) + [None] * (width - len(r)) + [""] for r in self._source_rows]
            self._che_do_kiem_tra = True
        else:
            base = logic.build_output_headers(self._source_headers)
            n_kept = len(base) - len(logic.NEW_COLUMNS)
            self._output_headers = base + [logic.NOTE_COL_NAME]
            self._gv_col, self._khoa_col, self._sp_col = n_kept, n_kept + 1, n_kept + 2
            self._out_rows = [list(r[:n_kept]) + [None] * (n_kept - len(r[:n_kept])) + ["", "", "", ""]
                              for r in self._source_rows]
            self._che_do_kiem_tra = False
        self._note_col = len(self._output_headers) - 1

        self._candidates_by_row, self._auto, self._checks = [], [], []
        for row in self._out_rows:
            cands = logic.candidates_for_row(self.model, row[ngay_idx], row[bsx_idx])
            self._candidates_by_row.append(cands)
            chk = logic.check_row(self._matcher, row[ngay_idx], row[bsx_idx],
                                  row[self._gv_col], row[self._khoa_col], cands)
            self._auto.append({"gv": chk["gv"] if chk["gv_auto"] else None,
                               "khoa": chk["khoa"] if chk["khoa_auto"] else None})
            row[self._gv_col], row[self._khoa_col] = chk["gv"], chk["khoa"]
            row[self._note_col] = " ".join(chk["notes"])
            self._checks.append(chk)

        with fast_fill(self.tbl_result):  # không treo app khi sổ dài
            self._build_result_table()
        self._update_summary()
        self.btn_export.setEnabled(bool(self._out_rows))

    def _update_summary(self):
        dem = {k: 0 for k in (logic.MUC_OK, logic.MUC_TU_DIEN, logic.MUC_CANH_BAO, logic.MUC_LOI, logic.MUC_THIEU)}
        for chk in self._checks:
            dem[chk["muc"]] += 1
        so_tu_dien = sum(1 for a in self._auto if a["gv"] or a["khoa"])
        parts = [f"{len(self._checks)} dòng"]
        if self._che_do_kiem_tra:
            parts.append(f"{dem[logic.MUC_OK]} dòng đúng")
        parts.append(f"{so_tu_dien} dòng có ô app tự điền (xanh)")
        if dem[logic.MUC_LOI]:
            parts.append(f"{dem[logic.MUC_LOI]} dòng nhập SAI (ô đỏ)")
        if dem[logic.MUC_CANH_BAO]:
            parts.append(f"{dem[logic.MUC_CANH_BAO]} dòng cần xem lại (ô vàng)")
        if dem[logic.MUC_THIEU]:
            parts.append(f"{dem[logic.MUC_THIEU]} dòng còn ô chưa xác định được (cam - bấm vào để chọn)")
        self.lbl_summary.setText("  —  ".join(parts[:1]) + "  —  " + ", ".join(parts[1:])
                                 + ". Lý do từng dòng xem cột \"Ghi chú (app)\".")

    def _build_result_table(self):
        # Chặn tín hiệu cellChanged trong lúc dựng bảng hàng loạt - tránh gọi
        # _on_result_cell_changed (dành cho người dùng gõ tay) hàng trăm lần.
        self.tbl_result.blockSignals(True)
        self.tbl_result.setSortingEnabled(False)
        self.result_filter.clear_all()  # dữ liệu mới -> bỏ lọc cột cũ
        self.tbl_result.setColumnCount(len(self._output_headers))
        self.tbl_result.setHorizontalHeaderLabels(self._output_headers)
        self.tbl_result.setRowCount(len(self._out_rows))
        editable = {self._gv_col, self._khoa_col, self._sp_col}
        for r, row in enumerate(self._out_rows):
            for c, val in enumerate(row):
                item = SortItem(_preview_text(val))
                flags = Qt.ItemFlag.ItemIsSelectable | Qt.ItemFlag.ItemIsEnabled
                if c in editable:
                    flags |= Qt.ItemFlag.ItemIsEditable
                item.setFlags(flags)
                key = raw_sort_key(val)
                if key is not None:
                    item.setData(SORT_ROLE, key)
                self.tbl_result.setItem(r, c, item)
            # Vị trí GỐC của dòng (thứ tự trong file nguồn) - bảng sắp xếp/lọc
            # được nên phải tra gợi ý/xuất file theo số này, không theo vị trí.
            self.tbl_result.item(r, self._gv_col).setData(Qt.ItemDataRole.UserRole, r)
            self._paint_row(r, r)

        self.tbl_result.setSortingEnabled(True)
        self.tbl_result.blockSignals(False)
        self.result_filter.apply()
        self.col_toggle.apply()
        self.tbl_result.resizeRowsToContents()

    def _cell_muc(self, src, cell):
        """Màu (MUC_*) của ô 'gv'/'khoa' ở dòng gốc `src`."""
        chk, auto = self._checks[src], self._auto[src]
        val = chk[cell]
        if not val:
            return logic.MUC_THIEU
        if cell in chk["bad"]:
            return logic.MUC_LOI if chk["muc"] == logic.MUC_LOI else logic.MUC_CANH_BAO
        if auto[cell] and auto[cell] == val:
            return logic.MUC_TU_DIEN
        return logic.MUC_OK

    def _paint_row(self, table_row, src):
        mau = {logic.MUC_THIEU: _MAU_CAN_DIEN, logic.MUC_LOI: _MAU_LOI, logic.MUC_CANH_BAO: _MAU_CANH_BAO,
               logic.MUC_TU_DIEN: _MAU_TU_DIEN, logic.MUC_OK: _MAU_TRANG}
        note = self._out_rows[src][self._note_col]
        for cell, col in (("gv", self._gv_col), ("khoa", self._khoa_col)):
            item = self.tbl_result.item(table_row, col)
            if item is None:
                continue
            muc = self._cell_muc(src, cell)
            item.setBackground(mau[muc])
            item.setToolTip(("App tự điền. " if muc == logic.MUC_TU_DIEN else "") + (note or ""))
        note_item = self.tbl_result.item(table_row, self._note_col)
        if note_item is not None:
            note_item.setText(note or "")
            muc = self._checks[src]["muc"]
            note_item.setForeground(QColor("#b3261e") if muc == logic.MUC_LOI
                                    else QColor("#8a6100") if muc == logic.MUC_CANH_BAO
                                    else QColor("#1d4ed8") if muc == logic.MUC_TU_DIEN else QColor("#5b6372"))

    def _src_index(self, row):
        """Vị trí gốc (trong file nguồn) của dòng đang nằm ở `row` trên bảng."""
        item = self.tbl_result.item(row, self._gv_col)
        return item.data(Qt.ItemDataRole.UserRole) if item else None

    def _on_result_cell_changed(self, row, col):
        """Người dùng gõ tay/chọn GV hoặc Khóa -> KIỂM TRA LẠI dòng đó ngay
        (tô màu + ghi chú mới); ô kia còn trống mà đoán được thì app điền."""
        if col not in (self._gv_col, self._khoa_col):
            return
        src = self._src_index(row)
        if src is None or src >= len(self._out_rows):
            return
        gv_item = self.tbl_result.item(row, self._gv_col)
        khoa_item = self.tbl_result.item(row, self._khoa_col)
        out = self._out_rows[src]
        gv_text, khoa_text = gv_item.text().strip(), khoa_item.text().strip()
        # Ô người dùng vừa sửa không còn là "app điền".
        cell = "gv" if col == self._gv_col else "khoa"
        if self._auto[src][cell] != (gv_text if cell == "gv" else khoa_text):
            self._auto[src][cell] = None
        # Kiểm tra theo giá trị NGƯỜI DÙNG nhập (ô app điền coi như đã nhập).
        chk = logic.check_row(self._matcher, out[self._ngay_idx], out[self._bsx_idx],
                              gv_text, khoa_text, self._candidates_by_row[src])
        if chk["gv_auto"]:
            self._auto[src]["gv"] = chk["gv"]
        if chk["khoa_auto"]:
            self._auto[src]["khoa"] = chk["khoa"]
        out[self._gv_col], out[self._khoa_col] = chk["gv"], chk["khoa"]
        out[self._note_col] = " ".join(chk["notes"])
        self._checks[src] = chk
        self.tbl_result.blockSignals(True)
        try:
            if gv_item.text() != chk["gv"]:
                gv_item.setText(chk["gv"])
            if khoa_item.text() != chk["khoa"]:
                khoa_item.setText(chk["khoa"])
            # dòng có thể đã nhảy chỗ nếu đang sắp theo cột vừa đổi
            self._paint_row(gv_item.row(), src)
        finally:
            self.tbl_result.blockSignals(False)
        self._update_summary()

    # ---------------- bấm ô trống để chọn ----------------
    def _on_result_cell_clicked(self, row, col):
        if col not in (self._gv_col, self._khoa_col):
            return
        item = self.tbl_result.item(row, col)
        if item is None or item.text().strip():
            return  # đã có giá trị - không mở hộp thoại, để sửa tay bình thường
        src = self._src_index(row)
        if src is None or src >= len(self._candidates_by_row):
            return
        candidates = self._candidates_by_row[src]
        if not candidates:
            QMessageBox.information(
                self, "Không tìm thấy",
                "Không khớp giáo viên/khóa nào với biển số + ngày hóa đơn của dòng này - kiểm tra "
                "lại biển số/ngày, hoặc điền tay."
            )
            return
        dialog = _CandidateDialog(candidates, parent=self)
        if dialog.exec() == QDialog.DialogCode.Accepted and dialog.selected:
            c = dialog.selected
            # Lấy CẢ 2 ô trước rồi mới đổi chữ - đang sắp theo cột Giáo viên
            # thì đổi ô đầu xong dòng có thể nhảy chỗ khác, `row` hết đúng.
            gv_item = self.tbl_result.item(row, self._gv_col)
            khoa_item = self.tbl_result.item(row, self._khoa_col)
            self.tbl_result.blockSignals(True)
            gv_item.setText(c["giao_vien"])
            self.tbl_result.blockSignals(False)
            khoa_item.setText(c["khoa_lop"])  # -> _on_result_cell_changed kiểm tra lại cả dòng

    # ---------------- xuất Excel ----------------
    def _on_export(self):
        if not self._output_headers:
            return
        default_name = f"DienDuLieu_{self.cbo_sheet.currentText()}_{datetime.now().strftime('%Y%m%d_%H%M')}.xlsx"
        # Luôn xuất ra file MỚI - không bao giờ ghi đè file nguồn đang đọc.
        path = ask_new_output_path(self, "Xuất Excel", [self.cbo_file.currentData()], default_name)
        if not path:
            return
        rows_out, fills = [], {}
        # Xuất ĐỦ mọi dòng (kể cả dòng đang bị lọc ẩn) theo đúng THỨ TỰ GỐC của
        # file nguồn - sắp xếp/lọc trên bảng chỉ để xem cho tiện. Giữ giá trị
        # gốc (ngày/số) của file nguồn, chỉ lấy chữ trên bảng cho các ô sửa được.
        order = sorted(range(self.tbl_result.rowCount()), key=lambda r: self._src_index(r) or 0)
        editable = {self._gv_col, self._khoa_col, self._sp_col}
        for i, r in enumerate(order):
            src = self._src_index(r)
            row_vals = list(self._out_rows[src])
            for c in editable:
                if c is not None:
                    row_vals[c] = self.tbl_result.item(r, c).text()
            rows_out.append(row_vals)
            for cell, col in (("gv", self._gv_col), ("khoa", self._khoa_col)):
                hexmau = _HEX.get(self._cell_muc(src, cell))
                if hexmau:
                    fills[(i, col)] = hexmau
        note = ("Ô xanh = app tự điền, đỏ = nhập sai, vàng = cần xem lại, cam = chưa xác định được. "
                "Lý do ở cột \"Ghi chú (app)\".")
        try:
            report = ReportWorkbook()
            report.add_sheet("Du lieu da dien", self._output_headers, rows_out, sort_note=note, cell_fills=fills)
            report.save(path)
        except Exception as exc:
            QMessageBox.warning(self, "Không xuất được", str(exc))
            return
        QMessageBox.information(
            self, "Hoàn tất",
            f"Đã xuất {len(rows_out)} dòng ra:\n{path}\n\n{self.lbl_summary.text()}"
        )
