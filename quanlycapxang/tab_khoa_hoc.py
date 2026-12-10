"""Tab KHÓA HỌC: xem mọi khóa (chính thức từ app quản lý giáo viên + thêm
tay), THÊM khóa mới kèm định mức xăng (lít/học viên) cho từng giáo viên/xe.

Khóa chính thức chỉ XEM: docs/cap_xang_data.json bị ghi đè mỗi lần đồng bộ
nên sửa ở đây cũng mất - muốn chỉnh định mức khóa chính thức thì dùng "Sửa
định mức..." ở tab CẤP XĂNG (override theo khóa/xe/giáo viên). Khóa thêm tay
lưu ở khoa_hoc_store (shared_data/khoa_hoc_them.json)."""
from datetime import datetime

from PySide6.QtCore import QDate, Qt, Signal
from PySide6.QtWidgets import (
    QAbstractItemView,
    QCheckBox,
    QComboBox,
    QCompleter,
    QDateEdit,
    QFrame,
    QGridLayout,
    QGroupBox,
    QHBoxLayout,
    QHeaderView,
    QLabel,
    QLineEdit,
    QMessageBox,
    QPushButton,
    QScrollArea,
    QSplitter,
    QStyle,
    QTableWidget,
    QTableWidgetItem,
    QVBoxLayout,
    QWidget,
)

import attach_files
import cap_xang_store
import dinh_muc_override_store
import khoa_hoc_store
from style import icon as _icon

LIST_COLUMNS = ["Mã khóa", "Lớp", "Từ ngày", "Đến ngày", "Trạng thái", "Số xe", "Số HV", "Nguồn"]
GROUP_COLUMNS = ["Giáo viên", "Biển số xe", "Ca", "Số HV", "Định mức (lít/HV)", "Tổng định mức (lít)"]
_COL_GV, _COL_XE, _COL_CA, _COL_HV, _COL_DM, _COL_TONG = range(6)

_NGUON_THEM_TAY = "Thêm tay"
_NGUON_CHINH_THUC = "App quản lý GV"


def _fmt_so(v):
    return f"{v:g}" if v is not None else ""


def _parse_so(text):
    text = (text or "").strip().replace(",", ".")
    if not text:
        return None
    return float(text)


def _ro_item(text):
    item = QTableWidgetItem(text)
    item.setFlags(item.flags() & ~Qt.ItemIsEditable)
    return item


class KhoaHocTab(QWidget):
    # Thêm/sửa/xóa khóa xong (model đã reload) - main.py refresh các tab
    # khác (combobox khóa/xe ở CẤP XĂNG, định mức...) + tự đẩy lên GitHub.
    du_lieu_da_doi = Signal()

    def __init__(self, model, parent=None):
        super().__init__(parent)
        self.model = model
        self._editing_ma_khoa = None  # mã khóa thêm tay đang sửa; None = khóa mới
        self._dang_xem_chinh_thuc = False
        self._build_ui()
        self.refresh()
        self._new_course()

    # ---------------- UI ----------------
    def _build_ui(self):
        splitter = QSplitter(Qt.Vertical)
        splitter.addWidget(self._build_list_box())
        splitter.addWidget(self._build_editor_box())
        splitter.setStretchFactor(0, 1)
        splitter.setStretchFactor(1, 1)
        splitter.setChildrenCollapsible(False)
        # Chia đôi ngay từ đầu - để Qt tự chia theo sizeHint thì khung sửa
        # (nhiều ô nhập) chiếm gần hết, bảng danh sách chỉ còn 1 dòng.
        splitter.setSizes([1, 1])

        content = QWidget()
        v = QVBoxLayout(content)
        v.addWidget(splitter)
        # 2 bảng mỗi bảng ~5 dòng + các ô nhập - màn hình thấp hơn thì cuộn
        # thay vì bóp bảng còn 1 dòng.
        content.setMinimumHeight(620)

        scroll = QScrollArea()
        scroll.setWidgetResizable(True)
        scroll.setFrameShape(QFrame.NoFrame)
        scroll.setWidget(content)
        root = QVBoxLayout(self)
        root.setContentsMargins(0, 0, 0, 0)
        root.addWidget(scroll)

    def _build_list_box(self):
        box = QGroupBox("Danh sách khóa học")
        v = QVBoxLayout(box)

        row = QHBoxLayout()
        row.addWidget(QLabel("Tìm:"))
        self.txt_tim = QLineEdit()
        self.txt_tim.setPlaceholderText("Mã khóa, lớp, giáo viên, biển số...")
        self.txt_tim.textChanged.connect(self._render_list)
        row.addWidget(self.txt_tim, 1)
        self.chk_them_tay = QCheckBox("Chỉ khóa thêm tay")
        self.chk_them_tay.toggled.connect(self._render_list)
        row.addWidget(self.chk_them_tay)
        self.btn_moi = QPushButton(_icon(self, QStyle.StandardPixmap.SP_FileIcon), "Thêm khóa mới")
        self.btn_moi.setObjectName("primary")
        self.btn_moi.clicked.connect(lambda: self._new_course())
        row.addWidget(self.btn_moi)
        self.txt_tim.setMinimumWidth(160)
        v.addLayout(row)

        self.lbl_trung = QLabel("")
        self.lbl_trung.setWordWrap(True)
        self.lbl_trung.setStyleSheet(
            "background: #fff1dc; border: 1px solid #f0c48a; border-radius: 4px; "
            "padding: 4px; color: #5a3b00;"
        )
        self.lbl_trung.hide()
        v.addWidget(self.lbl_trung)

        self.tbl_list = QTableWidget()
        self.tbl_list.setColumnCount(len(LIST_COLUMNS))
        self.tbl_list.setHorizontalHeaderLabels(LIST_COLUMNS)
        self.tbl_list.setEditTriggers(QTableWidget.NoEditTriggers)
        self.tbl_list.setSelectionBehavior(QAbstractItemView.SelectRows)
        self.tbl_list.setSelectionMode(QAbstractItemView.SingleSelection)
        self.tbl_list.setAlternatingRowColors(True)
        self.tbl_list.verticalHeader().setVisible(False)
        self.tbl_list.horizontalHeader().setSectionResizeMode(QHeaderView.ResizeToContents)
        self.tbl_list.horizontalHeader().setStretchLastSection(True)
        self.tbl_list.setMinimumHeight(170)
        self.tbl_list.cellClicked.connect(self._on_list_clicked)
        v.addWidget(self.tbl_list, 1)
        return box

    def _build_editor_box(self):
        self.box_editor = QGroupBox("Khóa mới")
        v = QVBoxLayout(self.box_editor)

        row_info = QHBoxLayout()
        self.lbl_che_do = QLabel("")
        self.lbl_che_do.setWordWrap(True)
        self.lbl_che_do.setStyleSheet("color: #5b6372;")
        row_info.addWidget(self.lbl_che_do, 3)
        self.lbl_tong = QLabel("")
        self.lbl_tong.setStyleSheet("font-weight: 700;")
        self.lbl_tong.setWordWrap(True)
        self.lbl_tong.setAlignment(Qt.AlignRight | Qt.AlignVCenter)
        row_info.addWidget(self.lbl_tong, 2)
        v.addLayout(row_info)

        # 4 ô trên CÙNG 1 hàng - mỗi hàng ở đây là bớt 1 dòng của bảng giáo
        # viên/xe trên màn hình thấp.
        grid = QGridLayout()
        grid.setHorizontalSpacing(6)
        grid.addWidget(QLabel("Mã khóa:"), 0, 0)
        self.txt_ma_khoa = QLineEdit()
        self.txt_ma_khoa.setPlaceholderText("vd 48002K262060")
        grid.addWidget(self.txt_ma_khoa, 0, 1)
        grid.addWidget(QLabel("Lớp:"), 0, 2)
        self.txt_lop = QLineEdit()
        self.txt_lop.setPlaceholderText("vd B.01K1026")
        grid.addWidget(self.txt_lop, 0, 3)
        grid.addWidget(QLabel("Từ ngày:"), 0, 4)
        self.date_tu = self._make_date_edit()
        grid.addWidget(self.date_tu, 0, 5)
        grid.addWidget(QLabel("Đến ngày:"), 0, 6)
        self.date_den = self._make_date_edit()
        grid.addWidget(self.date_den, 0, 7)
        grid.setColumnStretch(1, 3)
        grid.setColumnStretch(3, 2)
        grid.setColumnStretch(5, 2)
        grid.setColumnStretch(7, 2)
        v.addLayout(grid)

        self.tbl_groups = QTableWidget()
        self.tbl_groups.setToolTip(
            "Mỗi dòng = 1 giáo viên dạy 1 xe trong khóa. Định mức để trống = tự tra "
            "theo file định mức nhiên liệu (tab ĐỊNH MỨC XĂNG)."
        )
        self.tbl_groups.setMinimumHeight(150)
        self.tbl_groups.setColumnCount(len(GROUP_COLUMNS))
        self.tbl_groups.setHorizontalHeaderLabels(GROUP_COLUMNS)
        self.tbl_groups.verticalHeader().setVisible(False)
        self.tbl_groups.setSelectionBehavior(QAbstractItemView.SelectRows)
        header = self.tbl_groups.horizontalHeader()
        header.setSectionResizeMode(QHeaderView.Interactive)
        header.setSectionResizeMode(_COL_GV, QHeaderView.Stretch)
        for col, w in ((_COL_XE, 150), (_COL_CA, 60), (_COL_HV, 60), (_COL_DM, 130), (_COL_TONG, 150)):
            self.tbl_groups.setColumnWidth(col, w)
        self.tbl_groups.itemChanged.connect(self._on_group_item_changed)
        v.addWidget(self.tbl_groups, 1)

        row_nut = QHBoxLayout()
        self.btn_them_dong = QPushButton("+ Thêm giáo viên/xe")
        self.btn_them_dong.clicked.connect(lambda: self._add_group_row())
        row_nut.addWidget(self.btn_them_dong)
        self.btn_xoa_dong = QPushButton("Xóa dòng")
        self.btn_xoa_dong.setToolTip("Xóa dòng giáo viên/xe đang chọn trong bảng.")
        self.btn_xoa_dong.clicked.connect(self._remove_group_rows)
        row_nut.addWidget(self.btn_xoa_dong)
        row_nut.addStretch(1)
        self.btn_luu = QPushButton(_icon(self, QStyle.StandardPixmap.SP_DialogSaveButton), "Lưu khóa")
        self.btn_luu.setObjectName("primary")
        self.btn_luu.clicked.connect(self._on_save)
        row_nut.addWidget(self.btn_luu)
        self.btn_xoa_khoa = QPushButton("Xóa khóa")
        self.btn_xoa_khoa.setObjectName("danger")
        self.btn_xoa_khoa.clicked.connect(self._on_delete)
        row_nut.addWidget(self.btn_xoa_khoa)
        self.btn_sao_chep = QPushButton("Sao chép thành khóa mới")
        self.btn_sao_chep.setToolTip("Lấy giáo viên/xe/định mức của khóa đang xem làm mẫu cho 1 khóa mới.")
        self.btn_sao_chep.clicked.connect(self._on_copy)
        row_nut.addWidget(self.btn_sao_chep)
        v.addLayout(row_nut)
        return self.box_editor

    @staticmethod
    def _make_date_edit():
        d = QDateEdit()
        d.setCalendarPopup(True)
        d.setDisplayFormat("dd/MM/yyyy")
        d.setDate(QDate.currentDate())
        return d

    # ---------------- danh sách ----------------
    def refresh(self):
        canh_bao = []
        trung = self.model.khoa_them_tay_bi_trung
        if trung:
            canh_bao.append(
                "⚠ Các khóa thêm tay sau đã có trong dữ liệu chính thức của app quản lý "
                f"giáo viên nên app đang dùng bản chính thức: {', '.join(trung)}. "
                "Kiểm tra lại định mức của các khóa này ở tab ĐỊNH MỨC XĂNG."
            )
        for ma_tay, ma_that, lop in self.model.khoa_them_tay_trung_lop:
            canh_bao.append(
                f"⚠ Lớp {lop} vừa có trong dữ liệu chính thức với mã khóa {ma_that} - mở khóa "
                f"thêm tay '{ma_tay}', đổi Mã khóa thành {ma_that} rồi Lưu (phiếu tự chuyển theo)."
            )
        self.lbl_trung.setText("\n".join(canh_bao))
        self.lbl_trung.setVisible(bool(canh_bao))
        self._teacher_suggestions = self.model.all_teachers()
        self._plate_suggestions = sorted({
            g["xe"] for c in self.model.courses for g in c.get("groups", []) if g.get("xe")
        })
        self._render_list()

    def _course_matches(self, c, needle):
        if not needle:
            return True
        hay = [c["ma_khoa"], c.get("lop", "")]
        for g in c.get("groups", []):
            hay += [g.get("giao_vien", ""), g.get("xe", "")]
        needle_n = attach_files.normalize_name(needle)
        return any(needle_n in attach_files.normalize_name(h) for h in hay)

    def _render_list(self):
        needle = self.txt_tim.text().strip()
        chi_them_tay = self.chk_them_tay.isChecked()
        # Khóa mới/đang học lên đầu - người dùng chủ yếu cần khóa gần đây.
        courses = sorted(
            (c for c in self.model.courses
             if (not chi_them_tay or c.get("them_tay")) and self._course_matches(c, needle)),
            key=lambda c: datetime.strptime(c["tu_ngay"], "%d/%m/%Y") if _ngay_hop_le(c.get("tu_ngay")) else datetime.min,
            reverse=True,
        )
        self.tbl_list.setRowCount(len(courses))
        for r, c in enumerate(courses):
            groups = c.get("groups", [])
            values = [
                c["ma_khoa"], c.get("lop", ""), c.get("tu_ngay", ""), c.get("den_ngay", ""),
                self.model.status_of(c),
                str(len({g.get("xe") for g in groups})),
                str(sum(g.get("so_hoc_vien", 0) or 0 for g in groups)),
                _NGUON_THEM_TAY if c.get("them_tay") else _NGUON_CHINH_THUC,
            ]
            for col, text in enumerate(values):
                item = QTableWidgetItem(text)
                if col == 0:
                    item.setData(Qt.UserRole, c["ma_khoa"])
                if c.get("them_tay"):
                    item.setForeground(Qt.GlobalColor.darkBlue)
                self.tbl_list.setItem(r, col, item)

    def _course_by_code(self, ma_khoa):
        return next((c for c in self.model.courses if c["ma_khoa"] == ma_khoa), None)

    def _on_list_clicked(self, row, _col):
        if self._co_thay_doi_chua_luu() and not self._hoi_bo_thay_doi():
            return
        item = self.tbl_list.item(row, 0)
        course = self._course_by_code(item.data(Qt.UserRole)) if item else None
        if course:
            self._load_course(course)

    # ---------------- khung sửa ----------------
    def _new_course(self, template=None):
        if template is None and self._co_thay_doi_chua_luu() and not self._hoi_bo_thay_doi():
            return
        self._editing_ma_khoa = None
        self._dang_xem_chinh_thuc = False
        self.box_editor.setTitle("Khóa mới")
        self.lbl_che_do.setText("Nhập thông tin khóa mới rồi bấm \"Lưu khóa\".")
        self.txt_ma_khoa.clear()
        self.txt_lop.clear()
        self.date_tu.setDate(QDate.currentDate())
        self.date_den.setDate(QDate.currentDate().addMonths(3))
        self._fill_groups(template or [])
        if not template:
            self._add_group_row()
        self._set_editable(True)
        self.btn_xoa_khoa.setEnabled(False)
        self.btn_sao_chep.setEnabled(False)
        self.tbl_list.clearSelection()
        self._snapshot = self._current_form()
        self.txt_ma_khoa.setFocus()

    def _load_course(self, course):
        them_tay = bool(course.get("them_tay"))
        self._editing_ma_khoa = course["ma_khoa"] if them_tay else None
        self._dang_xem_chinh_thuc = not them_tay
        self.box_editor.setTitle(f"Khóa {course['ma_khoa']} ({course.get('lop', '')})")
        if them_tay:
            self.lbl_che_do.setText(f"Khóa thêm tay - sửa xong bấm \"Lưu khóa\". Lần sửa cuối: {course.get('updated_at', '?')}.")
        else:
            self.lbl_che_do.setText(
                "Khóa từ app quản lý giáo viên - CHỈ XEM. Sửa định mức: tab CẤP XĂNG → \"Sửa định mức...\"."
            )
        self.txt_ma_khoa.setText(course["ma_khoa"])
        self.txt_lop.setText(course.get("lop", ""))
        for edit, key in ((self.date_tu, "tu_ngay"), (self.date_den, "den_ngay")):
            d = QDate.fromString(course.get(key, ""), "dd/MM/yyyy")
            if not d.isValid():
                d = QDate.fromString(course.get(key, ""), "d/M/yyyy")
            edit.setDate(d if d.isValid() else QDate.currentDate())
        groups = []
        for g in course.get("groups", []):
            dm = g.get("dinh_muc")
            if dm is None and not them_tay:
                dm, _ = self.model.dinh_muc_of_group(g)
            groups.append({**g, "dinh_muc": dm})
        self._fill_groups(groups)
        self._set_editable(them_tay)
        self.btn_xoa_khoa.setEnabled(them_tay)
        self.btn_sao_chep.setEnabled(True)
        self._snapshot = self._current_form()

    def _on_copy(self):
        groups = [{**g, "so_hoc_vien": g.get("so_hoc_vien", 0)} for g in self._read_groups(lenient=True)]
        self._new_course(template=groups)
        self.lbl_che_do.setText("Khóa mới (sao chép giáo viên/xe/định mức) - nhập mã khóa, lớp, ngày và sửa số học viên.")

    def _set_editable(self, editable):
        for w in (self.txt_ma_khoa, self.txt_lop):
            w.setReadOnly(not editable)
        for w in (self.date_tu, self.date_den):
            w.setEnabled(editable)
        # Ẩn hẳn thay vì disable: nút "primary" vẫn tô xanh lúc disabled
        # (style.py không có kiểu riêng), trông như vẫn bấm được.
        for w in (self.btn_them_dong, self.btn_xoa_dong, self.btn_luu):
            w.setVisible(editable)
        self.tbl_groups.setEditTriggers(
            QTableWidget.AllEditTriggers if editable else QTableWidget.NoEditTriggers
        )
        for r in range(self.tbl_groups.rowCount()):
            for col in (_COL_GV, _COL_XE):
                w = self.tbl_groups.cellWidget(r, col)
                if w:
                    w.setEnabled(editable)

    def _make_combo(self, items, text):
        combo = QComboBox()
        combo.setEditable(True)
        combo.setInsertPolicy(QComboBox.NoInsert)
        combo.addItems(items)
        completer = QCompleter(items, combo)
        completer.setCaseSensitivity(Qt.CaseInsensitive)
        completer.setFilterMode(Qt.MatchContains)
        combo.setCompleter(completer)
        combo.setCurrentText(text)
        combo.lineEdit().setPlaceholderText("Nhập hoặc chọn...")
        return combo

    def _add_group_row(self, g=None):
        g = g or {}
        self.tbl_groups.blockSignals(True)
        r = self.tbl_groups.rowCount()
        self.tbl_groups.insertRow(r)
        self.tbl_groups.setCellWidget(r, _COL_GV, self._make_combo(self._teacher_suggestions, g.get("giao_vien", "")))
        self.tbl_groups.setCellWidget(r, _COL_XE, self._make_combo(self._plate_suggestions, g.get("xe", "")))
        self.tbl_groups.setItem(r, _COL_CA, QTableWidgetItem(g.get("ca", "")))
        hv = g.get("so_hoc_vien")
        self.tbl_groups.setItem(r, _COL_HV, QTableWidgetItem(str(hv) if hv not in (None, "") else ""))
        self.tbl_groups.setItem(r, _COL_DM, QTableWidgetItem(_fmt_so(g.get("dinh_muc"))))
        self.tbl_groups.setItem(r, _COL_TONG, _ro_item(""))
        self.tbl_groups.blockSignals(False)
        self._update_tong_row(r)
        self._update_tong_all()

    def _fill_groups(self, groups):
        self.tbl_groups.setRowCount(0)
        for g in groups:
            self._add_group_row(g)
        self._update_tong_all()

    def _remove_group_rows(self):
        rows = sorted({i.row() for i in self.tbl_groups.selectedIndexes()}, reverse=True)
        if not rows:
            QMessageBox.information(self, "Chưa chọn dòng", "Bấm vào 1 dòng trong bảng giáo viên/xe rồi bấm xóa.")
            return
        for r in rows:
            self.tbl_groups.removeRow(r)
        self._update_tong_all()

    def _on_group_item_changed(self, item):
        if item.column() in (_COL_HV, _COL_DM):
            self._update_tong_row(item.row())
            self._update_tong_all()

    def _row_numbers(self, r):
        def num(col):
            it = self.tbl_groups.item(r, col)
            try:
                return _parse_so(it.text() if it else "")
            except ValueError:
                return None
        return num(_COL_HV), num(_COL_DM)

    def _update_tong_row(self, r):
        hv, dm = self._row_numbers(r)
        it = self.tbl_groups.item(r, _COL_TONG)
        if it is None:
            return
        self.tbl_groups.blockSignals(True)
        it.setText(_fmt_so(hv * dm) if hv is not None and dm is not None else "")
        self.tbl_groups.blockSignals(False)

    def _update_tong_all(self):
        tong_hv = 0
        tong_lit = 0.0
        thieu = False
        for r in range(self.tbl_groups.rowCount()):
            hv, dm = self._row_numbers(r)
            tong_hv += int(hv or 0)
            if hv is not None and dm is not None:
                tong_lit += hv * dm
            else:
                thieu = True
        text = f"Tổng: {tong_hv} HV - {tong_lit:g} lít"
        if thieu and self.tbl_groups.rowCount():
            text += " (chưa tính dòng chưa nhập định mức)"
        self.lbl_tong.setText(text)

    # ---------------- đọc/kiểm tra form ----------------
    def _read_groups(self, lenient=False):
        """-> list dict group. lenient=False: sai định dạng thì ném ValueError
        (thông báo tiếng Việt) để _on_save báo lại cho người dùng."""
        groups = []
        for r in range(self.tbl_groups.rowCount()):
            gv = self.tbl_groups.cellWidget(r, _COL_GV).currentText().strip()
            xe = self.tbl_groups.cellWidget(r, _COL_XE).currentText().strip().upper()
            ca = (self.tbl_groups.item(r, _COL_CA).text() if self.tbl_groups.item(r, _COL_CA) else "").strip()
            hv_text = (self.tbl_groups.item(r, _COL_HV).text() if self.tbl_groups.item(r, _COL_HV) else "").strip()
            dm_text = (self.tbl_groups.item(r, _COL_DM).text() if self.tbl_groups.item(r, _COL_DM) else "").strip()
            if lenient and not gv and not xe:
                continue
            try:
                hv = int(hv_text) if hv_text else 0
                if hv < 0:
                    raise ValueError
            except ValueError:
                if not lenient:
                    raise ValueError(f"Dòng {r + 1}: Số HV '{hv_text}' phải là số nguyên ≥ 0.")
                hv = 0
            try:
                dm = _parse_so(dm_text)
                if dm is not None and dm < 0:
                    raise ValueError
            except ValueError:
                if not lenient:
                    raise ValueError(f"Dòng {r + 1}: Định mức '{dm_text}' phải là số ≥ 0 (hoặc để trống).")
                dm = None
            if not lenient and (not gv or not xe):
                raise ValueError(f"Dòng {r + 1}: thiếu Giáo viên hoặc Biển số xe.")
            groups.append({"giao_vien": gv, "xe": xe, "ca": ca, "so_hoc_vien": hv, "dinh_muc": dm})
        return groups

    def _current_form(self):
        return (
            self.txt_ma_khoa.text().strip(), self.txt_lop.text().strip(),
            self.date_tu.date().toString("dd/MM/yyyy"), self.date_den.date().toString("dd/MM/yyyy"),
            repr(self._read_groups(lenient=True)),
        )

    def _co_thay_doi_chua_luu(self):
        if self._dang_xem_chinh_thuc:
            return False
        return getattr(self, "_snapshot", None) is not None and self._current_form() != self._snapshot

    def _hoi_bo_thay_doi(self):
        answer = QMessageBox.question(
            self, "Chưa lưu", "Khóa đang nhập/sửa chưa được lưu. Bỏ các thay đổi này?",
            QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No, QMessageBox.StandardButton.No,
        )
        return answer == QMessageBox.StandardButton.Yes

    def _so_phieu_cua(self, ma_khoa, xe=None, giao_vien=None):
        gv_norm = attach_files.normalize_name(giao_vien) if giao_vien else None
        return sum(
            1 for r in cap_xang_store.load()["records"]
            if r.get("ma_khoa") == ma_khoa
            and (xe is None or attach_files.normalize_plate(r.get("xe", "")) == attach_files.normalize_plate(xe))
            and (gv_norm is None or attach_files.normalize_name(r.get("giao_vien", "")) == gv_norm)
        )

    # ---------------- lưu/xóa ----------------
    def _on_save(self):
        ma_khoa = self.txt_ma_khoa.text().strip()
        lop = self.txt_lop.text().strip()
        if not ma_khoa or not lop:
            QMessageBox.warning(self, "Thiếu thông tin", "Nhập Mã khóa và Lớp.")
            return
        if self.date_den.date() < self.date_tu.date():
            QMessageBox.warning(self, "Ngày không hợp lệ", "\"Đến ngày\" phải sau hoặc bằng \"Từ ngày\".")
            return
        try:
            groups = self._read_groups()
        except ValueError as exc:
            QMessageBox.warning(self, "Dữ liệu chưa đúng", str(exc))
            return
        if not groups:
            QMessageBox.warning(self, "Chưa có giáo viên/xe", "Thêm ít nhất 1 dòng giáo viên/xe cho khóa.")
            return

        # 1 giáo viên + 1 xe được phép nhiều dòng nếu khác Ca (vd Ca 1/Ca 2,
        # hoặc 2 hạng nâng B-D2/C-D2 định mức khác nhau) - giống dữ liệu chính thức.
        keys = [
            (attach_files.normalize_name(g["giao_vien"]), attach_files.normalize_plate(g["xe"]), g["ca"].upper())
            for g in groups
        ]
        if len(set(keys)) != len(keys):
            QMessageBox.warning(
                self, "Trùng dòng",
                "Có 2 dòng cùng giáo viên + biển số xe + Ca - gộp lại, hoặc ghi Ca khác nhau (vd Ca 1/Ca 2).",
            )
            return
        keys = {(k[0], k[1]) for k in keys}

        if ma_khoa != self._editing_ma_khoa and self._course_by_code(ma_khoa):
            QMessageBox.warning(self, "Trùng mã khóa", f"Mã khóa '{ma_khoa}' đã có trong danh sách - nhập mã khác.")
            return
        # Phiếu cấp xăng gắn theo mã khóa - đổi mã thì chuyển phiếu (+ định
        # mức sửa tay) sang mã mới, không thì phiếu thành "không khớp phân
        # công". Hay gặp: khóa thêm tạm bằng mã lớp, sau mới biết mã khóa thật.
        doi_ma_tu = None
        if self._editing_ma_khoa and ma_khoa != self._editing_ma_khoa:
            n = self._so_phieu_cua(self._editing_ma_khoa)
            if n and not self._confirm(
                "Đổi mã khóa",
                f"Khóa '{self._editing_ma_khoa}' đã có {n} phiếu cấp xăng - các phiếu này sẽ được "
                f"chuyển sang mã khóa mới '{ma_khoa}'. Tiếp tục?",
            ):
                return
            doi_ma_tu = self._editing_ma_khoa
        if self._editing_ma_khoa:
            old = self._course_by_code(self._editing_ma_khoa) or {}
            bi_bo = [
                g for g in old.get("groups", [])
                if (attach_files.normalize_name(g["giao_vien"]), attach_files.normalize_plate(g["xe"])) not in keys
                and self._so_phieu_cua(self._editing_ma_khoa, g["xe"], g["giao_vien"])
            ]
            if bi_bo and not self._confirm(
                "Bỏ giáo viên/xe đã có phiếu",
                "Các dòng sau đã có phiếu cấp xăng, bỏ khỏi khóa thì phiếu sẽ hiện ở mục "
                "\"không khớp phân công\" (tab TỔNG HỢP CẤP XĂNG):\n"
                + "\n".join(f"- {g['giao_vien']} - xe {g['xe']}" for g in bi_bo) + "\n\nVẫn lưu?",
            ):
                return

        moi = [g["giao_vien"] for g in groups if not self.model.is_known_teacher(g["giao_vien"])]
        xe_moi = [g["xe"] for g in groups if not self.model.is_known_plate(g["xe"])]
        if (moi or xe_moi) and not self._confirm(
            "Giáo viên/xe chưa có trong hệ thống",
            (f"Giáo viên chưa có: {', '.join(moi)}\n" if moi else "")
            + (f"Biển số chưa có: {', '.join(xe_moi)}\n" if xe_moi else "")
            + "\nKiểm tra lại chính tả. Vẫn lưu (thêm mới)?",
        ):
            return
        thieu_dm = [g for g in groups if g["dinh_muc"] is None and self.model.dinh_muc_of_group(g)[0] is None]
        if thieu_dm and not self._confirm(
            "Chưa có định mức",
            "Các dòng sau chưa nhập định mức và cũng không tra được trong file định mức - "
            "tổng định mức của xe sẽ hiện \"chưa rõ\":\n"
            + "\n".join(f"- {g['giao_vien']} - xe {g['xe']}" for g in thieu_dm) + "\n\nVẫn lưu?",
        ):
            return

        course = {
            "ma_khoa": ma_khoa, "lop": lop,
            "tu_ngay": self.date_tu.date().toString("dd/MM/yyyy"),
            "den_ngay": self.date_den.date().toString("dd/MM/yyyy"),
            "groups": groups,
        }
        khoa_hoc_store.save_course(course, old_ma_khoa=self._editing_ma_khoa)
        if doi_ma_tu:
            for r in cap_xang_store.load()["records"]:
                if r.get("ma_khoa") == doi_ma_tu:
                    cap_xang_store.update_record(r["id"], {"ma_khoa": ma_khoa, "lop": lop})
            dinh_muc_override_store.rename_khoa(doi_ma_tu, ma_khoa)
        self._after_change()
        saved = self._course_by_code(ma_khoa)
        if saved:
            self._load_course(saved)
            self._select_in_list(ma_khoa)
        QMessageBox.information(self, "Đã lưu", f"Đã lưu khóa {ma_khoa} ({lop}).")

    def _on_delete(self):
        ma_khoa = self._editing_ma_khoa
        if not ma_khoa:
            return
        n = self._so_phieu_cua(ma_khoa)
        canh_bao = (
            f"\n\nKhóa này đã có {n} phiếu cấp xăng - xóa khóa thì các phiếu đó sẽ hiện ở mục "
            "\"không khớp phân công\" (tab TỔNG HỢP CẤP XĂNG), phiếu KHÔNG bị xóa."
            if n else ""
        )
        if not self._confirm("Xóa khóa", f"Xóa khóa thêm tay '{ma_khoa}'?{canh_bao}"):
            return
        khoa_hoc_store.delete_course(ma_khoa)
        self._after_change()
        self._snapshot = None
        self._new_course()

    def _after_change(self):
        self.model.reload()
        self.refresh()
        self.du_lieu_da_doi.emit()

    def _select_in_list(self, ma_khoa):
        for r in range(self.tbl_list.rowCount()):
            it = self.tbl_list.item(r, 0)
            if it and it.data(Qt.UserRole) == ma_khoa:
                self.tbl_list.selectRow(r)
                self.tbl_list.scrollToItem(it)
                return

    def _confirm(self, title, text):
        answer = QMessageBox.question(
            self, title, text,
            QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No, QMessageBox.StandardButton.No,
        )
        return answer == QMessageBox.StandardButton.Yes


def _ngay_hop_le(text):
    try:
        datetime.strptime(text or "", "%d/%m/%Y")
        return True
    except ValueError:
        return False
