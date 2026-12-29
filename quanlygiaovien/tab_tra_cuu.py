import re
from datetime import datetime

from openpyxl import Workbook
from openpyxl.worksheet.filters import AutoFilter
from openpyxl.worksheet.table import Table, TableColumn, TableStyleInfo
from PySide6.QtCore import QSortFilterProxyModel, Qt
from PySide6.QtGui import QColor, QStandardItem, QStandardItemModel
from PySide6.QtWidgets import (
    QCompleter,
    QComboBox,
    QFileDialog,
    QGroupBox,
    QHBoxLayout,
    QHeaderView,
    QLabel,
    QMessageBox,
    QPushButton,
    QSplitter,
    QTableWidget,
    QTableWidgetItem,
    QVBoxLayout,
    QWidget,
)

import attach_files
from export_done import show_export_done
import exam_extras
import publish_data
import report_export_dialog
from exam_extras import exam_extra_values, load_exam_extras
from data_model import DataModel, _parse_date
from report_export_dialog import MODE_KY, MODE_TEACHER, MODE_TIME, ReportExportDialog

HOC_VIEN_COLUMNS = [
    "Stt", "Họ và tên", "Ngày sinh", "Kết quả thi", "Ngày tốt nghiệp",
    "Ghi chú các lần trượt/vắng TN",
    "Kết quả sát hạch", "Ghi chú các lần thi rớt", "Địa chỉ",
]


RESULT_COLUMNS = ["Giáo viên", "Mã khóa", "Lớp", "Xe", "SĐT", "Số HV", "Thời gian học", "Tình trạng"]

_SHEET_NAME_INVALID_RE = re.compile(r"[\\/*?:\[\]]")


def _safe_sheet_name(name, used):
    """Tên sheet Excel hợp lệ (bỏ ký tự cấm, tối đa 31 ký tự) và KHÔNG trùng
    tên sheet đã tạo trong cùng workbook (openpyxl báo lỗi nếu trùng) - thêm
    hậu tố " (2)", " (3)"... nếu cần."""
    name = _SHEET_NAME_INVALID_RE.sub("_", name or "").strip() or "Sheet"
    name = name[:31]
    base, i = name, 2
    while name in used:
        suffix = f" ({i})"
        name = base[: 31 - len(suffix)] + suffix
        i += 1
    used.add(name)
    return name


def _add_filter_table(ws, table_name, table_id):
    """Biến vùng dữ liệu đã ghi vào ws thành 1 Excel Table - Excel tự thêm
    nút lọc/sort trên từng cột tiêu đề. table_name/table_id phải duy nhất
    trong cả workbook - Table() mặc định id=1 cho mọi bảng, nếu để nguyên
    thì file có nhiều sheet sẽ bị Excel báo lỗi cần "Repair" khi mở (trùng id
    giữa các bảng ở các sheet khác nhau), nên phải tự gán id tăng dần.

    Table() cũng KHÔNG tự điền tableColumns (openpyxl không tự làm khi gọi
    ws.add_table - phải tự tạo, tên phải khớp đúng text ở dòng tiêu đề),
    thiếu phần này cũng khiến Excel báo lỗi cần "Repair" khi mở."""
    if ws.max_row < 2:
        return
    last_col_idx = ws.max_column
    last_col = ws.cell(row=1, column=last_col_idx).column_letter
    ref = f"A1:{last_col}{ws.max_row}"
    # totalsRowShown mặc định là "có dòng tổng" (true) theo chuẩn OOXML nếu
    # bỏ trống - bảng này KHÔNG có dòng tổng, phải tắt rõ ràng (totalsRowShown
    # =False), nếu không Excel coi dòng dữ liệu cuối là dòng tổng -> lệch cấu
    # trúc -> báo lỗi cần "Repair" khi mở (dù tableColumns/autoFilter đã đúng).
    table = Table(id=table_id, displayName=table_name, ref=ref, totalsRowShown=False)
    table.tableColumns = [
        TableColumn(id=col, name=str(ws.cell(row=1, column=col).value))
        for col in range(1, last_col_idx + 1)
    ]
    table.autoFilter = AutoFilter(ref=ref)
    table.tableStyleInfo = TableStyleInfo(
        name="TableStyleMedium2", showRowStripes=True,
    )
    ws.add_table(table)

    for col_idx in range(1, ws.max_column + 1):
        letter = ws.cell(row=1, column=col_idx).column_letter
        width = max(len(str(c.value)) if c.value is not None else 0 for c in ws[letter])
        ws.column_dimensions[letter].width = min(max(width + 2, 10), 45)


_REPORT_COLUMNS = [
    "Mã khóa", "Lớp", "Xe", "SĐT", "Từ ngày", "Đến ngày", "Tình trạng",
    "Họ và tên", "Ngày sinh", "Ghi chú", "Kết quả thi", "Ngày tốt nghiệp",
    "Ghi chú các lần trượt/vắng TN",
    "Kết quả sát hạch", "Ghi chú các lần thi rớt", "Địa chỉ",
]


# Chỉ khi xuất "Theo kỳ tốt nghiệp": cột ghi kỳ đã chọn + kết quả, chèn sau
# "Ngày tốt nghiệp"; học viên thi kỳ đó mà không thấy trong biên chế -> sheet riêng.
_KY_COLUMN = "Kỳ TN đã chọn (kết quả)"
_KY_NGOAI_COLUMNS = ["Họ và tên", "Ngày sinh", "Kỳ tốt nghiệp", "Kết quả", "Nội dung", "Khóa", "Hạng"]


def _with_ky_column(columns):
    i = columns.index("Ngày tốt nghiệp") + 1
    return columns[:i] + [_KY_COLUMN] + columns[i:]


def _ky_text(recs):
    return "; ".join(
        f"{r['ky'] or '?'}: {r['loai']}"
        + (f" ({r['noi_dung']})" if r.get("noi_dung") and r["loai"] != "Đạt" else "")
        for r in recs
    )


_BAO_LUU_COLUMNS = [
    "Họ và tên", "Ngày sinh", "Ghi chú", "Mã khóa", "Lớp", "Từ ngày", "Đến ngày",
    "Giáo viên", "Xe", "Học lại ở khóa", "Kết quả thi", "Ngày tốt nghiệp",
    "Ghi chú các lần trượt/vắng TN", "Kết quả sát hạch", "Ghi chú các lần thi rớt", "Địa chỉ",
]


def _html_escape(text):
    return (text or "").replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")


def _fold(text):
    """Bỏ dấu + viết hoa + gộp khoảng trắng (gõ "nguyen van a" tìm ra "Nguyễn Văn A")."""
    return " ".join(DataModel._fold(text or "").split())


_HIT_BG = QColor("#fff3b0")
_LECH_BG = QColor("#ffd8a8")  # nền cam: ngày sinh lệch file kết quả thi (vẫn ghép)  # nền vàng: học viên khớp tìm kiếm / kỳ đang lọc
_FOLD_ROLE = Qt.ItemDataRole.UserRole + 1  # tên học viên đã bỏ dấu - để lọc gợi ý


def _hv_matches(hv, needle):
    """needle: chuỗi đã _fold - khớp nếu nằm trong họ tên hoặc ngày sinh."""
    return needle in _fold(hv.get("ho_ten", "")) or needle in (hv.get("ngay_sinh") or "")


def _la_bao_luu(hv):
    """Ghi chú học viên có chữ "Bảo lưu" (không phân biệt hoa/thường, có dấu
    hay không - vd "Bảo lưu (Chưa đạt LT)")."""
    return "BAO LUU" in " ".join(DataModel._fold(hv.get("ghi_chu") or "").split())


class TraCuuTab(QWidget):
    """Tab TRA CỨU: tìm theo giáo viên hoặc theo mã khóa, lấy dữ liệu từ data.json."""

    def __init__(self, model, parent=None):
        super().__init__(parent)
        self.model = model
        self._current_rows = []
        self._current_group = None
        self._student_needle = None  # đang tìm theo học viên: hàm hv -> bool
        self._current_row = None
        self._last_group = None
        self._selected_hv_index = None
        self._provider = exam_extras.provider(model)
        self._provider.loaded.connect(self._on_extras_loaded)
        # Bộ lọc đang áp dụng - mỗi lúc CHỈ 1: (loại, nhãn hiển thị) với loại
        # là "teacher" / "course" / "student" / "ky", hoặc None.
        self._active = None
        self._build_ui()
        self._load_filters()
        self._fill_ky_combo()  # kết quả thi có thể đã nạp xong từ trước

    @property
    def _extras(self):
        """Kết quả thi (xem exam_extras) - None = đang nạp ở nền."""
        return self._provider.extras

    def _reload_extras(self):
        self._provider.reload()

    def _on_extras_loaded(self):
        if self._current_group is not None:
            self._render_hoc_vien(self._current_group)
        self._fill_ky_combo()
        if self.cbo_ky.currentData() is not None:
            self._show_ky()

    # ---------------- chọn kỳ thi tốt nghiệp ----------------
    def _fill_ky_combo(self):
        """Ô "Kỳ tốt nghiệp": kỳ = Ngày TN (sheet TỔNGHỢP) / Ghi chú (sheet
        TRƯỢT, VẮNG) - mới nhất lên đầu; giữ kỳ đang chọn nếu còn."""
        current = self.cbo_ky.currentData()
        self.cbo_ky.blockSignals(True)
        self.cbo_ky.clear()
        if self._extras is None:
            self.cbo_ky.addItem("(đang tải kết quả thi...)", None)
        else:
            self.cbo_ky.addItem("(Chọn kỳ...)", None)
            for label, ky in exam_extras.ky_choices(self._extras):
                self.cbo_ky.addItem(label, ky)
            idx = self.cbo_ky.findData(current) if current is not None else -1
            self.cbo_ky.setCurrentIndex(idx if idx >= 0 else 0)
        self.cbo_ky.blockSignals(False)

    def _show_ky(self, *_):
        """Lọc theo kỳ tốt nghiệp: bảng trên = các khóa/xe có học viên thi kỳ
        đó, danh sách học viên tô vàng các em thi kỳ đó."""
        ky = self.cbo_ky.currentData()
        if ky is None:
            if self._active and self._active[0] == "ky":
                self._clear_filter()
            return
        keys = exam_extras.keys_of_ky(self._extras, ky)
        self._run_student_search(
            lambda hv: exam_extras.student_key(hv) in keys, self.cbo_ky.currentText(), kind="ky",
        )

    def _build_ui(self):
        outer = QVBoxLayout(self)

        box = QGroupBox("Tra cứu")
        box_layout = QVBoxLayout(box)
        form_layout = QHBoxLayout()
        box_layout.addLayout(form_layout)

        self.lbl_f_teacher = QLabel("Tên giáo viên:")
        form_layout.addWidget(self.lbl_f_teacher)
        self.cbo_teacher = QComboBox()
        self.cbo_teacher.setEditable(True)
        self.cbo_teacher.setInsertPolicy(QComboBox.NoInsert)
        self.cbo_teacher.lineEdit().setPlaceholderText("Nhập hoặc chọn tên giáo viên...")
        self.cbo_teacher.currentTextChanged.connect(self._search_by_teacher)
        form_layout.addWidget(self.cbo_teacher, 1)

        form_layout.addSpacing(20)

        self.lbl_f_course = QLabel("Mã khóa:")
        form_layout.addWidget(self.lbl_f_course)
        self.cbo_course = QComboBox()
        self.cbo_course.setEditable(True)
        self.cbo_course.setInsertPolicy(QComboBox.NoInsert)
        self.cbo_course.lineEdit().setPlaceholderText("Nhập hoặc chọn mã khóa...")
        # Chọn khóa (từ danh sách / gợi ý, hoặc gõ rồi Enter) là tìm luôn.
        self.cbo_course.activated.connect(lambda _i: self._search_by_course())
        self.cbo_course.lineEdit().returnPressed.connect(self._on_course_entered)
        form_layout.addWidget(self.cbo_course, 1)

        row2 = QHBoxLayout()
        box_layout.addLayout(row2)
        self.lbl_f_student = QLabel("Học viên:")
        row2.addWidget(self.lbl_f_student)
        # Combobox học viên: chọn trong danh sách (sắp theo TÊN) hoặc gõ để
        # lọc - gõ không dấu vẫn ra (xem _setup_student_completer); gõ xong
        # Enter mà không chọn ai thì tìm mọi học viên có tên/ngày sinh chứa
        # chuỗi đó.
        self.cbo_student = QComboBox()
        self.cbo_student.setEditable(True)
        self.cbo_student.setInsertPolicy(QComboBox.NoInsert)
        self.cbo_student.setMaxVisibleItems(20)
        self.cbo_student.lineEdit().setPlaceholderText(
            "Nhập hoặc chọn học viên (gõ không dấu / ngày sinh được), Enter để tìm..."
        )
        self.cbo_student.lineEdit().setClearButtonEnabled(True)
        self.cbo_student.activated.connect(self._on_student_combo_activated)
        self.cbo_student.lineEdit().returnPressed.connect(self._search_by_student)
        row2.addWidget(self.cbo_student, 1)
        row2.addSpacing(20)
        form_layout = row2
        self.btn_export = QPushButton("Xuất báo cáo...")
        self.btn_export.setToolTip(
            "Xuất toàn bộ dữ liệu (không phụ thuộc kết quả tra cứu hiện tại) - "
            "Chọn phạm vi: tất cả / theo khoảng thời gian / theo giáo viên - mỗi giáo viên 1 sheet "
            "(học viên, kết quả thi, ngày tốt nghiệp, ngày các lần trượt/vắng thi tốt nghiệp, kết quả "
            "sát hạch, ghi chú các lần thi rớt), sheet cuối là danh sách học viên bảo lưu."
        )
        self.btn_export.clicked.connect(self._on_export)
        form_layout.addWidget(self.btn_export)

        row3 = QHBoxLayout()
        box_layout.addLayout(row3)
        self.lbl_f_ky = QLabel("Kỳ tốt nghiệp:")
        row3.addWidget(self.lbl_f_ky)
        self.cbo_ky = QComboBox()
        self.cbo_ky.setMinimumContentsLength(28)
        self.cbo_ky.setMaxVisibleItems(20)
        self.cbo_ky.setToolTip(
            "Kỳ thi tốt nghiệp = cột \"Ngày TN\" (sheet TỔNGHỢP - học viên đạt) và cột "
            "\"Ghi chú\" (sheet TRƯỢT/VẮNG) trong file kết quả thi tốt nghiệp. Chọn 1 kỳ để "
            "xem mọi học viên đạt/trượt/vắng của kỳ đó (tab \"Kết quả theo kỳ tốt nghiệp\" bên dưới)."
        )
        self.cbo_ky.addItem("(đang tải kết quả thi...)", None)
        self.cbo_ky.currentIndexChanged.connect(self._show_ky)
        row3.addWidget(self.cbo_ky, 1)
        row3.addStretch(1)

        # Dòng báo bộ lọc đang áp dụng (app chỉ lọc theo 1 tiêu chí mỗi lúc:
        # chọn tiêu chí mới thì các ô còn lại tự xóa trắng).
        row4 = QHBoxLayout()
        box_layout.addLayout(row4)
        self.lbl_active = QLabel()
        self.lbl_active.setTextFormat(Qt.RichText)
        row4.addWidget(self.lbl_active, 1)
        self.btn_clear_filter = QPushButton("Bỏ lọc")
        self.btn_clear_filter.setToolTip("Xóa tiêu chí tra cứu đang áp dụng")
        self.btn_clear_filter.clicked.connect(self._clear_filter)
        row4.addWidget(self.btn_clear_filter)
        self._filter_widgets = {
            "teacher": (self.lbl_f_teacher, self.cbo_teacher, "giáo viên"),
            "course": (self.lbl_f_course, self.cbo_course, "mã khóa"),
            "student": (self.lbl_f_student, self.cbo_student, "học viên"),
            "ky": (self.lbl_f_ky, self.cbo_ky, "kỳ tốt nghiệp"),
        }
        self._set_active(None)

        outer.addWidget(box)

        hang_box = QGroupBox("Tổng hợp số học viên theo hạng")
        hang_layout = QVBoxLayout(hang_box)
        self.tbl_hang = QTableWidget()
        self.tbl_hang.setColumnCount(3)
        self.tbl_hang.setHorizontalHeaderLabels(["Năm", "Hạng", "Số học viên"])
        self.tbl_hang.setEditTriggers(QTableWidget.NoEditTriggers)
        self.tbl_hang.setMaximumHeight(140)
        self.tbl_hang.horizontalHeader().setSectionResizeMode(QHeaderView.Stretch)
        self.tbl_hang.setSortingEnabled(True)
        hang_layout.addWidget(self.tbl_hang)
        self.lbl_hang_total = QLabel("Tổng cộng: 0 học viên")
        hang_layout.addWidget(self.lbl_hang_total)

        splitter = QSplitter(Qt.Vertical)
        self.splitter = splitter

        self.table = QTableWidget()
        self.table.setColumnCount(len(RESULT_COLUMNS))
        self.table.setHorizontalHeaderLabels(RESULT_COLUMNS)
        self.table.setEditTriggers(QTableWidget.NoEditTriggers)
        self.table.setSelectionBehavior(QTableWidget.SelectRows)
        self.table.setAlternatingRowColors(True)
        self.table.horizontalHeader().setSectionResizeMode(QHeaderView.ResizeToContents)
        self.table.itemSelectionChanged.connect(self._on_row_selected)
        self.table.setSortingEnabled(True)
        splitter.addWidget(self.table)

        detail_widget = QWidget()
        detail_layout = QVBoxLayout(detail_widget)
        self.lbl_detail = QLabel("Chọn một dòng kết quả để xem chi tiết.")
        detail_layout.addWidget(self.lbl_detail)

        self.tbl_hoc_vien = QTableWidget()
        self.tbl_hoc_vien.setColumnCount(len(HOC_VIEN_COLUMNS))
        self.tbl_hoc_vien.setHorizontalHeaderLabels(HOC_VIEN_COLUMNS)
        self.tbl_hoc_vien.setEditTriggers(QTableWidget.NoEditTriggers)
        self.tbl_hoc_vien.horizontalHeader().setStretchLastSection(True)
        self.tbl_hoc_vien.setSortingEnabled(True)
        self.tbl_hoc_vien.setSelectionBehavior(QTableWidget.SelectRows)
        self.tbl_hoc_vien.setSelectionMode(QTableWidget.SingleSelection)
        self.tbl_hoc_vien.itemSelectionChanged.connect(self._on_student_selected)
        detail_layout.addWidget(self.tbl_hoc_vien)
        splitter.addWidget(detail_widget)
        splitter.setStretchFactor(0, 1)
        splitter.setStretchFactor(1, 1)

        outer.addWidget(splitter, 1)
        # Bảng tổng hợp theo hạng nằm DƯỚI CÙNG (sau kết quả + học viên).
        outer.addWidget(hang_box)

    def _load_filters(self):
        teachers = self.model.all_teachers()
        self.cbo_teacher.blockSignals(True)
        self.cbo_teacher.addItem("")
        self.cbo_teacher.addItems(teachers)
        self.cbo_teacher.setCurrentIndex(0)
        self.cbo_teacher.blockSignals(False)

        completer = QCompleter(teachers, self)
        completer.setCaseSensitivity(Qt.CaseInsensitive)
        completer.setFilterMode(Qt.MatchContains)
        completer.setCompletionMode(QCompleter.PopupCompletion)
        self.cbo_teacher.setCompleter(completer)

        self.cbo_course.clear()
        self.cbo_course.addItem("", None)
        course_labels = []
        for c in self.model.all_courses():
            label = f"{c['ma_khoa']} ({c['lop']})"
            self.cbo_course.addItem(label, c["ma_khoa"])
            course_labels.append(label)
        course_completer = QCompleter(course_labels, self)
        course_completer.setCaseSensitivity(Qt.CaseInsensitive)
        course_completer.setFilterMode(Qt.MatchContains)
        course_completer.activated.connect(self._on_course_entered)
        self.cbo_course.setCompleter(course_completer)

        self._load_students()

    def _load_students(self):
        """Mỗi học viên 1 dòng "Họ tên - ngày sinh" (học viên bảo lưu có ở
        nhiều khóa vẫn chỉ 1 dòng), sắp theo TÊN (từ cuối) rồi họ, ngày sinh."""
        students = {}
        for c in self.model.courses:
            for g in c.get("groups", []):
                for hv in g.get("hoc_vien", []):
                    key = exam_extras.student_key(hv)
                    if key[0] and key not in students:
                        students[key] = hv
        items = sorted(
            students.items(),
            key=lambda kv: (attach_files.given_name_sort_key(kv[1].get("ho_ten", "")), kv[1].get("ngay_sinh", "")),
        )
        self._student_by_label = {}
        model = QStandardItemModel(self)
        model.appendRow(QStandardItem(""))
        for key, hv in items:
            label = hv.get("ho_ten", "") + (f" - {hv['ngay_sinh']}" if hv.get("ngay_sinh") else "")
            self._student_by_label[label] = key
            it = QStandardItem(label)
            it.setData(key, Qt.ItemDataRole.UserRole)
            it.setData(_fold(label), _FOLD_ROLE)
            model.appendRow(it)
        text = self.cbo_student.currentText()
        self.cbo_student.blockSignals(True)
        self.cbo_student.setModel(model)
        self.cbo_student.setEditText(text)
        self.cbo_student.blockSignals(False)
        self._setup_student_completer(model)

    def _setup_student_completer(self, model):
        """Gợi ý khi gõ: lọc theo chuỗi ĐÃ BỎ DẤU (gõ "nguyen van" ra
        "Nguyễn Văn ...", gõ ngày sinh cũng ra) - QCompleter mặc định không
        bỏ dấu nên tự lọc bằng proxy rồi hiện toàn bộ kết quả lọc."""
        proxy = QSortFilterProxyModel(self)
        proxy.setSourceModel(model)
        proxy.setFilterRole(_FOLD_ROLE)
        proxy.setFilterCaseSensitivity(Qt.CaseInsensitive)
        completer = QCompleter(proxy, self)
        completer.setCompletionMode(QCompleter.UnfilteredPopupCompletion)
        completer.setMaxVisibleItems(15)
        completer.activated.connect(self._on_student_chosen)
        self.cbo_student.setCompleter(completer)
        self._student_proxy = proxy
        if not getattr(self, "_student_edit_connected", False):
            self.cbo_student.lineEdit().textEdited.connect(self._on_student_text_edited)
            self._student_edit_connected = True

    def _on_student_text_edited(self, text):
        needle = _fold(text)
        self._student_proxy.setFilterFixedString(needle)
        if needle and self._student_proxy.rowCount():
            self.cbo_student.completer().complete()

    def _on_student_combo_activated(self, index):
        self._on_student_chosen(self.cbo_student.itemText(index))

    def _on_student_chosen(self, label):
        key = self._student_by_label.get(label)
        if key is None:
            return
        self.cbo_student.blockSignals(True)
        self.cbo_student.setEditText(label)
        self.cbo_student.blockSignals(False)
        self._search_student_key(key, label)

    def refresh(self):
        """Nạp lại danh sách giáo viên/khóa từ model (sau khi model.reload())
        - gọi sau khi tab CẬP NHẬT WEB đăng dữ liệu mới. Chạy lại tìm kiếm
        theo giáo viên đang chọn (nếu có) để bảng kết quả không bị cũ."""
        self._reload_extras()  # file kết quả sát hạch/thi tốt nghiệp có thể vừa đổi
        teacher_text = self.cbo_teacher.currentText().strip()
        course = self.cbo_course.currentData()
        student_text = self.cbo_student.currentText().strip()
        kind = self._active[0] if self._active else None
        self._load_filters()
        if kind == "course" and course:
            idx = self.cbo_course.findData(course)
            if idx >= 0:
                self.cbo_course.setCurrentIndex(idx)
                self._search_by_course()
                return
        if kind == "student" and student_text:
            self.cbo_student.setEditText(student_text)
            self._search_by_student()
            return
        if kind == "ky":
            return  # _fill_ky_combo giữ kỳ đang chọn khi kết quả thi nạp xong
        if teacher_text:
            idx = self.cbo_teacher.findText(teacher_text)
            if idx >= 0:
                self.cbo_teacher.blockSignals(True)
                self.cbo_teacher.setCurrentIndex(idx)
                self.cbo_teacher.blockSignals(False)
            self._search_by_teacher(teacher_text)
        else:
            self._show_rows([], "Chọn hoặc nhập tên giáo viên để tra cứu.")

    def _search_by_teacher(self, name=None):
        self._student_needle = None
        if name is None:
            name = self.cbo_teacher.currentText()
        name = name.strip()
        if not name:
            if self._active and self._active[0] == "teacher":
                self._set_active(None)
            self._show_rows([], "Chọn hoặc nhập tên giáo viên để tra cứu.")
            return
        self._set_active("teacher", name)
        rows = self.model.search_by_teacher(name)
        self._show_rows(rows, f"Kết quả tra cứu theo giáo viên '{name}': {len(rows)} khóa")

    def _on_course_entered(self, text=None):
        """Gõ/chọn gợi ý ở ô Mã khóa: khớp đúng 1 mục trong danh sách thì tìm."""
        text = (text if isinstance(text, str) else self.cbo_course.currentText()).strip()
        idx = self.cbo_course.findText(text)
        if idx < 0:
            needle = text.upper()
            hits = [i for i in range(1, self.cbo_course.count()) if needle and needle in self.cbo_course.itemText(i).upper()]
            idx = hits[0] if len(hits) == 1 else -1
        if idx > 0:
            self.cbo_course.blockSignals(True)
            self.cbo_course.setCurrentIndex(idx)
            self.cbo_course.blockSignals(False)
            self._search_by_course()

    def _search_by_course(self):
        ma_khoa = self.cbo_course.currentData()
        if not ma_khoa:
            return
        self._student_needle = None
        self._set_active("course", self.cbo_course.currentText())
        rows = self.model.search_by_course(ma_khoa)
        self._show_rows(rows, f"Kết quả tra cứu theo khóa '{ma_khoa}': {len(rows)} giáo viên/xe")

    def _search_by_student(self):
        """Enter ở ô Học viên: đúng 1 học viên trong danh sách -> học viên đó;
        không thì tìm MỌI học viên có họ tên (bỏ dấu) / ngày sinh chứa chuỗi
        đã gõ."""
        text = self.cbo_student.currentText().strip()
        key = self._student_by_label.get(text)
        if key is not None:
            self._search_student_key(key, text)
            return
        needle = _fold(text)
        if not needle:
            return
        self._run_student_search(lambda hv: _hv_matches(hv, needle), text)

    def _search_student_key(self, key, label):
        self._run_student_search(lambda hv: exam_extras.student_key(hv) == key, label)

    def _run_student_search(self, match, label, kind="student"):
        """Bảng kết quả liệt kê các khóa/xe có học viên khớp `match`; danh
        sách học viên của khóa/xe đang chọn tô vàng các học viên khớp."""
        self._student_needle = match
        self._set_active(kind, label)
        rows, so_hv = [], 0
        for c in self.model.all_courses():
            for r in self.model.search_by_course(c["ma_khoa"]):
                n = sum(1 for hv in r["group"].get("hoc_vien", []) if match(hv))
                if n:
                    rows.append(r)
                    so_hv += n
        self._show_rows(
            rows,
            (f"Kỳ tốt nghiệp {label}: {so_hv} học viên trong {len(rows)} khóa/xe (tô vàng)"
             if kind == "ky" else
             f"Kết quả tìm học viên '{label}': {so_hv} học viên trong {len(rows)} khóa/xe"
             + ("" if rows else " - thử gõ ít chữ hơn hoặc kiểm tra ngày sinh.")),
        )

    # ---------------- bộ lọc đang áp dụng ----------------
    _ACTIVE_STYLE = "QComboBox { border: 2px solid #1a73e8; background: #e8f0fe; }"

    def _set_active(self, kind, text=""):
        """Đặt tiêu chí tra cứu đang dùng: xóa trắng các ô lọc KHÁC (app chỉ
        lọc theo 1 tiêu chí), tô xanh ô đang lọc và ghi rõ ở dòng "Đang lọc"."""
        self._active = (kind, text) if kind else None
        for k, (lbl, cbo, _name) in self._filter_widgets.items():
            on = k == kind
            cbo.setStyleSheet(self._ACTIVE_STYLE if on else "")
            f = lbl.font()
            f.setBold(on)
            lbl.setFont(f)
            if not on and kind is not None:
                self._reset_filter_widget(k)
        if kind:
            name = self._filter_widgets[kind][2]
            self.lbl_active.setText(
                f"<span style='color:#1a73e8'>&#9658; Đang lọc theo <b>{name}</b>: "
                f"<b>{_html_escape(text)}</b></span>"
                "<span style='color:gray'> (mỗi lần chỉ lọc theo 1 tiêu chí - chọn tiêu chí khác "
                "thì ô cũ tự xóa)</span>"
            )
        else:
            self.lbl_active.setText(
                "<span style='color:gray'>Chưa lọc - chọn giáo viên, mã khóa, học viên "
                "hoặc kỳ tốt nghiệp (mỗi lần chỉ lọc theo 1 tiêu chí).</span>"
            )
        self.btn_clear_filter.setEnabled(bool(kind))

    def _reset_filter_widget(self, k):
        """Xóa trắng 1 ô lọc (không phát tín hiệu tìm kiếm)."""
        cbo = self._filter_widgets[k][1]
        if (cbo.currentData() is None) if k == "ky" else not cbo.currentText():
            return  # đã trống - khỏi làm gì (tránh nhảy bảng khi đang gõ)
        cbo.blockSignals(True)
        if k == "student":
            cbo.setEditText("")
        else:
            cbo.setCurrentIndex(0)
            if cbo.isEditable():
                cbo.setEditText("")
        cbo.blockSignals(False)

    def _clear_filter(self):
        kind = self._active[0] if self._active else None
        if kind is None:
            return
        self._student_needle = None
        self._reset_filter_widget(kind)
        self._set_active(None)
        self._show_rows([], "Chọn hoặc nhập tên giáo viên để tra cứu.")

    def _show_rows(self, rows, summary_text):
        self._current_rows = rows
        # Tắt sort trong lúc đổ dữ liệu (tránh dòng bị xáo lúc đang điền từng
        # ô), bật lại sau - mỗi dòng mang theo dict gốc (UserRole ở cột 0) để
        # _on_row_selected lấy đúng chi tiết dù người dùng đã bấm sort cột.
        self.table.setSortingEnabled(False)
        self.table.setRowCount(len(rows))
        for row_idx, r in enumerate(rows):
            thoi_gian = f"{r['tu_ngay']} → {r['den_ngay']}"
            values = [
                r["giao_vien"],
                r["ma_khoa"],
                r["lop"],
                f"{r['xe']} ({r['ca']})" if r.get("ca") else r["xe"],
                r["sdt"],
                str(r["so_hoc_vien"]),
                thoi_gian,
                r["status"],
            ]
            for col, val in enumerate(values):
                item = QTableWidgetItem(val)
                if col == 0:
                    item.setData(Qt.ItemDataRole.UserRole, r)
                self.table.setItem(row_idx, col, item)
        self.table.setSortingEnabled(True)
        self._render_hang_summary(rows)
        self.lbl_detail.setText(summary_text)
        if rows:
            self.table.selectRow(0)
            # selectRow() không phát tín hiệu nếu dòng 0 đã đang được chọn từ
            # trước (vd. tìm kiếm mới nhưng trạng thái chọn không đổi), nên
            # luôn cập nhật chi tiết trực tiếp để tránh hiển thị dữ liệu cũ.
            self._render_detail(rows[0])
        else:
            self.tbl_hoc_vien.setRowCount(0)

    def _render_hang_summary(self, rows):
        summary, total = self.model.summarize_by_hang(rows)
        self.tbl_hang.setSortingEnabled(False)
        self.tbl_hang.setRowCount(len(summary))
        for row_idx, (nam, hang, so_hv) in enumerate(summary):
            self.tbl_hang.setItem(row_idx, 0, QTableWidgetItem(nam))
            self.tbl_hang.setItem(row_idx, 1, QTableWidgetItem(hang))
            item_so_hv = QTableWidgetItem(str(so_hv))
            item_so_hv.setTextAlignment(Qt.AlignCenter)
            self.tbl_hang.setItem(row_idx, 2, item_so_hv)
        self.tbl_hang.setSortingEnabled(True)
        self.lbl_hang_total.setText(f"Tổng cộng: {total} học viên")

    def _on_row_selected(self):
        selected = self.table.selectedItems()
        if not selected:
            return
        item0 = self.table.item(selected[0].row(), 0)
        r = item0.data(Qt.ItemDataRole.UserRole) if item0 else None
        if r is not None:
            self._render_detail(r)

    def _render_detail(self, r):
        self._current_row = r
        self._render_hoc_vien(r["group"])

    def _render_hoc_vien(self, group):
        self._current_group = group
        hoc_vien = group.get("hoc_vien", [])
        self.tbl_hoc_vien.setSortingEnabled(False)
        self.tbl_hoc_vien.setRowCount(len(hoc_vien))
        for row, hv in enumerate(hoc_vien):
            if self._extras is None:
                extra = ["(đang tải...)", "(đang tải...)", ""]
            else:
                extra = exam_extra_values(hv, self._extras)
            values = [
                str(hv["stt"]), hv["ho_ten"], hv.get("ngay_sinh", ""),
                hv.get("ket_qua_thi", ""), hv.get("ngay_tot_nghiep", ""),
                *[str(v) for v in extra], hv.get("dia_chi", ""),
            ]
            hit = bool(self._student_needle and self._student_needle(hv))
            canh_bao = exam_extras.canh_bao_ngay_sinh(hv, self._extras) if self._extras else ""
            for col, val in enumerate(values):
                item = QTableWidgetItem(val)
                if col == 0:
                    item.setData(Qt.ItemDataRole.UserRole, row)  # chỉ số trong group["hoc_vien"]
                if hit:  # học viên khớp tìm kiếm / thi kỳ đang lọc
                    item.setBackground(_HIT_BG)
                if canh_bao and col == 2:  # ngày sinh lệch file kết quả thi
                    item.setBackground(_LECH_BG)
                    item.setToolTip(canh_bao)
                self.tbl_hoc_vien.setItem(row, col, item)
        self.tbl_hoc_vien.setSortingEnabled(True)
        self.tbl_hoc_vien.resizeColumnsToContents()

        # Giữ học viên đang xem (nạp lại kết quả thi xong) / chọn học viên
        # khớp khi đang tìm theo học viên.
        keep = self._selected_hv_index
        target = None
        if self._student_needle:
            target = next((i for i, hv in enumerate(hoc_vien) if self._student_needle(hv)), None)
        elif keep is not None and keep < len(hoc_vien) and group is self._last_group:
            target = keep
        self._last_group = group
        self.tbl_hoc_vien.clearSelection()
        if target is not None:
            for r in range(self.tbl_hoc_vien.rowCount()):
                it = self.tbl_hoc_vien.item(r, 0)
                if it is not None and it.data(Qt.ItemDataRole.UserRole) == target:
                    self.tbl_hoc_vien.selectRow(r)
                    self.tbl_hoc_vien.scrollToItem(it)
                    break
        else:
            self._selected_hv_index = None

    def _on_student_selected(self):
        group = self._current_group
        rows = self.tbl_hoc_vien.selectionModel().selectedRows() if group else []
        if not rows:
            return
        it = self.tbl_hoc_vien.item(rows[0].row(), 0)
        idx = it.data(Qt.ItemDataRole.UserRole) if it else None
        hoc_vien = group.get("hoc_vien", [])
        if idx is None or idx >= len(hoc_vien):
            return
        self._selected_hv_index = idx

    # ---------------- xuất báo cáo ----------------
    def _on_export(self):
        ky_choices = exam_extras.ky_choices(self._extras) if self._extras is not None else None
        dlg = ReportExportDialog(self.model.all_teachers(), self, ky_choices=ky_choices)
        if self._active and self._active[0] == "ky" and self.cbo_ky.currentData() is not None:
            dlg.preselect_ky(self.cbo_ky.currentData())
        if dlg.exec() != ReportExportDialog.Accepted:
            return
        opts = dlg.options()
        if opts["mode"] == MODE_KY:
            if len(opts["ky"]) == 1:
                pham_vi = "_KyTN_" + re.sub(r"[^\w]+", "", opts["ky"][0] or "khongro")
            else:
                pham_vi = f"_{len(opts['ky'])}KyTN"
        elif opts["mode"] == MODE_TIME:
            pham_vi = f"_{opts['tu'].strftime('%Y%m%d')}-{opts['den'].strftime('%Y%m%d')}"
        elif opts["mode"] == MODE_TEACHER and len(opts["teachers"]) == 1:
            pham_vi = "_" + re.sub(r"[^\w]+", "_", opts["teachers"][0], flags=re.UNICODE).strip("_")
        elif opts["mode"] == MODE_TEACHER:
            pham_vi = f"_{len(opts['teachers'])}GV"
        else:
            pham_vi = ""
        default_name = f"BaoCao_GiaoVien{pham_vi}_{datetime.now().strftime('%Y%m%d_%H%M')}.xlsx"
        path, _ = QFileDialog.getSaveFileName(self, "Xuất báo cáo", default_name, "Excel Files (*.xlsx)")
        if not path:
            return

        try:
            sheet_count, so_bao_luu = self._write_report(path, opts)
        except Exception as exc:
            QMessageBox.warning(self, "Không xuất được", str(exc))
            return
        if sheet_count == 0:
            QMessageBox.warning(self, "Không có dữ liệu", "Không có khóa/học viên nào trong phạm vi đã chọn.")
            return
        if opts["mode"] == MODE_KY and getattr(self, "_so_ngoai_bien_che", 0):
            show_export_done(
                self,
                f"Đã xuất báo cáo theo kỳ tốt nghiệp ({sheet_count} giáo viên, {so_bao_luu} học viên "
                f"bảo lưu).\nCó {self._so_ngoai_bien_che} lượt thi của học viên không tìm thấy trong "
                f"biên chế - xem sheet \"Không có trong biên chế\".\n{path}",
                path,
            )
            return
        show_export_done(
            self, f"Đã xuất báo cáo ({sheet_count} giáo viên, {so_bao_luu} học viên bảo lưu):\n{path}", path,
        )

    def _course_in_scope(self, course, opts):
        if opts.get("mode") != MODE_TIME:
            return True
        return report_export_dialog.course_in_range(
            _parse_date(course.get("tu_ngay", "")), _parse_date(course.get("den_ngay", "")),
            opts["tu"], opts["den"], opts["theo"],
        )

    def _khoa_hoc_lai(self, hv, course):
        """Các khóa SAU `course` (bắt đầu muộn hơn) có cùng học viên (họ tên +
        ngày sinh) - học viên bảo lưu đã quay lại học ở khóa nào."""
        start = _parse_date(course.get("tu_ngay", "")) or datetime.min
        later = [
            c for c in self.model._student_courses().get(self.model._student_key(hv), [])
            if c is not course and c.get("ma_khoa") != course.get("ma_khoa")
            and (_parse_date(c.get("tu_ngay", "")) or datetime.min) > start
        ]
        later.sort(key=lambda c: _parse_date(c.get("tu_ngay", "")) or datetime.min)
        return "; ".join(f"{c.get('ma_khoa', '')} ({c.get('lop', '')})" for c in later)

    def _write_report(self, path, opts=None):
        """Xuất báo cáo theo phạm vi `opts` (xem ReportExportDialog.options -
        None = tất cả; không phụ thuộc kết quả tra cứu đang hiển thị) - mỗi
        giáo viên 1 sheet, mỗi dòng là 1 học viên kèm đầy đủ thông tin khóa/xe
        + kết quả thi/ngày tốt nghiệp; sheet CUỐI là danh sách học viên bảo
        lưu (ghi chú có chữ "Bảo lưu") trong cùng phạm vi. Mỗi sheet là 1
        Excel Table (có nút lọc/sort sẵn khi mở trong Excel).
        -> (số sheet giáo viên, số học viên bảo lưu)."""
        opts = opts or {"mode": "all"}
        wb = Workbook()
        wb.remove(wb.active)
        used_names = set()

        # Kết quả sát hạch (mọi lần thi) + các lần trượt/vắng thi tốt nghiệp
        # (ghi cả khi học viên đã đạt sau đó) - xem load_exam_extras.
        extras = self._extras or load_exam_extras(self.model)

        teachers = opts["teachers"] if opts["mode"] == MODE_TEACHER else self.model.all_teachers()
        # Theo kỳ tốt nghiệp: key học viên -> các lần thi ở các kỳ đã chọn.
        ky_map = None
        if opts["mode"] == MODE_KY:
            ky_map = {}
            for ky in opts["ky"]:
                for rec in exam_extras.records_of_ky(extras, ky, opts.get("loai") or exam_extras.TAT_CA):
                    ky_map.setdefault(rec["key"], []).append(rec)
        columns = _with_ky_column(_REPORT_COLUMNS) if ky_map is not None else _REPORT_COLUMNS
        bl_columns = _with_ky_column(_BAO_LUU_COLUMNS) if ky_map is not None else _BAO_LUU_COLUMNS
        keys_written = set()
        bao_luu = []  # [(row, hv)] - không trùng (1 học viên thuộc đúng 1 nhóm)
        bao_luu_seen = set()
        table_idx = 0
        for teacher in teachers:
            rows = [r for r in self.model.search_by_teacher(teacher) if self._course_in_scope(r["course"], opts)]
            if not rows:
                continue
            table_idx += 1
            idx = table_idx
            rows = sorted(rows, key=lambda r: (r["ma_khoa"], r["xe"]))
            out_rows = []
            for r in rows:
                xe = f"{r['xe']} ({r['ca']})" if r.get("ca") else r["xe"]
                course_cols = [
                    r["ma_khoa"], r["lop"], xe, r["sdt"],
                    r["tu_ngay"], r["den_ngay"], r["status"],
                ]
                hoc_vien = r["group"].get("hoc_vien", [])
                if not hoc_vien:
                    if ky_map is None:
                        out_rows.append(course_cols + [""] * (len(columns) - len(course_cols)))
                    continue
                for hv in hoc_vien:
                    key = exam_extras.student_key(hv)
                    if ky_map is not None and key not in ky_map:
                        continue
                    keys_written.add(key)
                    if _la_bao_luu(hv) and id(hv) not in bao_luu_seen:
                        bao_luu_seen.add(id(hv))
                        bao_luu.append((r, hv))
                    # Học viên bảo lưu: mã khóa/lớp ghi theo khóa CŨ.
                    old = self.model.find_old_course(hv, r["course"])
                    if old:
                        hv_course_cols = [old[0], old[1]] + course_cols[2:]
                    else:
                        hv_course_cols = course_cols
                    out_rows.append(hv_course_cols + [
                        hv.get("ho_ten", ""), hv.get("ngay_sinh", ""),
                        hv.get("ghi_chu", ""), hv.get("ket_qua_thi", ""),
                        hv.get("ngay_tot_nghiep", ""),
                        *([_ky_text(ky_map[key])] if ky_map is not None else []),
                        *exam_extra_values(hv, extras),
                        hv.get("dia_chi", ""),
                    ])
            if not out_rows:
                table_idx -= 1
                continue
            ws = wb.create_sheet(_safe_sheet_name(teacher, used_names))
            ws.append(columns)
            for row in out_rows:
                ws.append(row)
            # Tên bảng KHÔNG được giống địa chỉ ô ("Tbl1" = ô cột TBL dòng 1)
            # - nếu giống, Excel báo file lỗi và phải "Repair" khi mở.
            _add_filter_table(ws, f"BangGV_{idx}", idx)

        sheet_count = len(used_names)
        if sheet_count == 0:
            return 0, 0

        # Sheet CUỐI: học viên bảo lưu trong phạm vi đã chọn.
        ws = wb.create_sheet(_safe_sheet_name("HV bảo lưu", used_names))
        ws.append(bl_columns)
        bao_luu.sort(key=lambda x: (x[0]["ma_khoa"], x[0]["giao_vien"], x[1].get("stt") or 0))
        for r, hv in bao_luu:
            xe = f"{r['xe']} ({r['ca']})" if r.get("ca") else r["xe"]
            ws.append([
                hv.get("ho_ten", ""), hv.get("ngay_sinh", ""), hv.get("ghi_chu", ""),
                r["ma_khoa"], r["lop"], r["tu_ngay"], r["den_ngay"], r["giao_vien"], xe,
                self._khoa_hoc_lai(hv, r["course"]),
                hv.get("ket_qua_thi", ""), hv.get("ngay_tot_nghiep", ""),
                *([_ky_text(ky_map[exam_extras.student_key(hv)])] if ky_map is not None else []),
                *exam_extra_values(hv, extras),
                hv.get("dia_chi", ""),
            ])
        if not bao_luu:
            ws.append(["(Không có học viên bảo lưu trong phạm vi đã chọn)"])
        else:
            _add_filter_table(ws, "BangBaoLuu", table_idx + 1)

        # Theo kỳ: học viên thi kỳ đó nhưng không thấy trong biên chế (data.json).
        self._so_ngoai_bien_che = 0
        if ky_map is not None:
            ngoai = [rec for key, recs in ky_map.items() if key not in keys_written for rec in recs]
            self._so_ngoai_bien_che = len(ngoai)
            if ngoai:
                ws = wb.create_sheet(_safe_sheet_name("Không có trong biên chế", used_names))
                ws.append(_KY_NGOAI_COLUMNS)
                ngoai.sort(key=lambda r: (r["ky"] or "", r["khoa"] or "", r["ho_ten"] or ""))
                for rec in ngoai:
                    ws.append([rec.get("ho_ten", ""), rec.get("ngay_sinh", ""), rec.get("ky", ""),
                               rec.get("loai", ""), rec.get("noi_dung", ""), rec.get("khoa", ""),
                               rec.get("hang", "")])
                _add_filter_table(ws, "BangNgoaiBienChe", table_idx + 2)

        wb.save(path)
        return sheet_count, len(bao_luu)
