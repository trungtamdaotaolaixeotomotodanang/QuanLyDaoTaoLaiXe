"""Dialog chọn PHẠM VI cho "Xuất báo cáo..." ở tab TRA CỨU:
- Tất cả khóa học.
- Theo khoảng thời gian: khóa có ngày bắt đầu / ngày kết thúc (người dùng
  chọn) nằm trong khoảng Từ ngày - Đến ngày.
- Theo giáo viên: tick chọn 1 hoặc nhiều giáo viên.
- Theo kỳ tốt nghiệp: tick chọn 1 hoặc nhiều kỳ (Ngày TN trong file kết quả
  thi tốt nghiệp - KHÔNG phải kỳ sát hạch) + lọc kết quả Đạt/Trượt/Vắng -
  chỉ xuất học viên thi các kỳ đó.

options() -> dict dùng cho TraCuuTab._write_report (xem course_in_range)."""
from datetime import date, timedelta

from PySide6.QtCore import QDate, Qt
from PySide6.QtWidgets import (
    QButtonGroup,
    QComboBox,
    QDateEdit,
    QDialog,
    QDialogButtonBox,
    QGridLayout,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QListWidget,
    QListWidgetItem,
    QMessageBox,
    QPushButton,
    QRadioButton,
    QVBoxLayout,
    QWidget,
)

from data_model import DataModel
from exam_extras import KET_QUA_CHOICES, TAT_CA

MODE_ALL, MODE_TIME, MODE_TEACHER, MODE_KY = "all", "time", "teacher", "ky"

# (nhãn, khóa) - cách so khoảng thời gian với ngày của khóa.
THEO_NGAY = [
    ("Ngày bắt đầu HOẶC ngày kết thúc nằm trong khoảng", "either"),
    ("Ngày bắt đầu nằm trong khoảng", "start"),
    ("Ngày kết thúc nằm trong khoảng", "end"),
]

_PRESETS = ["Tháng này", "Tháng trước", "Quý này", "Năm nay", "Năm trước", "Tùy chọn"]


def _preset_range(name, today=None):
    today = today or date.today()
    if name == "Tháng này":
        start = today.replace(day=1)
    elif name == "Tháng trước":
        end = today.replace(day=1) - timedelta(days=1)
        return end.replace(day=1), end
    elif name == "Quý này":
        start = date(today.year, 3 * ((today.month - 1) // 3) + 1, 1)
    elif name == "Năm nay":
        start = date(today.year, 1, 1)
    elif name == "Năm trước":
        return date(today.year - 1, 1, 1), date(today.year - 1, 12, 31)
    else:
        return None
    # Hết tháng/quý/năm chứa `start` (không chỉ tới hôm nay) - khóa sắp
    # bắt đầu/kết thúc trong kỳ vẫn được tính.
    if name == "Tháng này":
        nxt = (start.replace(day=28) + timedelta(days=4)).replace(day=1)
    elif name == "Quý này":
        m = start.month + 3
        nxt = date(start.year + (m > 12), (m - 1) % 12 + 1, 1)
    else:
        nxt = date(start.year + 1, 1, 1)
    return start, nxt - timedelta(days=1)


def _fold(text):
    """Bỏ dấu + viết hoa + gộp khoảng trắng - để gõ "hai" tìm ra "Hải"."""
    return " ".join(DataModel._fold(text).split())


def course_in_range(tu_ngay, den_ngay, tu, den, theo):
    """tu_ngay/den_ngay: datetime (hoặc None) của khóa; tu/den: date khoảng
    chọn; theo: "start"/"end"/"either". Ngày không đọc được -> không khớp."""
    def inside(d):
        return d is not None and tu <= d.date() <= den

    if theo == "start":
        return inside(tu_ngay)
    if theo == "end":
        return inside(den_ngay)
    return inside(tu_ngay) or inside(den_ngay)


class ReportExportDialog(QDialog):
    def __init__(self, teachers, parent=None, ky_choices=None):
        """ky_choices: [(nhãn, kỳ)] từ exam_extras.ky_choices - None = kết
        quả thi đang tải (chưa chọn theo kỳ được)."""
        super().__init__(parent)
        self.setWindowTitle("Xuất báo cáo")
        self.resize(560, 720)
        self._teachers = list(teachers)
        self._ky_choices = list(ky_choices or [])

        v = QVBoxLayout(self)
        v.addWidget(QLabel("Chọn phạm vi dữ liệu cần xuất (mỗi giáo viên 1 sheet, "
                           "sheet cuối là danh sách học viên bảo lưu):"))

        self.grp = QButtonGroup(self)
        self.rb_all = QRadioButton("Tất cả khóa học")
        self.rb_time = QRadioButton("Theo khoảng thời gian")
        self.rb_teacher = QRadioButton("Theo giáo viên")
        self.rb_ky = QRadioButton("Theo kỳ tốt nghiệp" if ky_choices is not None
                                  else "Theo kỳ tốt nghiệp (đang tải kết quả thi... mở lại sau ít giây)")
        self.rb_ky.setEnabled(bool(self._ky_choices))
        for i, rb in enumerate((self.rb_all, self.rb_time, self.rb_teacher, self.rb_ky)):
            self.grp.addButton(rb, i)

        v.addWidget(self.rb_all)

        # ---- khoảng thời gian ----
        v.addWidget(self.rb_time)
        self.box_time = QWidget()
        g = QGridLayout(self.box_time)
        g.setContentsMargins(24, 0, 0, 0)
        g.addWidget(QLabel("Kỳ:"), 0, 0)
        self.cbo_preset = QComboBox()
        self.cbo_preset.addItems(_PRESETS)
        self.cbo_preset.currentTextChanged.connect(self._on_preset)
        g.addWidget(self.cbo_preset, 0, 1, 1, 3)
        g.addWidget(QLabel("Từ ngày:"), 1, 0)
        self.date_tu = self._date_edit()
        g.addWidget(self.date_tu, 1, 1)
        g.addWidget(QLabel("Đến ngày:"), 1, 2)
        self.date_den = self._date_edit()
        g.addWidget(self.date_den, 1, 3)
        g.addWidget(QLabel("Lấy khóa có:"), 2, 0)
        self.cbo_theo = QComboBox()
        for label, key in THEO_NGAY:
            self.cbo_theo.addItem(label, key)
        g.addWidget(self.cbo_theo, 2, 1, 1, 3)
        v.addWidget(self.box_time)
        self.date_tu.dateChanged.connect(self._on_date_edited)
        self.date_den.dateChanged.connect(self._on_date_edited)

        # ---- giáo viên ----
        v.addWidget(self.rb_teacher)
        self.box_teacher = QWidget()
        tv = QVBoxLayout(self.box_teacher)
        tv.setContentsMargins(24, 0, 0, 0)
        row = QHBoxLayout()
        self.txt_search = QLineEdit()
        self.txt_search.setPlaceholderText("Gõ để tìm giáo viên...")
        self.txt_search.setClearButtonEnabled(True)
        self.txt_search.textChanged.connect(self._on_search)
        row.addWidget(self.txt_search, 1)
        btn_all = QPushButton("Chọn hết")
        btn_all.clicked.connect(lambda: self._check_visible(True))
        btn_none = QPushButton("Bỏ chọn")
        btn_none.clicked.connect(lambda: self._check_visible(False))
        row.addWidget(btn_all)
        row.addWidget(btn_none)
        tv.addLayout(row)
        self.lst_teacher = QListWidget()
        for name in self._teachers:
            it = QListWidgetItem(name)
            it.setFlags(it.flags() | Qt.ItemIsUserCheckable)
            it.setCheckState(Qt.Unchecked)
            self.lst_teacher.addItem(it)
        self.lst_teacher.itemChanged.connect(self._update_count)
        tv.addWidget(self.lst_teacher, 1)
        self.lbl_count = QLabel("")
        tv.addWidget(self.lbl_count)
        v.addWidget(self.box_teacher, 1)

        # ---- kỳ tốt nghiệp ----
        v.addWidget(self.rb_ky)
        self.box_ky = QWidget()
        kv = QVBoxLayout(self.box_ky)
        kv.setContentsMargins(24, 0, 0, 0)
        row = QHBoxLayout()
        row.addWidget(QLabel("Kết quả:"))
        self.cbo_loai = QComboBox()
        self.cbo_loai.addItems(KET_QUA_CHOICES)
        row.addWidget(self.cbo_loai)
        row.addStretch(1)
        btn_all = QPushButton("Chọn hết")
        btn_all.clicked.connect(lambda: self._check_ky(True))
        btn_none = QPushButton("Bỏ chọn")
        btn_none.clicked.connect(lambda: self._check_ky(False))
        row.addWidget(btn_all)
        row.addWidget(btn_none)
        kv.addLayout(row)
        self.lst_ky = QListWidget()
        for label, ky in self._ky_choices:
            it = QListWidgetItem(label)
            it.setData(Qt.UserRole, ky)
            it.setFlags(it.flags() | Qt.ItemIsUserCheckable)
            it.setCheckState(Qt.Unchecked)
            self.lst_ky.addItem(it)
        self.lst_ky.itemChanged.connect(self._update_ky_count)
        kv.addWidget(self.lst_ky, 1)
        self.lbl_ky_count = QLabel("")
        kv.addWidget(self.lbl_ky_count)
        v.addWidget(self.box_ky, 1)

        buttons = QDialogButtonBox(QDialogButtonBox.Ok | QDialogButtonBox.Cancel)
        buttons.button(QDialogButtonBox.Ok).setText("Xuất...")
        buttons.button(QDialogButtonBox.Cancel).setText("Hủy")
        buttons.accepted.connect(self._on_accept)
        buttons.rejected.connect(self.reject)
        v.addWidget(buttons)

        self.grp.idToggled.connect(lambda *_: self._sync_enabled())
        self.rb_all.setChecked(True)
        self._on_preset(self.cbo_preset.currentText())
        self._update_count()
        self._update_ky_count()
        self._sync_enabled()

    @staticmethod
    def _date_edit():
        d = QDateEdit()
        d.setCalendarPopup(True)
        d.setDisplayFormat("dd/MM/yyyy")
        return d

    def _on_preset(self, name):
        rng = _preset_range(name)
        if rng is None:
            return
        for w, d in ((self.date_tu, rng[0]), (self.date_den, rng[1])):
            w.blockSignals(True)
            w.setDate(QDate(d.year, d.month, d.day))
            w.blockSignals(False)

    def _on_date_edited(self, *_):
        # Sửa ngày bằng tay -> kỳ thành "Tùy chọn".
        self.cbo_preset.blockSignals(True)
        self.cbo_preset.setCurrentText("Tùy chọn")
        self.cbo_preset.blockSignals(False)

    def _sync_enabled(self):
        self.box_time.setEnabled(self.rb_time.isChecked())
        self.box_teacher.setEnabled(self.rb_teacher.isChecked())
        self.box_ky.setEnabled(self.rb_ky.isChecked())

    def preselect_ky(self, ky):
        """Tab đang lọc theo 1 kỳ -> chọn sẵn kỳ đó."""
        for i in range(self.lst_ky.count()):
            it = self.lst_ky.item(i)
            if it.data(Qt.UserRole) == ky:
                it.setCheckState(Qt.Checked)
                self.lst_ky.scrollToItem(it)
                self.rb_ky.setChecked(True)

    def _check_ky(self, checked):
        state = Qt.Checked if checked else Qt.Unchecked
        self.lst_ky.blockSignals(True)
        for i in range(self.lst_ky.count()):
            self.lst_ky.item(i).setCheckState(state)
        self.lst_ky.blockSignals(False)
        self._update_ky_count()

    def selected_ky(self):
        return [
            self.lst_ky.item(i).data(Qt.UserRole) for i in range(self.lst_ky.count())
            if self.lst_ky.item(i).checkState() == Qt.Checked
        ]

    def _update_ky_count(self, *_):
        self.lbl_ky_count.setText(f"Đã chọn {len(self.selected_ky())}/{len(self._ky_choices)} kỳ.")

    def _on_search(self, text):
        needle = _fold(text)
        for i in range(self.lst_teacher.count()):
            it = self.lst_teacher.item(i)
            it.setHidden(bool(needle) and needle not in _fold(it.text()))

    def _check_visible(self, checked):
        state = Qt.Checked if checked else Qt.Unchecked
        self.lst_teacher.blockSignals(True)
        for i in range(self.lst_teacher.count()):
            it = self.lst_teacher.item(i)
            if not it.isHidden():
                it.setCheckState(state)
        self.lst_teacher.blockSignals(False)
        self._update_count()

    def selected_teachers(self):
        return [
            self.lst_teacher.item(i).text() for i in range(self.lst_teacher.count())
            if self.lst_teacher.item(i).checkState() == Qt.Checked
        ]

    def _update_count(self, *_):
        self.lbl_count.setText(f"Đã chọn {len(self.selected_teachers())}/{len(self._teachers)} giáo viên.")

    def _on_accept(self):
        if self.rb_time.isChecked() and self.date_tu.date() > self.date_den.date():
            QMessageBox.warning(self, "Khoảng thời gian không hợp lệ", "\"Từ ngày\" phải trước hoặc bằng \"Đến ngày\".")
            return
        if self.rb_teacher.isChecked() and not self.selected_teachers():
            QMessageBox.warning(self, "Chưa chọn giáo viên", "Tick chọn ít nhất 1 giáo viên.")
            return
        if self.rb_ky.isChecked() and not self.selected_ky():
            QMessageBox.warning(self, "Chưa chọn kỳ", "Tick chọn ít nhất 1 kỳ tốt nghiệp.")
            return
        self.accept()

    def options(self):
        if self.rb_time.isChecked():
            return {
                "mode": MODE_TIME,
                "tu": self.date_tu.date().toPython(),
                "den": self.date_den.date().toPython(),
                "theo": self.cbo_theo.currentData(),
            }
        if self.rb_teacher.isChecked():
            return {"mode": MODE_TEACHER, "teachers": self.selected_teachers()}
        if self.rb_ky.isChecked():
            return {"mode": MODE_KY, "ky": self.selected_ky(), "loai": self.cbo_loai.currentText() or TAT_CA}
        return {"mode": MODE_ALL}
