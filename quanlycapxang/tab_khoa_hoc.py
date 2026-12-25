"""Tab KHÓA HỌC: CHỈ XEM các khóa trong docs/cap_xang_data.json (xuất bởi app
quản lý giáo viên - nguồn khóa học DUY NHẤT, app này không thêm/sửa khóa).
Muốn chỉnh định mức 1 khóa thì dùng "Sửa định mức..." ở tab CẤP XĂNG
(override theo khóa/xe/giáo viên)."""
from datetime import datetime

from PySide6.QtCore import Qt
from PySide6.QtWidgets import (
    QAbstractItemView,
    QComboBox,
    QFrame,
    QGroupBox,
    QHBoxLayout,
    QHeaderView,
    QLabel,
    QLineEdit,
    QScrollArea,
    QSplitter,
    QTableWidget,
    QVBoxLayout,
    QWidget,
)

from table_expand import add_expand_button
import attach_files
from excel_filter import SORT_ROLE as _SORT_ROLE
from excel_filter import SortItem as _SortItem
from excel_filter import TableFilter, num_sort_key

LIST_COLUMNS = ["Mã khóa", "Lớp", "Từ ngày", "Đến ngày", "Trạng thái", "Số xe", "Số HV"]
GROUP_COLUMNS = ["Giáo viên", "Biển số xe", "Ca", "Số HV", "Định mức (lít/HV)", "Tổng định mức (lít)"]
_COL_GV, _COL_XE, _COL_CA, _COL_HV, _COL_DM, _COL_TONG = range(6)

_COL_LIST_TU_NGAY = 2
_TRANG_THAI_TAT_CA = "Tất cả"
_TRANG_THAI_LOC = [_TRANG_THAI_TAT_CA, "Đang đào tạo", "Đã đào tạo", "Chưa đào tạo"]


def _fmt_so(v):
    return f"{v:g}" if v is not None else ""


def _ro_table(columns):
    """Bảng chỉ xem + lọc kiểu Excel (nút ▼) + sắp xếp khi bấm tiêu đề.
    Bộ lọc gắn ở tbl.col_filter."""
    tbl = QTableWidget()
    tbl.col_filter = TableFilter(tbl)
    tbl.setColumnCount(len(columns))
    tbl.setHorizontalHeaderLabels(columns)
    tbl.setEditTriggers(QTableWidget.NoEditTriggers)
    tbl.setSelectionBehavior(QAbstractItemView.SelectRows)
    tbl.setSelectionMode(QAbstractItemView.SingleSelection)
    tbl.setAlternatingRowColors(True)
    tbl.verticalHeader().setVisible(False)
    return tbl


class KhoaHocTab(QWidget):
    def __init__(self, model, parent=None):
        super().__init__(parent)
        self.model = model
        self._build_ui()
        self.refresh()

    # ---------------- UI ----------------
    def _build_ui(self):
        splitter = QSplitter(Qt.Vertical)
        splitter.addWidget(self._build_list_box())
        splitter.addWidget(self._build_detail_box())
        splitter.setStretchFactor(0, 1)
        splitter.setStretchFactor(1, 1)
        splitter.setChildrenCollapsible(False)
        splitter.setSizes([1, 1])

        content = QWidget()
        v = QVBoxLayout(content)
        v.addWidget(splitter)
        content.setMinimumHeight(560)

        scroll = QScrollArea()
        scroll.setWidgetResizable(True)
        scroll.setFrameShape(QFrame.NoFrame)
        scroll.setWidget(content)
        root = QVBoxLayout(self)
        root.setContentsMargins(0, 0, 0, 0)
        root.addWidget(scroll)

    def _build_list_box(self):
        box = QGroupBox("Danh sách khóa học (từ app quản lý giáo viên)")
        v = QVBoxLayout(box)

        row = QHBoxLayout()
        row.addWidget(QLabel("Tìm:"))
        self.txt_tim = QLineEdit()
        self.txt_tim.setPlaceholderText("Mã khóa, lớp, giáo viên, biển số...")
        self.txt_tim.setMinimumWidth(160)
        self.txt_tim.textChanged.connect(self._render_list)
        row.addWidget(self.txt_tim, 1)
        row.addWidget(QLabel("Trạng thái:"))
        self.cbo_trang_thai = QComboBox()
        self.cbo_trang_thai.addItems(_TRANG_THAI_LOC)
        self.cbo_trang_thai.currentIndexChanged.connect(self._render_list)
        row.addWidget(self.cbo_trang_thai)
        v.addLayout(row)

        self.tbl_list = _ro_table(LIST_COLUMNS)
        self.tbl_list.horizontalHeader().setSectionResizeMode(QHeaderView.ResizeToContents)
        self.tbl_list.horizontalHeader().setStretchLastSection(True)
        self.tbl_list.setMinimumHeight(170)
        self.tbl_list.itemSelectionChanged.connect(self._on_selection_changed)
        self.tbl_list.col_filter.changed.connect(self._on_list_filter_changed)
        # Bấm tên cột để sắp xếp (bấm lại để đảo chiều). Mặc định: khóa mới
        # nhất (Từ ngày giảm dần) lên đầu - người dùng chủ yếu cần khóa gần đây.
        self.tbl_list.setSortingEnabled(True)
        self.tbl_list.sortByColumn(_COL_LIST_TU_NGAY, Qt.DescendingOrder)
        v.addWidget(self.tbl_list, 1)
        add_expand_button(self.tbl_list, "Danh sách khóa học")
        return box

    def _build_detail_box(self):
        self.box_detail = QGroupBox("Chi tiết khóa")
        v = QVBoxLayout(self.box_detail)

        row_info = QHBoxLayout()
        self.lbl_info = QLabel("Chọn 1 khóa ở danh sách trên để xem giáo viên/xe/định mức.")
        self.lbl_info.setWordWrap(True)
        self.lbl_info.setStyleSheet("color: #5b6372;")
        row_info.addWidget(self.lbl_info, 3)
        self.lbl_tong = QLabel("")
        self.lbl_tong.setStyleSheet("font-weight: 700;")
        self.lbl_tong.setAlignment(Qt.AlignRight | Qt.AlignVCenter)
        row_info.addWidget(self.lbl_tong, 2)
        v.addLayout(row_info)

        self.tbl_groups = _ro_table(GROUP_COLUMNS)
        self.tbl_groups.setMinimumHeight(150)
        self.tbl_groups.setSortingEnabled(True)
        header = self.tbl_groups.horizontalHeader()
        # Cột số co theo nội dung (kể cả tiêu đề + nút lọc ▼) - độ rộng cố
        # định trước đây làm tiêu đề "Số HV"/"Định mức" bị nút ▼ đè lên.
        header.setSectionResizeMode(QHeaderView.ResizeToContents)
        header.setSectionResizeMode(_COL_GV, QHeaderView.Stretch)
        v.addWidget(self.tbl_groups, 1)
        add_expand_button(self.tbl_groups, "Giáo viên / xe của khóa")
        return self.box_detail

    # ---------------- danh sách ----------------
    def refresh(self):
        """Vẽ lại danh sách sau đồng bộ GitHub/model.reload."""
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
        trang_thai = self.cbo_trang_thai.currentText()
        courses = [
            c for c in self.model.courses
            if (trang_thai == _TRANG_THAI_TAT_CA or self.model.status_of(c) == trang_thai)
            and self._course_matches(c, needle)
        ]
        # Tắt sắp xếp lúc đổ dữ liệu (bật sẵn thì Qt sắp lại sau MỖI setItem,
        # dòng nhảy lung tung giữa chừng) - bật lại cuối hàm, Qt sắp 1 lần
        # theo cột/chiều người dùng đang chọn.
        selected = self._selected_ma_khoa()
        self.tbl_list.blockSignals(True)
        self.tbl_list.clearSelection()
        self.tbl_list.setSortingEnabled(False)
        self.tbl_list.setRowCount(len(courses))
        for r, c in enumerate(courses):
            groups = c.get("groups", [])
            so_xe = len({g.get("xe") for g in groups})
            so_hv = sum(g.get("so_hoc_vien", 0) or 0 for g in groups)
            values = [
                (c["ma_khoa"], c["ma_khoa"].lower()),
                (c.get("lop", ""), (c.get("lop") or "").lower()),
                (c.get("tu_ngay", ""), _ngay_sort_key(c.get("tu_ngay"))),
                (c.get("den_ngay", ""), _ngay_sort_key(c.get("den_ngay"))),
                (self.model.status_of(c), None),
                (str(so_xe), so_xe),
                (str(so_hv), so_hv),
            ]
            for col, (text, sort_key) in enumerate(values):
                item = _SortItem(text)
                if sort_key is not None:
                    item.setData(_SORT_ROLE, sort_key)
                if col == 0:
                    item.setData(Qt.UserRole, c["ma_khoa"])
                self.tbl_list.setItem(r, col, item)
        self.tbl_list.setSortingEnabled(True)
        self.tbl_list.col_filter.apply()
        # Giữ khóa đang chọn nếu vẫn còn trong danh sách (đổi bộ lọc/tìm/đồng bộ).
        if selected:
            self._select_in_list(selected)
        self.tbl_list.blockSignals(False)
        self._on_selection_changed()

    def _on_list_filter_changed(self):
        # Khóa đang chọn bị lọc ẩn đi -> bỏ chọn (khỏi hiện chi tiết 1 khóa
        # không còn thấy trong danh sách).
        rows = {i.row() for i in self.tbl_list.selectedIndexes()}
        if rows and all(self.tbl_list.isRowHidden(r) for r in rows):
            self.tbl_list.clearSelection()

    def _selected_ma_khoa(self):
        rows = {i.row() for i in self.tbl_list.selectedIndexes()}
        if not rows:
            return None
        item = self.tbl_list.item(rows.pop(), 0)
        return item.data(Qt.UserRole) if item else None

    def _select_in_list(self, ma_khoa):
        for r in range(self.tbl_list.rowCount()):
            it = self.tbl_list.item(r, 0)
            if it and it.data(Qt.UserRole) == ma_khoa and not self.tbl_list.isRowHidden(r):
                self.tbl_list.selectRow(r)
                self.tbl_list.scrollToItem(it)
                return

    def _course_by_code(self, ma_khoa):
        return next((c for c in self.model.courses if c["ma_khoa"] == ma_khoa), None)

    # ---------------- chi tiết ----------------
    def _on_selection_changed(self):
        ma_khoa = self._selected_ma_khoa()
        course = self._course_by_code(ma_khoa) if ma_khoa else None
        self._show_course(course)

    def _show_course(self, course):
        self.tbl_groups.setSortingEnabled(False)
        self.tbl_groups.setRowCount(0)
        if course is None:
            self.box_detail.setTitle("Chi tiết khóa")
            self.lbl_info.setText("Chọn 1 khóa ở danh sách trên để xem giáo viên/xe/định mức.")
            self.lbl_tong.setText("")
            self.tbl_groups.setSortingEnabled(True)
            self.tbl_groups.col_filter.apply()
            return
        self.box_detail.setTitle(f"Khóa {course['ma_khoa']} ({course.get('lop', '')})")
        self.lbl_info.setText(
            f"Từ {course.get('tu_ngay', '?')} đến {course.get('den_ngay', '?')} - "
            f"{self.model.status_of(course)}. Chỉ xem; sửa định mức: bấm đúp ô Định mức/HV ở tab ĐỊNH MỨC XĂNG."
        )
        tong_hv = 0
        tong_lit = 0.0
        thieu = False
        groups = course.get("groups", [])
        self.tbl_groups.setRowCount(len(groups))
        for r, g in enumerate(groups):
            hv = g.get("so_hoc_vien", 0) or 0
            dm = g.get("dinh_muc")
            if dm is None:
                dm, _ = self.model.dinh_muc_of_group(g)
            tong_hv += hv
            if dm is not None:
                tong_lit += hv * dm
            else:
                thieu = True
            tong = hv * dm if dm is not None else None
            values = [
                (g.get("giao_vien", ""), None), (g.get("xe", ""), None), (g.get("ca", ""), None),
                (str(hv), float(hv)), (_fmt_so(dm), num_sort_key(dm)),
                (_fmt_so(tong), num_sort_key(tong)),
            ]
            for col, (text, key) in enumerate(values):
                item = _SortItem(text)
                if key is not None:
                    item.setData(_SORT_ROLE, key)
                self.tbl_groups.setItem(r, col, item)
        self.tbl_groups.setSortingEnabled(True)
        self.tbl_groups.col_filter.apply()
        text = f"Tổng: {tong_hv} HV - {tong_lit:g} lít"
        if thieu:
            text += " (chưa tính dòng chưa có định mức)"
        self.lbl_tong.setText(text)


def _ngay_sort_key(text):
    """Khóa sắp xếp cho ô ngày dd/MM/yyyy: "yyyymmdd" (so chuỗi = so ngày);
    ngày trống/sai định dạng = "" -> luôn xếp đầu khi tăng dần."""
    try:
        return datetime.strptime(text or "", "%d/%m/%Y").strftime("%Y%m%d")
    except ValueError:
        return ""
