"""Tab KHÓA HỌC: xem các khóa trong docs/cap_xang_data.json (xuất bởi app
quản lý giáo viên) + khóa THÊM TAY để cấp xăng trước (khoa_hoc_store) - bên
quản lý giáo viên có khóa đó thì bản chính thức ghi đè (khoa_tay.py).
Bảng chi tiết khóa: bấm đúp ô "Số HV" hoặc "Định mức (lít/HV)" để SỬA TAY
riêng cho (khóa, xe, giáo viên, ca) đó (dinh_muc_override_store) - để trống
là quay về số gốc. Mọi tab khác tính theo số đã sửa.
Dòng giáo viên/xe thêm, sửa, xóa được (phan_cong.py) - vd thầy dạy cả lớp.
Cột "Điều chỉnh": bấm đúp gõ +/- số lít rồi lý do (vd "+5 dư của khóa
trước") - số lít đó cộng/trừ vào "Tổng định mức" (mọi tab)."""
import re
from datetime import datetime

from PySide6.QtCore import Qt, QTimer, Signal
from PySide6.QtGui import QColor, QFont
from PySide6.QtWidgets import (
    QAbstractItemView,
    QComboBox,
    QFrame,
    QGroupBox,
    QHBoxLayout,
    QHeaderView,
    QInputDialog,
    QLabel,
    QLineEdit,
    QMessageBox,
    QPushButton,
    QScrollArea,
    QSplitter,
    QStyledItemDelegate,
    QTableWidget,
    QVBoxLayout,
    QWidget,
)

from table_expand import add_expand_button
import attach_files
import dinh_muc_override_store
import khoa_hoc_store
import khoa_tay
import phan_cong
from excel_filter import SORT_ROLE as _SORT_ROLE
from excel_filter import SortItem as _SortItem
from excel_filter import TableFilter, num_sort_key
from khoa_tay_dialog import KhoaTayDialog, ThongBaoGhiDe, hoi
from phan_cong_dialog import DongPhanCongDialog, KhoiPhucDialog, phieu_bo_roi

LIST_COLUMNS = ["Mã khóa", "Lớp", "Từ ngày", "Đến ngày", "Trạng thái", "Số xe", "Số HV", "Nguồn"]
GROUP_COLUMNS = ["Giáo viên", "Biển số xe", "Ca", "Số HV", "Định mức (lít/HV)",
                 "Điều chỉnh (+/- lít, lý do)", "Tổng định mức (lít)"]
_COL_GV, _COL_XE, _COL_CA, _COL_HV, _COL_DM, _COL_DC, _COL_TONG = range(7)

# Chữ hướng dẫn hiện mờ trong ô "Điều chỉnh" còn trống + trong ô gõ.
_HUONG_DAN_DC = "Bấm đúp, gõ vd: +5 dư của khóa trước / -10 xe hư"
_DC_RE = re.compile(
    r"^\s*([+-])?\s*(\d+(?:[.,]\d+)?)\s*(?:lít|lit|l(?![a-zà-ỹ]))?\s*[-:–,.]?\s*(.*)$",
    re.IGNORECASE | re.DOTALL,
)


def parse_dieu_chinh(text):
    """'+5 dư của khóa trước' -> (5.0, 'dư của khóa trước'); '-10 lít xe hư'
    -> (-10.0, 'xe hư'); '' -> (0.0, ''); không bắt đầu bằng số -> None."""
    text = (text or "").strip()
    if not text:
        return 0.0, ""
    m = _DC_RE.match(text)
    if not m:
        return None
    lit = float(m.group(2).replace(",", "."))
    if m.group(1) == "-":
        lit = -lit
    return lit, m.group(3).strip()


def _dc_hien_thi(lit, ghi_chu):
    return f"{lit:+g}" + (f" {ghi_chu}" if ghi_chu else "") if lit else ""


class _DieuChinhDelegate(QStyledItemDelegate):
    """Ô "Điều chỉnh": trống thì vẽ chữ hướng dẫn mờ; bấm đúp mở ô gõ có
    placeholder hướng dẫn. Nội dung KHÔNG ghi thẳng vào bảng - giao cho
    tab lưu (kiểm tra hợp lệ, lưu file, vẽ lại)."""

    def __init__(self, on_commit, parent=None):
        super().__init__(parent)
        self._on_commit = on_commit

    def paint(self, painter, option, index):
        super().paint(painter, option, index)
        if index.data():
            return
        painter.save()
        font = QFont(option.font)
        font.setItalic(True)
        painter.setFont(font)
        painter.setPen(QColor("#9aa0a6"))
        painter.drawText(option.rect.adjusted(4, 0, -4, 0), Qt.AlignVCenter | Qt.AlignLeft, _HUONG_DAN_DC)
        painter.restore()

    def createEditor(self, parent, option, index):
        editor = QLineEdit(parent)
        editor.setPlaceholderText(_HUONG_DAN_DC)
        editor.setToolTip(
            "Gõ +/- số lít trước rồi lý do. Vd: +5 dư của khóa trước, -10 xe hư cấp bớt.\n"
            "Số lít này được cộng/trừ vào Tổng định mức. Xóa trống = bỏ điều chỉnh.\n"
            "Enter để lưu, Esc để hủy."
        )
        return editor

    def setEditorData(self, editor, index):
        editor.setText(index.data() or "")

    def setModelData(self, editor, model, index):
        row, text = index.row(), editor.text()
        # Lưu sau khi Qt đóng xong ô gõ (bảng sẽ bị đổ lại).
        QTimer.singleShot(0, lambda: self._on_commit(row, text))

_MAU_SUA_TAY = QColor("#fff3b0")  # ô số đã sửa tay
_MAU_THEM_TAY = QColor("#dbeafe")  # khóa thêm tay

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
    # Vừa sửa tay số HV/định mức - main.py vẽ lại các tab khác + đẩy lên GitHub.
    du_lieu_da_doi = Signal()
    # Vừa thêm/sửa/xóa khóa thêm tay (model đã reload).
    khoa_tay_da_doi = Signal()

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

        scroll = QScrollArea()
        scroll.setWidgetResizable(True)
        scroll.setFrameShape(QFrame.NoFrame)
        scroll.setWidget(content)
        root = QVBoxLayout(self)
        root.setContentsMargins(0, 0, 0, 0)
        root.addWidget(scroll)

    def _build_list_box(self):
        box = QGroupBox("Danh sách khóa học (từ app quản lý giáo viên + thêm tay)")
        v = QVBoxLayout(box)

        row = QHBoxLayout()
        b = QPushButton("+ Thêm khóa học...")
        b.setObjectName("primary")
        b.setToolTip("Thêm khóa mà app quản lý giáo viên chưa có, để cấp xăng trước.")
        b.clicked.connect(self._them_khoa)
        row.addWidget(b)
        self.btn_sua_khoa = QPushButton("Sửa khóa thêm tay...")
        self.btn_sua_khoa.clicked.connect(self._sua_khoa)
        row.addWidget(self.btn_sua_khoa)
        self.btn_xoa_khoa = QPushButton("Xóa khóa thêm tay")
        self.btn_xoa_khoa.clicked.connect(self._xoa_khoa)
        row.addWidget(self.btn_xoa_khoa)
        self.btn_da_ghi_de = QPushButton("")
        self.btn_da_ghi_de.setToolTip("Xem lại các khóa thêm tay đã được thông tin bên quản lý giáo viên ghi đè.")
        self.btn_da_ghi_de.clicked.connect(self._xem_da_ghi_de)
        row.addWidget(self.btn_da_ghi_de)
        row.addStretch(1)
        v.addLayout(row)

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

        row = QHBoxLayout()
        self.btn_them_dong = QPushButton("+ Thêm giáo viên/xe...")
        self.btn_them_dong.setToolTip("Thêm giáo viên + xe vào khóa này, vd thầy dạy cả lớp.")
        self.btn_them_dong.clicked.connect(lambda: self._mo_dong(None))
        self.btn_sua_dong = QPushButton("Sửa dòng...")
        self.btn_sua_dong.clicked.connect(lambda: self._mo_dong(self._dong_dang_chon()))
        self.btn_xoa_dong = QPushButton("Xóa dòng")
        self.btn_xoa_dong.clicked.connect(self._xoa_dong)
        self.btn_khoi_phuc = QPushButton("")
        self.btn_khoi_phuc.setToolTip("Xem các dòng của app quản lý giáo viên đã bị sửa/xóa ở đây, trả lại như gốc.")
        self.btn_khoi_phuc.clicked.connect(self._khoi_phuc_dong)
        for b in (self.btn_them_dong, self.btn_sua_dong, self.btn_xoa_dong, self.btn_khoi_phuc):
            row.addWidget(b)
        row.addStretch(1)
        v.addLayout(row)

        self.tbl_groups = _ro_table(GROUP_COLUMNS)
        self.tbl_groups.itemSelectionChanged.connect(self._ve_nut_dong)
        self.tbl_groups.setMinimumHeight(150)
        self.tbl_groups.setSortingEnabled(True)
        header = self.tbl_groups.horizontalHeader()
        # Cột số co theo nội dung (kể cả tiêu đề + nút lọc ▼) - độ rộng cố
        # định trước đây làm tiêu đề "Số HV"/"Định mức" bị nút ▼ đè lên.
        header.setSectionResizeMode(QHeaderView.ResizeToContents)
        header.setSectionResizeMode(_COL_GV, QHeaderView.Stretch)
        # Cột điều chỉnh đủ rộng cho chữ hướng dẫn, người dùng kéo rộng thêm được.
        header.setSectionResizeMode(_COL_DC, QHeaderView.Interactive)
        self.tbl_groups.setColumnWidth(_COL_DC, 380)
        self.tbl_groups.setItemDelegateForColumn(_COL_DC, _DieuChinhDelegate(self._luu_dieu_chinh, self.tbl_groups))
        self.tbl_groups.cellDoubleClicked.connect(self._on_group_double_clicked)
        v.addWidget(self.tbl_groups, 1)
        add_expand_button(self.tbl_groups, "Giáo viên / xe của khóa")
        return self.box_detail

    # ---------------- danh sách ----------------
    def refresh(self):
        """Vẽ lại danh sách sau đồng bộ GitHub/model.reload."""
        n = len(khoa_hoc_store.load()["da_ghi_de"])
        self.btn_da_ghi_de.setText(f"Khóa đã được ghi đè ({n})")
        self.btn_da_ghi_de.setVisible(n > 0)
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
            so_hv = phan_cong.so_hv_lop(groups)
            values = [
                (c["ma_khoa"], c["ma_khoa"].lower()),
                (c.get("lop", ""), (c.get("lop") or "").lower()),
                (c.get("tu_ngay", ""), _ngay_sort_key(c.get("tu_ngay"))),
                (c.get("den_ngay", ""), _ngay_sort_key(c.get("den_ngay"))),
                (self.model.status_of(c), None),
                (str(so_xe), so_xe),
                (str(so_hv), so_hv),
                ("Thêm tay" if c.get("them_tay") else "App quản lý GV", None),
            ]
            for col, (text, sort_key) in enumerate(values):
                item = _SortItem(text)
                if sort_key is not None:
                    item.setData(_SORT_ROLE, sort_key)
                if col == 0:
                    item.setData(Qt.UserRole, c["ma_khoa"])
                if c.get("them_tay"):
                    item.setBackground(_MAU_THEM_TAY)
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
        tay = bool(course and course.get("them_tay"))
        self.btn_sua_khoa.setEnabled(tay)
        self.btn_xoa_khoa.setEnabled(tay)
        self._show_course(course)

    # ---------------- khóa thêm tay ----------------
    def _them_khoa(self):
        self._mo_dialog(None)

    def _sua_khoa(self):
        course = self._course_by_code(self._selected_ma_khoa())
        if course and course.get("them_tay"):
            self._mo_dialog(course)

    def _mo_dialog(self, course):
        dlg = KhoaTayDialog(self.model, course, self)
        if dlg.exec() != KhoaTayDialog.DialogCode.Accepted:
            return
        self.model.reload()
        self.txt_tim.clear()
        self.cbo_trang_thai.setCurrentIndex(0)
        self.tbl_list.col_filter.clear_all()
        self.refresh()
        self._select_in_list(dlg.ma_khoa)
        self.khoa_tay_da_doi.emit()

    def _xoa_khoa(self):
        course = self._course_by_code(self._selected_ma_khoa())
        if not course or not course.get("them_tay"):
            return
        phieu = khoa_tay.phieu_cua(course["ma_khoa"])
        if phieu:
            QMessageBox.warning(self, "Chưa xóa được", f"Khóa {course['lop']} đã cấp {len(phieu)} phiếu. Xóa các phiếu đó "
                                "ở tab CẤP XĂNG trước, hoặc sửa lại khóa này.")
            return
        nut = QMessageBox.StandardButton
        if QMessageBox.question(self, "Xóa khóa thêm tay", f"Xóa khóa {course['lop']}?", nut.Yes | nut.No, nut.No) != nut.Yes:
            return
        dinh_muc_override_store.chuyen(course["ma_khoa"], course["ma_khoa"], lambda *_: None)
        khoa_hoc_store.delete_course(course["ma_khoa"])
        self.model.reload()
        self.refresh()
        self.khoa_tay_da_doi.emit()

    def _xem_da_ghi_de(self):
        ThongBaoGhiDe(khoa_hoc_store.load()["da_ghi_de"][::-1], lich_su=True, parent=self).exec()

    # ---------------- thêm/sửa/xóa dòng giáo viên + xe ----------------
    def _dong_dang_chon(self):
        rows = {i.row() for i in self.tbl_groups.selectedIndexes()}
        head = self.tbl_groups.item(rows.pop(), 0) if rows else None
        ref = head.data(Qt.UserRole) if head else None
        course = self._course_by_code(ref[0]) if ref else None
        return course["groups"][ref[1]] if course else None

    def _ve_nut_dong(self):
        course = self._course_by_code(self._selected_ma_khoa())
        co = course is not None and self._dong_dang_chon() is not None
        self.btn_them_dong.setEnabled(course is not None)
        self.btn_sua_dong.setEnabled(co)
        self.btn_xoa_dong.setEnabled(co)
        n = len(course.get("phan_cong_muc", [])) if course else 0
        self.btn_khoi_phuc.setText(f"Dòng gốc đã sửa/xóa ({n})...")
        self.btn_khoi_phuc.setVisible(n > 0)

    def _mo_dong(self, g):
        course = self._course_by_code(self._selected_ma_khoa())
        if course is None:
            return
        dlg = DongPhanCongDialog(self.model, course, g, self)
        if dlg.exec() == DongPhanCongDialog.DialogCode.Accepted:
            self._dong_da_doi(dlg.moi)

    def _xoa_dong(self):
        course, g = self._course_by_code(self._selected_ma_khoa()), self._dong_dang_chon()
        if course is None or g is None:
            return
        if course.get("them_tay") and len(course["groups"]) == 1:
            QMessageBox.warning(self, "Chưa xóa được", "Khóa thêm tay phải còn ít nhất 1 giáo viên. Muốn bỏ cả khóa thì "
                                "bấm \"Xóa khóa thêm tay\".")
            return
        text = f"Xóa {phan_cong.ten_dong(g)} khỏi khóa {course.get('lop') or course['ma_khoa']}?"
        if not (g.get("them_dong") or course.get("them_tay")):
            text += ("\n\nChỉ bỏ trong app cấp xăng, app quản lý giáo viên không đổi. Lấy lại được bằng nút "
                     "\"Dòng gốc đã sửa/xóa\".")
        if self.model.group_dinh_muc(course, g)[2] or g.get("so_hoc_vien_sua_tay") or g.get("dieu_chinh_lit"):
            text += "\n\nSố đã sửa tay (số HV, định mức, điều chỉnh) của dòng này cũng bị bỏ."
        phieu = phieu_bo_roi(course, g)
        if phieu:
            text += (f"\n\nLƯU Ý: đã cấp {len(phieu)} phiếu ({sum(p.get('so_luong') or 0 for p in phieu):g} lít) cho giáo "
                     "viên này trong khóa. Các phiếu đó vẫn còn nhưng sẽ không khớp phân công nữa.")
        if hoi(self, "Xóa dòng", text):
            phan_cong.xoa(course, g)
            self._dong_da_doi()

    def _khoi_phuc_dong(self):
        course = self._course_by_code(self._selected_ma_khoa())
        if course and KhoiPhucDialog(course, self).exec() == KhoiPhucDialog.DialogCode.Accepted:
            self._dong_da_doi()

    def _dong_da_doi(self, chon=None):
        self.model.reload()
        self.khoa_tay_da_doi.emit()  # main.py vẽ lại mọi tab (cả tab này) + đẩy lên GitHub
        if chon is None:
            return
        for r in range(self.tbl_groups.rowCount()):
            ma, i = self.tbl_groups.item(r, 0).data(Qt.UserRole)
            if phan_cong.khoa_dong(self._course_by_code(ma)["groups"][i]) == phan_cong.khoa_dong(chon):
                self.tbl_groups.selectRow(r)
                self.tbl_groups.scrollToItem(self.tbl_groups.item(r, 0))
                return

    def _show_course(self, course):
        self._do_bang_nhom(course)
        self._ve_nut_dong()

    def _do_bang_nhom(self, course):
        self.tbl_groups.setSortingEnabled(False)
        self.tbl_groups.setRowCount(0)
        if course is None:
            self.box_detail.setTitle("Chi tiết khóa")
            self.lbl_info.setText("Chọn 1 khóa ở danh sách trên để xem giáo viên/xe/định mức.")
            self.lbl_tong.setText("")
            self.tbl_groups.setSortingEnabled(True)
            self.tbl_groups.col_filter.apply()
            return
        tam = course["ma_khoa"].startswith(khoa_tay.MA_TAM)
        self.box_detail.setTitle(f"Khóa {course.get('lop', '')} (chưa có mã khóa)" if tam
                                 else f"Khóa {course['ma_khoa']} ({course.get('lop', '')})")
        self.lbl_info.setText(
            ("Khóa THÊM TAY, chờ app quản lý giáo viên. " if course.get("them_tay") else "") + f"Từ {course.get('tu_ngay', '?')} đến {course.get('den_ngay', '?')} - "
            f"{self.model.status_of(course)}. Bấm đúp ô Số HV hoặc Định mức để sửa riêng cho "
            "khóa này (để trống = về số gốc); bấm đúp ô Điều chỉnh để cộng/trừ lít vào tổng "
            "định mức (vd \"+5 dư của khóa trước\"); ô tô vàng là số đã sửa tay, tô xanh là dòng thêm tay."
        )
        tong_hv = 0
        tong_lit = 0.0
        thieu = False
        groups = course.get("groups", [])
        overrides = dinh_muc_override_store.load()["overrides"]
        self.tbl_groups.setRowCount(len(groups))
        for r, g in enumerate(groups):
            hv = g.get("so_hoc_vien", 0) or 0
            dm, dm_goc, ov = self.model.group_dinh_muc(course, g, overrides)
            tong_co_dinh = (ov or {}).get("tong_lit")  # tổng sửa tay ở tab CẤP XĂNG
            tong_chua_dc = tong_co_dinh if tong_co_dinh is not None else (hv * dm if dm is not None else None)
            dc_lit = g.get("dieu_chinh_lit") or 0.0
            dc_ghi_chu = g.get("dieu_chinh_ghi_chu", "")
            tong = tong_chua_dc + dc_lit if tong_chua_dc is not None else None
            tong_hv += 0 if g.get("day_ca_lop") else hv
            if tong is not None:
                tong_lit += tong
            else:
                thieu = True
            values = [
                (g.get("giao_vien", ""), None), (g.get("xe", ""), None), (g.get("ca", ""), None),
                (f"{hv} (cả lớp)" if g.get("day_ca_lop") else str(hv), float(hv)), (_fmt_so(dm), num_sort_key(dm)),
                (_dc_hien_thi(dc_lit, dc_ghi_chu), dc_lit),
                (_fmt_so(tong), num_sort_key(tong)),
            ]
            for col, (text, key) in enumerate(values):
                item = _SortItem(text)
                if key is not None:
                    item.setData(_SORT_ROLE, key)
                if col == 0:
                    item.setData(Qt.UserRole, (course["ma_khoa"], r))
                if col in (_COL_GV, _COL_XE, _COL_CA):
                    goc = g.get("goc_phan_cong")
                    if g.get("them_dong"):
                        item.setBackground(_MAU_THEM_TAY)
                        item.setToolTip("Dòng thêm tay trong app cấp xăng. Bấm đúp để sửa.")
                    elif goc and goc[phan_cong.COT[col]] != text:
                        item.setBackground(_MAU_SUA_TAY)
                        item.setToolTip(f"Đã sửa tay - gốc: {goc[phan_cong.COT[col]] or '(trống)'}")
                    else:
                        item.setToolTip("Bấm đúp để sửa dòng này")
                if col == _COL_HV and g.get("so_hoc_vien_sua_tay"):
                    item.setBackground(_MAU_SUA_TAY)
                    item.setToolTip(f"Đã sửa tay - số gốc: {g.get('so_hoc_vien_goc', 0)} HV")
                elif col == _COL_DM and ov and ov.get("dinh_muc") is not None:
                    item.setBackground(_MAU_SUA_TAY)
                    item.setToolTip(f"Đã sửa tay - định mức gốc: {_fmt_so(dm_goc) or 'chưa có'} lít/HV")
                elif col == _COL_DC:
                    if dc_lit:
                        item.setBackground(_MAU_SUA_TAY)
                    item.setToolTip(
                        "Bấm đúp để gõ +/- số lít rồi lý do, vd: +5 dư của khóa trước, -10 xe hư.\n"
                        "Số lít được cộng/trừ vào Tổng định mức. Xóa trống = bỏ điều chỉnh."
                    )
                elif col == _COL_TONG and (tong_co_dinh is not None or dc_lit):
                    item.setBackground(_MAU_SUA_TAY)
                    goc = ("Tổng số lít sửa tay cố định (nút \"Sửa định mức...\" tab CẤP XĂNG)"
                           if tong_co_dinh is not None else f"{hv} HV × {_fmt_so(dm)} lít/HV")
                    if dc_lit and tong_chua_dc is not None:
                        goc += f" = {_fmt_so(tong_chua_dc)} lít, điều chỉnh {dc_lit:+g} lít"
                        goc += f" ({dc_ghi_chu})" if dc_ghi_chu else ""
                        goc += f" = {_fmt_so(tong)} lít"
                    item.setToolTip(goc)
                elif col == _COL_HV and g.get("day_ca_lop"):
                    item.setToolTip("Dạy cả lớp: tự lấy tổng số HV của khóa, không cộng thêm vào tổng. Bấm đúp để sửa.")
                elif col in (_COL_HV, _COL_DM):
                    item.setToolTip("Bấm đúp để sửa riêng cho khóa này")
                self.tbl_groups.setItem(r, col, item)
        self.tbl_groups.setSortingEnabled(True)
        self.tbl_groups.col_filter.apply()
        text = f"Tổng: {tong_hv} HV - {tong_lit:g} lít"
        if thieu:
            text += " (chưa tính dòng chưa có định mức)"
        self.lbl_tong.setText(text)


    # ---------------- sửa tay số HV / định mức ----------------
    def _on_group_double_clicked(self, row, col):
        if col == _COL_DC:
            item = self.tbl_groups.item(row, col)
            if item is not None:
                self.tbl_groups.editItem(item)
            return
        if col in (_COL_GV, _COL_XE, _COL_CA):
            QTimer.singleShot(0, lambda: self._mo_dong(self._dong_dang_chon()))
            return
        if col not in (_COL_HV, _COL_DM):
            return
        head = self.tbl_groups.item(row, 0)
        ref = head.data(Qt.UserRole) if head else None
        course = self._course_by_code(ref[0]) if ref else None
        if course is None:
            return
        g = course["groups"][ref[1]]
        ma_khoa, xe, gv, ca = course["ma_khoa"], g.get("xe", ""), g.get("giao_vien", ""), g.get("ca", "")
        ai = f"GV {gv} - xe {xe}" + (f" ({ca})" if ca else "") + f" - khóa {ma_khoa}"
        if col == _COL_HV:
            changed = self._sua_so_hv(course, g, ai)
        else:
            changed = self._sua_dinh_muc(course, g, ai)
        if changed:
            # Vẽ lại sau khi Qt xử lý xong sự kiện bấm đúp (bảng bị đổ lại).
            QTimer.singleShot(0, self._render_list)
            self.du_lieu_da_doi.emit()

    def _luu_dieu_chinh(self, row, text):
        head = self.tbl_groups.item(row, 0)
        ref = head.data(Qt.UserRole) if head else None
        course = self._course_by_code(ref[0]) if ref else None
        if course is None:
            return
        g = course["groups"][ref[1]]
        kq = parse_dieu_chinh(text)
        if kq is None:
            QMessageBox.warning(
                self, "Điều chỉnh không hợp lệ",
                f"'{text.strip()}' chưa đúng dạng.\n\nGõ +/- số lít TRƯỚC rồi mới tới lý do, vd:\n"
                "  +5 dư của khóa trước\n  -10 xe hư cấp bớt",
            )
            return
        lit, ghi_chu = kq
        if lit == (g.get("dieu_chinh_lit") or 0.0) and ghi_chu == g.get("dieu_chinh_ghi_chu", ""):
            return
        if not lit and ghi_chu:
            QMessageBox.warning(self, "Điều chỉnh không hợp lệ", "Số lít điều chỉnh phải khác 0.")
            return
        self.model.set_dieu_chinh(course["ma_khoa"], g.get("xe", ""), g.get("giao_vien", ""),
                                  g.get("ca", ""), lit, ghi_chu)
        self._render_list()
        self.du_lieu_da_doi.emit()

    def _ask_number(self, title, label, current):
        text, ok = QInputDialog.getText(self, title, label, QLineEdit.Normal, current)
        if not ok:
            return None, False
        return text.strip().replace(",", "."), True

    def _sua_so_hv(self, course, g, ai):
        goc = g.get("so_hoc_vien_goc", g.get("so_hoc_vien", 0))
        nguon = ("tổng số HV của khóa" if g.get("day_ca_lop") else "lúc thêm dòng" if g.get("them_dong")
                 else "lúc thêm khóa" if course.get("them_tay") else "từ app quản lý giáo viên")
        text, ok = self._ask_number(
            "Sửa số học viên",
            f"Số học viên tính xăng của {ai}.\n"
            f"Số gốc ({nguon}): {goc} HV.\n\n"
            "Nhập số mới (để trống = dùng lại số gốc):",
            str(g.get("so_hoc_vien", 0)),
        )
        if not ok:
            return False
        args = (course["ma_khoa"], g.get("xe", ""), g.get("giao_vien", ""), g.get("ca", ""))
        if text == "":
            if not g.get("so_hoc_vien_sua_tay"):
                return False
            self.model.clear_so_hoc_vien_override(*args)
            return True
        try:
            moi = float(text)
            if moi < 0 or moi != int(moi):
                raise ValueError
            moi = int(moi)
        except ValueError:
            QMessageBox.warning(self, "Số không hợp lệ", f"'{text}' không phải số học viên hợp lệ (số nguyên ≥ 0).")
            return False
        if moi == goc:
            self.model.clear_so_hoc_vien_override(*args)  # trùng số gốc = bỏ sửa tay
        elif moi != g.get("so_hoc_vien"):
            self.model.set_so_hoc_vien_override(*args, moi)
        else:
            return False
        return True

    def _sua_dinh_muc(self, course, g, ai):
        dm, goc, ov = self.model.group_dinh_muc(course, g)
        canh_bao = ""
        if ov and ov.get("tong_lit") is not None:
            canh_bao = (f"\nLưu ý: đang dùng TỔNG định mức sửa tay {_fmt_so(ov['tong_lit'])} lít "
                        "(tab CẤP XĂNG) - nhập định mức/HV sẽ thay cho tổng đó.\n")
        text, ok = self._ask_number(
            "Sửa định mức",
            f"Định mức (lít/học viên) của {ai}.\n"
            f"Định mức gốc (xe + giáo viên): {_fmt_so(goc) or 'chưa có'} lít/HV.\n{canh_bao}\n"
            "Nhập định mức mới cho riêng khóa này (để trống = dùng lại định mức gốc):",
            _fmt_so(dm),
        )
        if not ok:
            return False
        ma_khoa, xe, gv, ca = course["ma_khoa"], g.get("xe", ""), g.get("giao_vien", ""), g.get("ca", "")
        if text == "":
            if not ov:
                return False
            self.model.clear_dinh_muc_override(ma_khoa, xe, gv, ca)
            self.model.clear_dinh_muc_override(ma_khoa, xe, gv, "")  # cả mục chung (không ghi ca)
            return True
        try:
            moi = float(text)
            if moi < 0:
                raise ValueError
        except ValueError:
            QMessageBox.warning(self, "Số không hợp lệ", f"'{text}' không phải số lít hợp lệ (vd 105 hoặc 106.5).")
            return False
        if goc is not None and abs(moi - goc) < 1e-9 and not (ov and ov.get("tong_lit") is not None):
            if not ov:
                return False
            self.model.clear_dinh_muc_override(ma_khoa, xe, gv, ca)  # trùng gốc = bỏ sửa tay
            self.model.clear_dinh_muc_override(ma_khoa, xe, gv, "")
        elif dm is not None and abs(moi - dm) < 1e-9 and not (ov and ov.get("tong_lit") is not None):
            return False
        else:
            self.model.set_dinh_muc_hv_override(ma_khoa, xe, gv, ca, moi)
        return True


def _ngay_sort_key(text):
    """Khóa sắp xếp cho ô ngày dd/MM/yyyy: "yyyymmdd" (so chuỗi = so ngày);
    ngày trống/sai định dạng = "" -> luôn xếp đầu khi tăng dần."""
    try:
        return datetime.strptime(text or "", "%d/%m/%Y").strftime("%Y%m%d")
    except ValueError:
        return ""
