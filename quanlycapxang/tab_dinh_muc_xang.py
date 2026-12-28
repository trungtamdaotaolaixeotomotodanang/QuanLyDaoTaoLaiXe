"""Tab ĐỊNH MỨC XĂNG: mặc định hiện TẤT CẢ giáo viên đang dạy, hoặc chọn/gõ
1 giáo viên để lọc riêng - hiện danh sách khóa ĐANG DẠY (ô "Khóa" đổi sang
"Đã đào tạo"/"Tất cả trạng thái" để quyết toán cả khóa đã kết thúc), định mức xăng
(lít/học viên) của xe từng khóa (định mức gốc theo xe + giáo viên ở
shared_data/dinh_muc_xang.json - xem fuel_norm.py), số học viên tính
xăng (KHÔNG tính học viên "Bảo lưu"), tổng số lít xăng của từng khóa, số lít
ĐÃ CẤP thực tế (cộng dồn các phiếu đã ghi ở tab CẤP XĂNG, khớp theo khóa+xe)
và CÒN LẠI = tổng định mức - đã cấp (tô đỏ nếu âm, tức đã cấp vượt định
mức) - đúng cột "CÒN LẠI" trước đây phải tự tính tay trên Excel, nay app tự
tính + luôn cập nhật theo phiếu mới nhất.

Khóa đã cấp VƯỢT định mức: tô cả dòng màu đỏ nhạt + dòng cảnh báo tổng hợp
phía trên bảng liệt kê số khóa vượt/tổng số lít vượt; tick "Chỉ hiện khóa
vượt định mức" để bảng chỉ còn các khóa đó (xử lý nhanh, không phải dò từng
dòng). Nút "Xuất Excel..." xuất đúng bảng đang hiện (sau lọc).

SỬA ĐỊNH MỨC: bấm đúp ô "Định mức/HV (lít)" để gõ số mới - CHỈ áp dụng cho
đúng giáo viên + xe + ca trong KHÓA đó (khóa khác, định mức gốc không đổi),
lưu vào dinh_muc_override.json và tự đẩy lên GitHub. Xóa trống ô = quay về
định mức gốc. Ô đã sửa tay tô chữ xanh đậm.

LỌC KIỂU EXCEL: nút ▼ trên từng tiêu đề cột (xem excel_filter.py).

Bấm vào 1 dòng trong bảng -> phía dưới hiện CĂN CỨ tính "Còn lại" (định mức/
HV lấy từ đâu x số học viên = tổng định mức) + liệt kê TỪNG LẦN cấp xăng
thực tế đã cộng vào "Đã cấp" (ngày/số lượng/mặt hàng - đúng các phiếu khớp
mã khóa+xe ở tab CẤP XĂNG) - để biết đã cấp gồm những lần nào và dựa vào đâu
mà nói là vượt."""
from datetime import datetime

from PySide6.QtCore import Qt, QTimer, Signal
from PySide6.QtGui import QColor, QFont
from PySide6.QtWidgets import (
    QAbstractItemView,
    QCheckBox,
    QComboBox,
    QCompleter,
    QDialog,
    QDialogButtonBox,
    QFrame,
    QGroupBox,
    QHBoxLayout,
    QHeaderView,
    QLabel,
    QMenu,
    QMessageBox,
    QPushButton,
    QScrollArea,
    QTableWidget,
    QVBoxLayout,
    QWidget,
)

from table_expand import add_expand_button
import attach_files
from cap_xang_model import contrib_sub_tong, dieu_chinh_text, tong_override
from excel_export import GHI_CHU_TO_DO, ReportWorkbook, ask_report_path, show_export_done
from excel_filter import SORT_ROLE, SortItem, TableFilter, date_sort_key, num_sort_key

RESULT_COLUMNS = [
    "Giáo viên", "Mã khóa", "Lớp", "Xe", "Thời gian học",
    "Số HV tính xăng", "Định mức/HV (lít)", "Tổng (lít)", "Đã cấp (lít)", "Còn lại (lít)",
]
EXPORT_COLUMNS = [
    "Giáo viên", "Mã khóa", "Lớp", "Xe", "Ca", "Từ ngày", "Đến ngày",
    "Số HV tính xăng", "Định mức/HV (lít)", "Tổng định mức (lít)", "Đã cấp (lít)",
    "Còn lại (lít)", "Vượt định mức",
]

_CHI_TIET_COLUMNS = ["Ngày cấp", "Biển số", "Số phiếu", "Nhiên liệu", "Số lượng (lít)", "Loại sổ", "Ghi chú"]

ALL_TEACHERS_LABEL = "-- Tất cả giáo viên --"
# Lọc theo trạng thái khóa - mặc định chỉ khóa đang dạy; "Đã đào tạo" để
# quyết toán xăng từng khóa đã kết thúc (trước đây không xem được ở đâu).
STATUS_OPTIONS = ["Đang đào tạo", "Đã đào tạo", "Chưa đào tạo", "Tất cả trạng thái"]
_MAU_DONG_VUOT = QColor("#fde7e7")  # nền cả dòng khi đã cấp vượt định mức
_MAU_CHU_VUOT = QColor("#b3261e")
_MAU_SUA_TAY = QColor("#1a56db")  # chữ ô Định mức/HV đã sửa tay cho khóa
_MAU_O_SUA = QColor("#fffbe6")    # nền ô Định mức/HV (ô sửa được)
_COL_DINH_MUC = 6
_COL_CON_LAI = 9


def is_vuot(r):
    return r["con_lai"] is not None and r["con_lai"] < 0


class _TeacherNameItem(SortItem):
    """Ô cột "Giáo viên" - bấm vào tiêu đề cột để sắp xếp theo TÊN (từ cuối
    cùng), không theo HỌ (mặc định QTableWidgetItem sắp theo nguyên chuỗi
    "Họ Tên", tức theo họ)."""

    def __lt__(self, other):
        return attach_files.given_name_sort_key(self.text()) < attach_files.given_name_sort_key(other.text())


def _fmt_so(value):
    """Hiện số không có số lẻ .0 thừa (vd 112.0 -> "112", 106.5 giữ nguyên)."""
    if value is None:
        return "—"
    return f"{value:g}"


class DinhMucXangTab(QWidget):
    # Vừa sửa định mức trên bảng -> main.py tự đẩy dinh_muc_override.json lên GitHub.
    du_lieu_da_doi = Signal()

    """Tab ĐỊNH MỨC XĂNG: lấy dữ liệu từ DataModel (data.json + dinh_muc_xang.json)."""

    def __init__(self, model, parent=None):
        super().__init__(parent)
        self.model = model
        self._build_ui()
        self._load_filters()
        self._search_by_teacher(ALL_TEACHERS_LABEL)

    def _build_ui(self):
        # Bọc trong QScrollArea - lưới an toàn cho màn hình nhỏ/cũ: tab này
        # xếp chồng khá nhiều khối (tra cứu, bảng kết quả,
        # khối chi tiết) phía trên/dưới bảng chính, dễ bị bóp chỉ còn 1-2
        # dòng nếu màn hình không đủ cao - còn đủ chỗ thì vẫn hiện như cũ
        # (table vẫn nhận stretch=1 như thiết kế gốc).
        content = QWidget()
        outer = QVBoxLayout(content)

        box = QGroupBox("Tra cứu định mức xăng theo giáo viên")
        form_layout = QHBoxLayout(box)
        form_layout.addWidget(QLabel("Tên giáo viên:"))
        self.cbo_teacher = QComboBox()
        self.cbo_teacher.setEditable(True)
        self.cbo_teacher.setInsertPolicy(QComboBox.NoInsert)
        self.cbo_teacher.lineEdit().setPlaceholderText("Nhập hoặc chọn tên giáo viên...")
        self.cbo_teacher.currentTextChanged.connect(self._search_by_teacher)
        form_layout.addWidget(self.cbo_teacher, 1)
        form_layout.addSpacing(12)
        form_layout.addWidget(QLabel("Khóa:"))
        self.cbo_status = QComboBox()
        self.cbo_status.addItems(STATUS_OPTIONS)
        self.cbo_status.setToolTip("Chọn \"Đã đào tạo\" để xem/quyết toán xăng các khóa đã kết thúc.")
        self.cbo_status.currentIndexChanged.connect(lambda _: self._search_by_teacher())
        form_layout.addWidget(self.cbo_status)
        form_layout.addSpacing(12)
        self.chk_vuot = QCheckBox("Chỉ hiện khóa vượt định mức")
        self.chk_vuot.toggled.connect(lambda _: self._search_by_teacher())
        form_layout.addWidget(self.chk_vuot)
        self.btn_bo_loc = QPushButton("Bỏ lọc cột")
        self.btn_bo_loc.setToolTip("Bỏ hết các lọc đang đặt ở nút ▼ trên tiêu đề cột.")
        self.btn_bo_loc.setEnabled(False)
        form_layout.addWidget(self.btn_bo_loc)
        # Nút cảnh báo thay cho 2 dòng chữ đỏ dài (vượt định mức / chưa có
        # định mức) - chỉ hiện khi có vấn đề, bấm mở danh sách + cách sửa.
        self.btn_canh_bao = QPushButton("⚠ Cảnh báo")
        self.btn_canh_bao.setStyleSheet(
            "QPushButton { color: #b3261e; font-weight: 700; background: #fde7e7; "
            "border: 1px solid #f3b7b7; border-radius: 6px; padding: 4px 12px; }"
            "QPushButton:hover { background: #fbd5d5; }"
        )
        self.btn_canh_bao.setToolTip("Có khóa vượt định mức hoặc chưa có định mức - bấm để xem và sửa.")
        self.btn_canh_bao.clicked.connect(self._on_canh_bao)
        self.btn_canh_bao.hide()
        form_layout.addWidget(self.btn_canh_bao)
        self._canh_bao_vuot, self._canh_bao_thieu = [], []
        self.btn_export = QPushButton("Xuất Excel...")
        self.btn_export.setToolTip("Xuất đúng bảng đang hiện (theo giáo viên/bộ lọc đang chọn) ra file Excel.")
        self.btn_export.clicked.connect(self._on_export)
        form_layout.addWidget(self.btn_export)
        outer.addWidget(box)

        self.lbl_summary = QLabel("")
        self.lbl_summary.setWordWrap(True)
        outer.addWidget(self.lbl_summary)

        self.lbl_vuot = QLabel("")
        self.lbl_vuot.setWordWrap(True)
        self.lbl_vuot.setStyleSheet(
            "color: #b3261e; font-weight: 700; background: #fde7e7; "
            "border: 1px solid #f3b7b7; border-radius: 4px; padding: 6px;"
        )
        self.lbl_vuot.hide()  # không còn hiện - thay bằng nút "⚠ Cảnh báo"

        self.lbl_huong_dan = QLabel(
            "Bấm đúp ô <b>Định mức/HV (lít)</b> để sửa - chỉ áp dụng cho đúng giáo viên + xe + ca "
            "của <b>khóa đó</b>, tự lưu và đẩy lên GitHub. Xóa trống ô = quay về định mức gốc. "
            "Chuột phải vào dòng để đặt làm <b>định mức gốc</b> (áp dụng mọi khóa). "
            "Nút <b>▼</b> trên tiêu đề cột để lọc như Excel."
        )
        self.lbl_huong_dan.setWordWrap(True)
        self.lbl_huong_dan.setStyleSheet("color: #5b6372;")
        outer.addWidget(self.lbl_huong_dan)

        self.table = QTableWidget()
        # Lọc kiểu Excel - phải gắn TRƯỚC khi chỉnh header (thay header mới).
        self.filter = TableFilter(self.table)
        self.filter.changed.connect(self._on_filter_changed)
        self.btn_bo_loc.clicked.connect(self.filter.clear_all)
        self.table.setColumnCount(len(RESULT_COLUMNS))
        self.table.setHorizontalHeaderLabels(RESULT_COLUMNS)
        self.table.setEditTriggers(
            QAbstractItemView.DoubleClicked | QAbstractItemView.EditKeyPressed | QAbstractItemView.AnyKeyPressed
        )
        self.table.setSelectionBehavior(QTableWidget.SelectRows)
        self.table.setAlternatingRowColors(True)
        self.table.horizontalHeader().setSectionResizeMode(QHeaderView.ResizeToContents)
        self.table.setSortingEnabled(True)
        self.table.itemSelectionChanged.connect(self._on_row_selected)
        self.table.itemChanged.connect(self._on_item_changed)
        self.table.setContextMenuPolicy(Qt.ContextMenuPolicy.CustomContextMenu)
        self.table.customContextMenuRequested.connect(self._on_context_menu)
        self._dang_do_du_lieu = False
        outer.addWidget(self.table, 1)
        add_expand_button(self.table, "Định mức xăng")


        self.lbl_missing = QLabel("")
        self.lbl_missing.setWordWrap(True)
        self.lbl_missing.setStyleSheet("color: #b3261e;")
        self.lbl_missing.hide()  # không còn hiện - thay bằng nút "⚠ Cảnh báo"

        detail_box = QGroupBox("Căn cứ \"Còn lại\" + chi tiết từng lần cấp (dòng đang chọn)")
        detail_layout = QVBoxLayout(detail_box)
        self.lbl_explain = QLabel("Chọn 1 dòng ở bảng trên để xem căn cứ tính \"Còn lại\" và chi tiết từng lần cấp.")
        self.lbl_explain.setWordWrap(True)
        self.lbl_explain.setTextFormat(Qt.TextFormat.RichText)
        detail_layout.addWidget(self.lbl_explain)
        self.tbl_chi_tiet = QTableWidget()
        self.chi_tiet_filter = TableFilter(self.tbl_chi_tiet)
        self.tbl_chi_tiet.setColumnCount(len(_CHI_TIET_COLUMNS))
        self.tbl_chi_tiet.setHorizontalHeaderLabels(_CHI_TIET_COLUMNS)
        self.tbl_chi_tiet.setEditTriggers(QTableWidget.NoEditTriggers)
        self.tbl_chi_tiet.setAlternatingRowColors(True)
        self.tbl_chi_tiet.horizontalHeader().setSectionResizeMode(QHeaderView.ResizeToContents)
        self.tbl_chi_tiet.setMaximumHeight(220)
        self.tbl_chi_tiet.setSortingEnabled(True)
        detail_layout.addWidget(self.tbl_chi_tiet)
        add_expand_button(self.tbl_chi_tiet, "Chi tiết từng lần cấp")
        outer.addWidget(detail_box)

        scroll = QScrollArea()
        scroll.setWidgetResizable(True)
        scroll.setFrameShape(QFrame.NoFrame)
        scroll.setWidget(content)
        root = QVBoxLayout(self)
        root.setContentsMargins(0, 0, 0, 0)
        root.addWidget(scroll)

    def _load_filters(self):
        teachers = self.model.all_teachers()
        self.cbo_teacher.blockSignals(True)
        self.cbo_teacher.clear()
        self.cbo_teacher.addItem(ALL_TEACHERS_LABEL)
        self.cbo_teacher.addItems(teachers)
        self.cbo_teacher.setCurrentIndex(0)
        self.cbo_teacher.blockSignals(False)

        completer = QCompleter(teachers, self)
        completer.setCaseSensitivity(Qt.CaseInsensitive)
        completer.setFilterMode(Qt.MatchContains)
        completer.setCompletionMode(QCompleter.PopupCompletion)
        self.cbo_teacher.setCompleter(completer)

    def refresh(self):
        """Nạp lại danh sách giáo viên + tra cứu lại lựa chọn đang chọn (nếu
        có) - main.py gọi sau mỗi lần tự đồng bộ từ GitHub."""
        teacher_text = self.cbo_teacher.currentText().strip()
        self._load_filters()
        if teacher_text and teacher_text != ALL_TEACHERS_LABEL:
            idx = self.cbo_teacher.findText(teacher_text)
            if idx >= 0:
                self.cbo_teacher.blockSignals(True)
                self.cbo_teacher.setCurrentIndex(idx)
                self.cbo_teacher.blockSignals(False)
        self._search_by_teacher(teacher_text or ALL_TEACHERS_LABEL)

    def _search_by_teacher(self, name=None, keep=None):
        if name is None:
            name = self.cbo_teacher.currentText()
        name = name.strip()
        status = self.cbo_status.currentText()
        statuses = None if status == STATUS_OPTIONS[-1] else (status,)
        # Không còn dòng tóm tắt "Tất cả giáo viên, khóa ...: N khóa" (người
        # dùng thấy thừa) - nhãn chỉ hiện khi có điều cần báo (bên dưới).
        if not name or name == ALL_TEACHERS_LABEL:
            rows = self.model.fuel_rows_for_teacher(None, statuses)
        else:
            rows = self.model.fuel_rows_for_teacher(name, statuses)
        notes = []

        if not rows and not self.model.all_teachers():
            notes.append(
                "Chưa có dữ liệu khóa/giáo viên nào, bấm \"🔄 Lấy dữ liệu "
                "mới nhất\" ở góc trên nếu chưa đồng bộ."
            )

        vuot = [r for r in rows if is_vuot(r)]
        # dedup riêng cho banner - 1 xe dùng chung nhiều ca sẽ có nhiều dòng
        # vuot cùng số liệu (xem fuel_rows_for_teacher), liệt kê thẳng sẽ
        # trùng cùng 1 xe 2 lần.
        self._update_vuot_banner(self.model.dedup_by_khoa_xe(vuot))
        if self.chk_vuot.isChecked():
            rows = vuot
            notes.append(f"Đang chỉ hiện {len(rows)} khóa vượt định mức.")
        self._show_rows(rows, " ".join(notes), keep=keep)

    def _update_vuot_banner(self, vuot):
        self._canh_bao_vuot = list(vuot)
        self._update_canh_bao_button()
        if not vuot:
            return
        tong_vuot = sum(-r["con_lai"] for r in vuot)
        ds = ", ".join(
            f"{', '.join(dict.fromkeys(c['giao_vien'] for c in r['contribs']))} - "
            f"{r['ma_khoa']} ({r['xe']}): vượt {_fmt_so(-r['con_lai'])} lít"
            for r in vuot
        )
        self.lbl_vuot.setText(
            f"⚠ {len(vuot)} khóa đã cấp VƯỢT định mức, tổng vượt {_fmt_so(tong_vuot)} lít: {ds}"
        )

    def _update_canh_bao_button(self):
        n = len(self._canh_bao_vuot) + len(self._canh_bao_thieu)
        parts = []
        if self._canh_bao_vuot:
            parts.append(f"{len(self._canh_bao_vuot)} vượt định mức")
        if self._canh_bao_thieu:
            parts.append(f"{len(self._canh_bao_thieu)} chưa có định mức")
        self.btn_canh_bao.setText(f"⚠ Cảnh báo ({n})")
        self.btn_canh_bao.setToolTip(", ".join(parts) + " - bấm để xem và sửa.")
        self.btn_canh_bao.setVisible(n > 0)

    def _on_canh_bao(self):
        items = []
        for r in self._canh_bao_vuot:
            items.append({
                "loai": "Vượt định mức", "r": r,
                "gv": ", ".join(dict.fromkeys(c["giao_vien"] for c in r.get("contribs", []))) or r["giao_vien"],
                "chi_tiet": f"Định mức {_fmt_so(r['tong'])} lít, đã cấp {_fmt_so(r['da_cap'])} lít "
                            f"→ vượt {_fmt_so(-r['con_lai'])} lít",
            })
        for r in self._canh_bao_thieu:
            items.append({
                "loai": "Chưa có định mức", "r": r, "gv": r["giao_vien"],
                "chi_tiet": f"Đã cấp {_fmt_so(r.get('da_cap'))} lít, chưa có số lít/học viên",
            })
        dlg = _CanhBaoDialog(items, self)
        if dlg.exec() == QDialog.DialogCode.Accepted and dlg.chon is not None:
            self._nhay_toi(dlg.chon["r"])

    def _nhay_toi(self, r):
        """Chọn + cuộn tới dòng của khóa/xe `r` trong bảng (bỏ lọc nếu đang ẩn)."""
        def tim():
            for i in range(self.table.rowCount()):
                it = self.table.item(i, 0)
                d = it.data(Qt.ItemDataRole.UserRole) if it else None
                if d and d["ma_khoa"] == r["ma_khoa"] and d["xe"] == r["xe"] and not self.table.isRowHidden(i):
                    return i
            return None
        row = tim()
        if row is None and self.filter.is_active():
            self.filter.clear_all()
            row = tim()
        if row is None:
            return
        self.table.selectRow(row)
        self.table.scrollToItem(self.table.item(row, _COL_DINH_MUC))
        self.table.setFocus()

    def _show_rows(self, rows, summary_text, keep=None):
        """Đổ `rows` vào bảng (giữ cách sắp xếp + lọc cột đang chọn). keep =
        (giao_vien, ma_khoa, xe, ca) của dòng cần chọn lại sau khi đổ (vd
        vừa sửa định mức dòng đó)."""
        self._current_rows = rows
        self._dang_do_du_lieu = True
        self.table.blockSignals(True)
        self.table.setSortingEnabled(False)
        self.table.clearSelection()
        self.table.setRowCount(len(rows))
        for row_idx, r in enumerate(rows):
            thoi_gian = f"{r['tu_ngay']} → {r['den_ngay']}"
            values = [
                (r["giao_vien"], None),
                (r["ma_khoa"], r["ma_khoa"].lower()),
                (r["lop"], (r["lop"] or "").lower()),
                (f"{r['xe']} ({r['ca']})" if r.get("ca") else r["xe"], None),
                (thoi_gian, _ngay_sort_key(r["tu_ngay"])),
                (str(r["so_hoc_vien"]), float(r["so_hoc_vien"] or 0)),
                (_fmt_so(r["dinh_muc"]), _so_sort_key(r["dinh_muc"])),
                (_fmt_so(r["tong"]), _so_sort_key(r["tong"])),
                (_fmt_so(r["da_cap"]), _so_sort_key(r["da_cap"])),
                (_fmt_so(r["con_lai"]), _so_sort_key(r["con_lai"])),
            ]
            vuot = is_vuot(r)
            for col, (val, sort_key) in enumerate(values):
                item = _TeacherNameItem(val) if col == 0 else SortItem(val)
                if sort_key is not None:
                    item.setData(SORT_ROLE, sort_key)
                if col == 0:
                    item.setData(Qt.ItemDataRole.UserRole, r)
                if col >= 5:
                    item.setTextAlignment(Qt.AlignCenter)
                if col == _COL_DINH_MUC:
                    self._style_dinh_muc_item(item, r)
                else:
                    item.setFlags(item.flags() & ~Qt.ItemIsEditable)
                if vuot:
                    item.setBackground(_MAU_DONG_VUOT)
                    if col == _COL_CON_LAI:
                        item.setForeground(_MAU_CHU_VUOT)
                self.table.setItem(row_idx, col, item)
        self.table.setSortingEnabled(True)  # Qt tự sắp lại theo cột/chiều đang chọn
        self.table.blockSignals(False)
        self._dang_do_du_lieu = False
        self.lbl_summary.setText(summary_text)
        self.lbl_summary.setVisible(bool(summary_text))
        self.filter.apply()  # -> _on_filter_changed: tính lại tổng các dòng đang hiện

        target = self._row_of(keep) if keep else None
        if target is None:
            visible = self.filter.visible_rows()
            target = visible[0] if visible else None
        if target is not None:
            self.table.selectRow(target)
            self.table.scrollToItem(self.table.item(target, 0))
        self._on_row_selected()

    def _style_dinh_muc_item(self, item, r):
        item.setFlags(item.flags() | Qt.ItemIsEditable)
        item.setBackground(_MAU_O_SUA)
        goc = _fmt_so(r.get("dinh_muc_goc"))
        if r.get("matched_by") == "sua_tay":
            font = QFont(item.font())
            font.setBold(True)
            item.setFont(font)
            item.setForeground(_MAU_SUA_TAY)
            item.setToolTip(
                f"Đã sửa tay cho riêng khóa {r['ma_khoa']} (gốc: {goc} lít/HV). "
                "Bấm đúp để sửa, xóa trống để quay về định mức gốc."
            )
        else:
            item.setToolTip("Bấm đúp để sửa định mức/HV cho riêng khóa này.")

    @staticmethod
    def _row_key(r):
        return (r["giao_vien"], r["ma_khoa"], r["xe"], r.get("ca", ""))

    def _row_of(self, key):
        for i in range(self.table.rowCount()):
            it = self.table.item(i, 0)
            r = it.data(Qt.ItemDataRole.UserRole) if it else None
            if r and self._row_key(r) == key and not self.table.isRowHidden(i):
                return i
        return None

    def _visible_row_data(self):
        """Dữ liệu các dòng ĐANG HIỆN (qua lọc cột), đúng thứ tự đang sắp."""
        out = []
        for i in self.filter.visible_rows():
            it = self.table.item(i, 0)
            if it is not None:
                out.append(it.data(Qt.ItemDataRole.UserRole))
        return out

    def _on_filter_changed(self):
        self.btn_bo_loc.setEnabled(self.filter.is_active())
        rows = self._visible_row_data()
        # dedup - 1 xe dùng chung nhiều ca có nhiều dòng (xem
        # fuel_rows_for_teacher), không liệt kê trùng chiếc xe đó.
        unique_rows = self.model.dedup_by_khoa_xe(rows)

        thieu = [r for r in unique_rows if r["tong"] is None]
        self._canh_bao_thieu = thieu
        self._update_canh_bao_button()
        if thieu:
            ds = ", ".join(f"{r['xe']} ({r['ma_khoa']})" for r in thieu)
            self.lbl_missing.setText(
                f"Chưa có định mức cho {len(thieu)} xe/khóa - bấm đúp ô \"Định mức/HV\" của "
                f"dòng đó để nhập: {ds}"
            )
        else:
            self.lbl_missing.setText("")

    # ---------------- sửa định mức trên bảng ----------------
    def _on_item_changed(self, item):
        if self._dang_do_du_lieu or item.column() != _COL_DINH_MUC:
            return
        head = self.table.item(item.row(), 0)
        r = head.data(Qt.ItemDataRole.UserRole) if head else None
        if r is None:
            return
        text = item.text().strip().replace(",", ".")
        ca = r.get("ca", "")
        keep = self._row_key(r)
        if text in ("", "—"):
            if r.get("matched_by") != "sua_tay":
                self._render_later(keep)  # ô gốc bị xóa trống - chỉ vẽ lại số cũ
                return
            self.model.clear_dinh_muc_override(r["ma_khoa"], r["xe"], r["giao_vien"], ca)
        else:
            try:
                moi = float(text)
                if moi < 0:
                    raise ValueError
            except ValueError:
                QMessageBox.warning(
                    self, "Số không hợp lệ",
                    f"'{item.text()}' không phải số lít hợp lệ (vd 105 hoặc 106.5).",
                )
                self._render_later(keep)
                return
            if r["dinh_muc"] is not None and abs(moi - r["dinh_muc"]) < 1e-9:
                self._render_later(keep)  # không đổi gì
                return
            goc = r.get("dinh_muc_goc")
            if goc is not None and abs(moi - goc) < 1e-9:
                # Gõ lại đúng số gốc = bỏ sửa tay (không lưu 1 bản trùng gốc).
                self.model.clear_dinh_muc_override(r["ma_khoa"], r["xe"], r["giao_vien"], ca)
            elif goc is None:
                # Cặp xe + giáo viên CHƯA có định mức gốc - thường là xe/giáo
                # viên mới: hỏi lưu làm gốc luôn (khỏi nhập lại cho mỗi khóa sau).
                chon = self._hoi_pham_vi_dinh_muc(r, moi)
                if chon is None:
                    self._render_later(keep)
                    return
                if chon == "goc":
                    self.model.set_dinh_muc_goc(r["xe"], r["giao_vien"], moi)
                    self.model.clear_dinh_muc_override(r["ma_khoa"], r["xe"], r["giao_vien"], ca)
                else:
                    self.model.set_dinh_muc_hv_override(r["ma_khoa"], r["xe"], r["giao_vien"], ca, moi)
            else:
                self.model.set_dinh_muc_hv_override(r["ma_khoa"], r["xe"], r["giao_vien"], ca, moi)
        self._render_later(keep)
        self.du_lieu_da_doi.emit()  # main.py tự đẩy lên GitHub

    def _hoi_pham_vi_dinh_muc(self, r, moi):
        """Trả về "goc" | "khoa" | None (hủy)."""
        box = QMessageBox(self)
        box.setIcon(QMessageBox.Icon.Question)
        box.setWindowTitle("Lưu định mức")
        box.setText(
            f"Xe {r['xe']} + giáo viên {r['giao_vien']} chưa có định mức gốc.\n\n"
            f"Lưu {_fmt_so(moi)} lít/HV làm ĐỊNH MỨC GỐC (áp dụng cho mọi khóa của "
            f"xe + giáo viên này), hay chỉ cho riêng khóa {r['ma_khoa']}?"
        )
        btn_goc = box.addButton("Làm định mức gốc", QMessageBox.ButtonRole.AcceptRole)
        btn_khoa = box.addButton("Chỉ khóa này", QMessageBox.ButtonRole.ActionRole)
        box.addButton("Hủy", QMessageBox.ButtonRole.RejectRole)
        box.setDefaultButton(btn_goc)
        box.exec()
        if box.clickedButton() is btn_goc:
            return "goc"
        if box.clickedButton() is btn_khoa:
            return "khoa"
        return None

    def _on_context_menu(self, pos):
        item = self.table.itemAt(pos)
        head = self.table.item(item.row(), 0) if item is not None else None
        r = head.data(Qt.ItemDataRole.UserRole) if head else None
        if r is None or r.get("dinh_muc") is None:
            return
        moi, goc = r["dinh_muc"], r.get("dinh_muc_goc")
        menu = QMenu(self)
        act = menu.addAction(
            f"Đặt {_fmt_so(moi)} lít/HV làm định mức gốc cho xe {r['xe']} + {r['giao_vien']} (mọi khóa)"
        )
        act.setEnabled(goc is None or abs(moi - goc) > 1e-9)
        if menu.exec(self.table.viewport().mapToGlobal(pos)) is not act:
            return
        hoi = QMessageBox.question(
            self, "Đặt định mức gốc",
            f"Định mức gốc của xe {r['xe']} + giáo viên {r['giao_vien']}: "
            f"{_fmt_so(goc) if goc is not None else 'chưa có'} → {_fmt_so(moi)} lít/HV.\n\n"
            "Áp dụng cho MỌI khóa của xe + giáo viên này (trừ khóa đã sửa tay riêng). Tiếp tục?",
        )
        if hoi != QMessageBox.StandardButton.Yes:
            return
        self.model.set_dinh_muc_goc(r["xe"], r["giao_vien"], moi)
        # Khóa đang chọn giờ bằng đúng gốc - bỏ bản sửa tay trùng.
        self.model.clear_dinh_muc_override(r["ma_khoa"], r["xe"], r["giao_vien"], r.get("ca", ""))
        self._render_later(self._row_key(r))
        self.du_lieu_da_doi.emit()

    def _render_later(self, keep):
        # Không đổ lại bảng NGAY trong lúc Qt đang xử lý ô vừa sửa (itemChanged)
        # - hoãn tới vòng lặp sự kiện kế tiếp cho an toàn.
        QTimer.singleShot(0, lambda: self._search_by_teacher(keep=keep))

    # ---------------- chi tiết dòng đang chọn ----------------
    def _on_row_selected(self):
        items = self.table.selectedItems()
        r = self.table.item(items[0].row(), 0).data(Qt.ItemDataRole.UserRole) if items else None
        if r is None:
            self.lbl_explain.setText(
                "Chọn 1 dòng ở bảng trên để xem căn cứ tính \"Còn lại\" và chi tiết từng lần cấp."
            )
            self._fill_chi_tiet([])
            return

        contribs = r.get("contribs") or [{
            "giao_vien": r["giao_vien"], "ca": r.get("ca", ""),
            "so_hoc_vien": r["so_hoc_vien"], "dinh_muc": r["dinh_muc"], "matched_by": r["matched_by"],
            "dinh_muc_goc": r.get("dinh_muc_goc"), "override": r.get("override"),
        }]

        def _dong_contrib(c):
            if tong_override(c) is not None:
                ov = c["override"]
                ghi_chu = f" - lý do: {ov['ghi_chu']}" if ov.get("ghi_chu") else ""
                return f"{c['giao_vien']} ({c.get('ca') or '?'}): <b>{_fmt_so(ov['tong_lit'])} lít (ĐÃ SỬA TAY{ghi_chu})</b>"
            if c["dinh_muc"] is None:
                return f"{c['giao_vien']} ({c.get('ca') or '?'}): chưa có định mức"
            sua = (
                f" <b>(sửa tay cho khóa này, gốc {_fmt_so(c.get('dinh_muc_goc'))})</b>"
                if c.get("matched_by") == "sua_tay" else ""
            )
            return (
                f"{c['giao_vien']} ({c.get('ca') or '?'}): {_fmt_so(c['dinh_muc'])} lít/HV{sua} × "
                f"{c['so_hoc_vien']} HV = {_fmt_so(contrib_sub_tong(c, dieu_chinh=False))} lít"
            )

        def _dong_dieu_chinh(c):
            return (f" <b>{dieu_chinh_text(c['dieu_chinh'], c.get('dieu_chinh_ghi_chu', ''))}</b>"
                    if c.get("dieu_chinh") else "")

        if r["tong"] is None:
            thieu_ai = ", ".join(c["giao_vien"] or "?" for c in contribs if contrib_sub_tong(c) is None)
            can_cu = (
                f"Chưa có định mức cho: <b>{thieu_ai}</b> (xe {r['xe']} chưa có định mức gốc, cũng "
                "chưa sửa tay) - bấm đúp ô \"Định mức/HV\" để nhập cho khóa này."
            )
        elif len(contribs) == 1:
            c = contribs[0]
            if tong_override(c) is not None:
                can_cu = f"{_dong_contrib(c)}{_dong_dieu_chinh(c)} cho khóa {r['ma_khoa']} - xe {r['xe']}."
            else:
                theo = {
                    "sua_tay": f"đã SỬA TAY cho riêng khóa này - gốc {_fmt_so(c.get('dinh_muc_goc'))} lít/HV",
                    "xe+gv": "định mức gốc theo xe này + đúng giáo viên này",
                }.get(c["matched_by"], "định mức gốc theo chỉ riêng xe này (chưa có định mức ghi riêng cho giáo viên này)")
                can_cu = (
                    f"Định mức <b>{_fmt_so(c['dinh_muc'])} lít/học viên</b> ({theo}) "
                    f"× <b>{c['so_hoc_vien']} học viên</b> tính xăng (không tính học viên \"Bảo lưu\") "
                    + (f"= {_fmt_so(contrib_sub_tong(c, dieu_chinh=False))} lít, điều chỉnh{_dong_dieu_chinh(c)} "
                       if c.get("dieu_chinh") else "")
                    + f"= tổng định mức <b>{_fmt_so(r['tong'])} lít</b> cho khóa {r['ma_khoa']} - xe {r['xe']}."
                )
        else:
            dong = "".join(f"<li>{_dong_contrib(c)}{_dong_dieu_chinh(c)}</li>" for c in contribs)
            can_cu = (
                f"Xe {r['xe']} của khóa {r['ma_khoa']} dùng chung bởi <b>{len(contribs)} ca</b> "
                f"(đã cấp tính chung cho cả xe nên định mức cũng phải cộng dồn đủ các ca, không chỉ "
                f"tính riêng ca đang chọn - mỗi giáo viên có thể SỬA TAY riêng phần của "
                f"mình):<ul>{dong}</ul>Cộng lại = tổng định mức <b>{_fmt_so(r['tong'])} lít</b>."
            )
        can_cu += (
            f"<br>Đã cấp thực tế = cộng TẤT CẢ phiếu cấp xăng của khóa <b>{r['ma_khoa']}</b> cho xe "
            f"<b>{r['xe']}</b>, kể cả phiếu giáo viên dùng xe thay thế khi xe này hư "
            f"(liệt kê bên dưới) = <b>{_fmt_so(r['da_cap'])} lít</b>."
        )
        if r["con_lai"] is not None:
            if is_vuot(r):
                can_cu += (
                    f"<br>Còn lại = {_fmt_so(r['tong'])} − {_fmt_so(r['da_cap'])} = "
                    f"<b style=\"color:#b3261e\">{_fmt_so(r['con_lai'])} lít "
                    f"(ĐÃ CẤP VƯỢT {_fmt_so(-r['con_lai'])} lít so với định mức)</b>."
                )
            else:
                can_cu += f"<br>Còn lại = {_fmt_so(r['tong'])} − {_fmt_so(r['da_cap'])} = <b>{_fmt_so(r['con_lai'])} lít</b> (chưa vượt)."
        self.lbl_explain.setText(can_cu)

        phieu = self.model.phieu_for_khoa_xe(r["ma_khoa"], r["xe"])
        self._fill_chi_tiet(phieu)
        if not phieu:
            self.lbl_explain.setText(
                self.lbl_explain.text() + "<br><i>Chưa có phiếu cấp xăng nào cho khóa + xe này.</i>"
            )

    def _fill_chi_tiet(self, phieu):
        self.tbl_chi_tiet.setSortingEnabled(False)
        self.tbl_chi_tiet.setRowCount(len(phieu))
        for row_idx, p in enumerate(phieu):
            so_luong_display = p.get("so_luong_text") or _fmt_so(p.get("so_luong"))
            values = [
                (p.get("ngay_cap", ""), date_sort_key(p.get("ngay_cap", ""))),
                (p.get("xe", ""), None),
                (p.get("so_phieu", ""), None), (p.get("mat_hang", ""), None),
                (so_luong_display, num_sort_key(p.get("so_luong"))),
                (p.get("phan_loai_so", ""), None), (p.get("ghi_chu", ""), None),
            ]
            for col, (val, key) in enumerate(values):
                item = SortItem(val)
                if key is not None:
                    item.setData(SORT_ROLE, key)
                self.tbl_chi_tiet.setItem(row_idx, col, item)
        self.tbl_chi_tiet.setSortingEnabled(True)
        self.chi_tiet_filter.apply()

    # ---------------- xuất Excel ----------------
    def _on_export(self):
        rows = self._visible_row_data()
        if not rows:
            QMessageBox.information(self, "Không có dữ liệu", "Bảng đang trống, không có gì để xuất.")
            return
        default_name = f"DinhMucXang_{datetime.now().strftime('%Y%m%d_%H%M')}.xlsx"
        path = ask_report_path(self, "Xuất Excel", default_name)
        if not path:
            return
        try:
            report = ReportWorkbook()
            report.add_sheet(
                "Dinh muc xang", EXPORT_COLUMNS,
                [dinh_muc_export_row(r) for r in rows], highlight=[is_vuot(r) for r in rows],
            )
            report.save(path)
        except Exception as exc:
            QMessageBox.warning(self, "Không xuất được", str(exc))
            return
        show_export_done(self, f"Đã xuất {len(rows)} khóa ra:\n{path}\n\n{GHI_CHU_TO_DO}", path)


class _CanhBaoDialog(QDialog):
    """Danh sách cảnh báo (vượt / chưa có định mức) + hướng dẫn sửa từng loại.
    Bấm đúp 1 dòng (hoặc "Đi tới dòng này") -> đóng, nhảy tới dòng đó ở bảng."""

    _HUONG_DAN = (
        "<b>Cách sửa:</b>"
        "<ul style='margin-top:2px'>"
        "<li><b>Chưa có định mức</b>: bấm đúp ô <b>Định mức/HV (lít)</b> của dòng đó trên bảng, "
        "gõ số lít cho 1 học viên rồi Enter (chỉ áp dụng cho khóa đó). Muốn dùng cho mọi khóa của "
        "xe + giáo viên này: sau khi nhập, chuột phải vào dòng → <i>Đặt làm định mức gốc</i>.</li>"
        "<li><b>Vượt định mức</b>: chọn dòng, xem bảng <i>chi tiết từng lần cấp</i> bên dưới:"
        "<br>&nbsp;• Phiếu nhập sai/nhập trùng → sửa hoặc xóa ở tab <b>CẤP XĂNG</b> "
        "(chọn GV/khóa, bấm vào dòng trong lịch sử).<br>&nbsp;• Số học viên sai → sửa ở tab "
        "<b>KHÓA HỌC</b> (bấm đúp ô Số HV).<br>&nbsp;• Định mức/HV sai → bấm đúp ô "
        "<b>Định mức/HV</b> trên bảng để sửa.<br>&nbsp;• Đúng là cấp thêm → không cần sửa, "
        "cảnh báo chỉ để theo dõi.</li></ul>"
        "Bấm đúp 1 dòng dưới đây để nhảy tới dòng đó trên bảng."
    )

    def __init__(self, items, parent=None):
        super().__init__(parent)
        self.setWindowTitle(f"Cảnh báo định mức xăng ({len(items)})")
        self.resize(1000, 520)
        self.items, self.chon = items, None
        v = QVBoxLayout(self)
        lbl = QLabel(self._HUONG_DAN)
        lbl.setWordWrap(True)
        lbl.setTextFormat(Qt.TextFormat.RichText)
        v.addWidget(lbl)
        cols = ["Loại", "Giáo viên", "Khóa", "Xe", "Chi tiết"]
        self.tbl = QTableWidget(len(items), len(cols))
        self.tbl.setHorizontalHeaderLabels(cols)
        self.tbl.setEditTriggers(QTableWidget.NoEditTriggers)
        self.tbl.setSelectionBehavior(QTableWidget.SelectRows)
        self.tbl.setSelectionMode(QTableWidget.SingleSelection)
        self.tbl.verticalHeader().setVisible(False)
        for i, it in enumerate(items):
            r = it["r"]
            vals = [it["loai"], it["gv"], f"{r['ma_khoa']} ({r.get('lop', '')})", r["xe"], it["chi_tiet"]]
            for c, val in enumerate(vals):
                cell = SortItem(str(val))
                if c == 0:
                    cell.setForeground(QColor("#b3261e") if it["loai"] == "Vượt định mức" else QColor("#b26a00"))
                self.tbl.setItem(i, c, cell)
        self.tbl.resizeColumnsToContents()
        self.tbl.horizontalHeader().setStretchLastSection(True)
        self.tbl.cellDoubleClicked.connect(lambda row, _c: self._chon(row))
        if items:
            self.tbl.selectRow(0)
        v.addWidget(self.tbl, 1)
        buttons = QDialogButtonBox()
        btn_di = buttons.addButton("Đi tới dòng này", QDialogButtonBox.ButtonRole.AcceptRole)
        btn_di.clicked.connect(lambda: self._chon(self.tbl.currentRow()))
        buttons.addButton("Đóng", QDialogButtonBox.ButtonRole.RejectRole).clicked.connect(self.reject)
        v.addWidget(buttons)

    def _chon(self, row):
        if 0 <= row < len(self.items):
            self.chon = self.items[row]
            self.accept()


def _so_sort_key(v):
    # "—" (chưa có số) xếp đầu khi tăng dần.
    return float(v) if v is not None else float("-inf")


def _ngay_sort_key(text):
    try:
        return datetime.strptime(text or "", "%d/%m/%Y").strftime("%Y%m%d")
    except ValueError:
        return ""


def dinh_muc_export_row(r):
    """1 dòng Excel cho 1 khóa/xe (xem CapXangModel.fuel_rows_for_teacher) -
    dùng chung với sheet "Định mức" trong báo cáo ở tab TỔNG HỢP CẤP XĂNG."""
    return [
        r["giao_vien"], r["ma_khoa"], r["lop"], r["xe"], r.get("ca", ""),
        r["tu_ngay"], r["den_ngay"], r["so_hoc_vien"], r["dinh_muc"], r["tong"],
        r["da_cap"], r["con_lai"], "Có" if is_vuot(r) else "",
    ]
