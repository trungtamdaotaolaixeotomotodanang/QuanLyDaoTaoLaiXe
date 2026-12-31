"""Tab CẤP XĂNG: chọn ĐÚNG 1 bộ (giáo viên, khóa học, biển số xe) qua 3
combobox LIÊN KẾT nhau - chọn 1 cái thì 2 cái còn lại (nếu đang để trống) tự
lọc theo lựa chọn đó (xem _on_selector_changed) - rồi nhập số lít cấp. 1 ngày
có thể cấp nhiều lần: bấm "Cấp xăng" nhiều lần trong ngày, hoặc gõ cú pháp
gộp "SỐ PHIẾUxSỐ LÍT, ..." trong 1 lần (xem parse_so_luong/_GHI_CHU_SO_LUONG
- cú pháp này còn dùng lại ở tab TỔNG HỢP CẤP XĂNG, không được đổi chữ ký).

Hiện "Định mức / Đã cấp / Còn lại" của giáo viên trong khóa đang chọn (theo
xe phân công - cấp cho XE THAY THẾ khi xe phân công hư vẫn trừ vào định mức
đó, xem CapXangModel.wallet_key_of), cho SỬA TAY
"Tổng định mức" nếu số tính từ định mức gốc (dinh_muc_xang.json) không đúng
thực tế (xem CapXangModel.set_dinh_muc_override/clear_dinh_muc_override).

"Lịch sử các lần cấp trước" hiện mọi phiếu của (giáo viên, khóa) đang chọn,
mọi xe (cột Biển số cho biết xe nào) - bấm 1 dòng để nạp lại
vào khối nhập phía trên mà sửa/xóa.

Thay thế bản cũ (4 chế độ xem: Chi tiết + Tổng theo khóa/tuần/tháng dạng ma
trận ngày) - gộp lại còn đúng 1 luồng nhập duy nhất cho đơn giản."""
import re
from datetime import date, datetime

from PySide6.QtCore import QDate, QRegularExpression, Qt, QTimer, Signal
from PySide6.QtGui import QColor, QRegularExpressionValidator
from PySide6.QtWidgets import (
    QApplication,
    QButtonGroup,
    QComboBox,
    QCompleter,
    QDateEdit,
    QDialog,
    QDialogButtonBox,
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
    QStackedWidget,
    QStyle,
    QTableWidget,
    QTableWidgetItem,
    QVBoxLayout,
    QWidget,
)

import attach_files
import cap_xang_store
import khoa_tay
from cap_xang_model import contrib_sub_tong, dieu_chinh_text, format_allowance_tooltip, tong_override
from excel_filter import SORT_ROLE, SortItem, TableFilter, date_sort_key, num_sort_key
from excel_export import GHI_CHU_TO_DO, ReportWorkbook, ask_report_path, show_export_done
from table_expand import add_expand_button
from style import icon as _icon

HISTORY_COLUMNS = ["Ngày cấp", "Biển số", "Số phiếu", "Nhiên liệu", "Số lượng", "Loại sổ", "Ghi chú"]

_SO_LUONG_KY_TU_RE = QRegularExpression(r"^[0-9xX, ]*$")
_SO_LUONG_PHAN_RE = re.compile(r"^(\d+)(?:\s*[xX]\s*(\d+))?$")
_SO_LUONG_MOI_RE = QRegularExpression(r"^\d*[.,]?\d*$")
# Số phiếu: cho nhập NHIỀU số (khi Số lượng có nhiều phiếu, vd "3x20") - liệt
# kê bằng dấu phẩy ("2,3,4") hoặc khoảng ("2-4"), mỗi số 1-300 - chỉ chặn ký
# tự không hợp lệ lúc gõ, còn ĐỦ SỐ LƯỢNG khớp với Số lượng thì kiểm tra lúc
# bấm "Cấp xăng" (xem parse_so_phieu/_on_submit - báo warning nếu sai).
_SO_PHIEU_TOI_DA = 300
_SO_PHIEU_KY_TU_RE = QRegularExpression(r"^[0-9, \-]*$")
_SO_PHIEU_PHAN_RE = re.compile(r"^(\d+)\s*-\s*(\d+)$")

# Nhiên liệu (lưu vào trường "mat_hang" của phiếu) -> các LOẠI SỔ của nhiên
# liệu đó (lưu vào "phan_loai_so"), mỗi mệnh giá là 1 loại sổ riêng. Cả 2 hiện
# thành NÚT BẤM (bấm 1 cái là chọn xong, không phải mở combobox) - chọn
# Nhiên liệu thì hàng nút Loại sổ tự đổi theo (xem _on_nhien_lieu_changed).
# Không ràng buộc gì lên Số lượng (nhập tự do).
LOAI_SO_THEO_NHIEN_LIEU = {
    "Xăng": ["20 lít", "25 lít", "30 lít"],
    "Dầu 0.05S": ["30 lít", "35 lít", "50 lít", "100 lít"],
    "Dầu 0.01S": ["50 lít"],
}
NHIEN_LIEU_OPTIONS = list(LOAI_SO_THEO_NHIEN_LIEU)
_SO_LIT_RE = re.compile(r"(\d+)\s*l[íi]t", re.IGNORECASE)

# Nút chọn nhanh (Nhiên liệu/Loại sổ): bấm vào thì tô màu chính của app.
_NUT_CHON_QSS = """
QPushButton#nutChon {
    padding: 6px 18px; min-width: 64px;
    background: #ffffff; color: #1f2328;
    border: 1px solid #c9ced6; border-radius: 6px;
}
QPushButton#nutChon:hover { border-color: #3457d5; }
QPushButton#nutChon:checked {
    background: #3457d5; color: #ffffff; border-color: #3457d5; font-weight: 600;
}
"""


def _nhien_lieu_tu_phieu(mat_hang, phan_loai_so):
    """Quy mat_hang/phan_loai_so của phiếu (kể cả phiếu cũ: "Dầu", "Dầu 0.5S",
    "Xăng 30 lít", "0.01S - 50 lít"...) về đúng 1 trong NHIEN_LIEU_OPTIONS,
    để bấm sẵn đúng nút khi nạp phiếu lên sửa."""
    mh = (mat_hang or "").lower()
    if "xăng" in mh:
        return "Xăng"
    text = f"{mh} {(phan_loai_so or '').lower()}"
    if "0.01" in text:
        return "Dầu 0.01S"
    if "dầu" in text or "0.05" in text or "0.5" in text:
        return "Dầu 0.05S"
    return NHIEN_LIEU_OPTIONS[0]

_GHI_CHU_SO_LUONG = (
    "Nhập 1 số (vd 50) hoặc SỐ PHIẾUxSỐ LÍT (vd 2x30 = 2 phiếu, mỗi phiếu 30 "
    "lít). Nhiều phiếu cùng ngày cách nhau bằng dấu phẩy.\n"
    "Vd: 2x30, 4x20, 20, 50  =  2 phiếu 30 lít + 4 phiếu 20 lít + 1 phiếu 20 "
    "lít + 1 phiếu 50 lít (8 phiếu, tổng 210 lít)."
)
_GHI_CHU_SO_PHIEU = (
    "Số phiếu tương ứng với Số lượng - nếu Số lượng có nhiều phiếu (vd \"3x20\" "
    "= 3 phiếu), nhập đủ 3 số phiếu: liệt kê bằng dấu phẩy (vd \"2,3,4\") hoặc "
    f"khoảng (vd \"2-4\"), mỗi số từ 1 đến {_SO_PHIEU_TOI_DA}. Để trống nếu không cần ghi số phiếu."
)

_MAU_CHU_VUOT = "#b3261e"  # "Còn lại" âm - đã cấp vượt định mức
_MAU_CHU_SAP_HET = "#b26a00"  # "Còn lại" còn dưới 10% định mức
_MAU_KHOA_HET_HAN = QColor("#b3261e")  # chữ đỏ: khóa "Đã đào tạo" (combobox Khóa học) / xe không chính thức phân công (combobox Biển số xe)

# Chiều rộng cố định cho MỌI nhãn (label) trong box "Chọn giáo viên/khóa học"
# + "Cấp xăng" - để nhãn/ô nhập thẳng hàng theo lưới (QGridLayout), thay vì
# mỗi hàng 1 chiều rộng khác nhau như trước (xem _nhan_form).
_NHAN_RONG = 96


def _nhan_form(text):
    """1 QLabel đã canh phải + rộng cố định (_NHAN_RONG) - dùng trong
    QGridLayout dạng form (nhãn cột 0/2, ô nhập cột 1/3) để mọi hàng thẳng
    cột, dễ nhìn hơn nhiều so với nối chuỗi QHBoxLayout (mỗi hàng rộng khác
    nhau tùy độ dài chữ nhãn)."""
    lbl = QLabel(text)
    lbl.setMinimumWidth(_NHAN_RONG)
    lbl.setAlignment(Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignVCenter)
    return lbl


def _fmt_so(value):
    if value is None:
        return "—"
    return f"{value:g}"


def _parse_ngay(text):
    try:
        return datetime.strptime((text or "").strip(), "%d/%m/%Y").date()
    except ValueError:
        return None


def _xe_dinh_muc(assignment):
    """Xe PHÂN CÔNG dùng để tra định mức - khác assignment["xe"] (xe đang
    cấp) khi đang cấp cho xe thay thế (xem _resolve_and_reload_detail)."""
    return assignment.get("xe_dinh_muc") or assignment["xe"]


def _vuot(allowance):
    """Khóa/xe đã cấp vượt định mức (Còn lại âm)? False nếu chưa có định mức."""
    return bool(allowance) and allowance["con_lai"] is not None and allowance["con_lai"] < 0


def parse_so_luong(text):
    """Phân tích chuỗi số lượng kiểu "2x30, 4x20, 20, 50" (xem _GHI_CHU_SO_LUONG
    cho cú pháp) -> trả về (tổng_số_lít, tổng_số_phiếu). Chuỗi rỗng -> (0, 0).
    Có phần sai định dạng -> (None, None). ĐƯỢC tab_tong_hop_cap_xang.py
    import lại - giữ nguyên chữ ký nếu sửa gì ở đây."""
    text = (text or "").strip()
    if not text:
        return 0.0, 0
    tong_lit = 0.0
    tong_phieu = 0
    for phan in text.split(","):
        phan = phan.strip()
        if not phan:
            continue
        m = _SO_LUONG_PHAN_RE.match(phan)
        if not m:
            return None, None
        if m.group(2) is not None:
            so_phieu, lit = int(m.group(1)), int(m.group(2))
        else:
            so_phieu, lit = 1, int(m.group(1))
        tong_lit += so_phieu * lit
        tong_phieu += so_phieu
    return tong_lit, tong_phieu


def parse_so_phieu(text):
    """Phân tích chuỗi Số phiếu kiểu "2,3,4" hoặc khoảng "2-4" (trộn được, vd
    "2-4,7") -> trả về list số phiếu (int, giữ đúng thứ tự nhập, có thể trùng
    nếu người dùng gõ trùng - không tự loại bỏ). Chuỗi rỗng -> []. Sai định
    dạng, khoảng lùi (vd "5-3"), hoặc có số ngoài 1-300 -> None (xem
    _GHI_CHU_SO_PHIEU, _on_submit kiểm tra khớp số lượng phiếu)."""
    text = (text or "").strip()
    if not text:
        return []
    result = []
    for phan in text.split(","):
        phan = phan.strip()
        if not phan:
            continue
        m = _SO_PHIEU_PHAN_RE.match(phan)
        if m:
            start, end = int(m.group(1)), int(m.group(2))
            if start > end:
                return None
            result.extend(range(start, end + 1))
        elif phan.isdigit():
            result.append(int(phan))
        else:
            return None
    if any(n < 1 or n > _SO_PHIEU_TOI_DA for n in result):
        return None
    return result


class _StatChip(QWidget):
    """1 số liệu định mức dạng 1 dòng "Nhãn: 426 lít" (gọn chiều cao - màn
    hình khách nhỏ, xem _build_ui)."""

    def __init__(self, caption, parent=None):
        super().__init__(parent)
        h = QHBoxLayout(self)
        h.setContentsMargins(0, 0, 18, 0)
        h.setSpacing(6)
        self.lbl_caption = QLabel(caption + ":")
        self.lbl_caption.setStyleSheet("color: #6c757d; font-weight: 600; background: transparent;")
        self.lbl_value = QLabel("—")
        h.addWidget(self.lbl_caption)
        h.addWidget(self.lbl_value)
        self.set_value("—")

    def set_value(self, text, color="#1f2328"):
        self.lbl_value.setText(text)
        self.lbl_value.setStyleSheet(
            f"font-size: 12pt; font-weight: 700; color: {color}; background: transparent;"
        )


class _NoteLabel(QLabel):
    """QLabel tự ẩn khi không có chữ (dòng ghi chú định mức thường rỗng -
    để hiện thì phí 1 dòng trống trên màn hình nhỏ)."""

    def setText(self, text):
        super().setText(text)
        self.setVisible(bool(text))


class CapXangTab(QWidget):
    # Phát ra sau khi THÊM/SỬA/XÓA phiếu HOẶC sửa định mức (lưu vào
    # shared_data cục bộ) - main.py nghe tín hiệu này để TỰ đẩy lên GitHub
    # ngay, không còn nút "⬆ Đẩy..." để bấm tay (xem _on_submit/_on_delete_
    # current/_on_sua_dinh_muc/_on_dung_dinh_muc_goc).
    du_lieu_da_doi = Signal()

    def __init__(self, model, parent=None):
        super().__init__(parent)
        self.model = model
        self._all_assignments = []
        self._current_assignment = None  # dict giao_vien/ma_khoa/lop/xe/tu_ngay/den_ngay/status
        self._xe_override = False  # True nếu xe đang chọn KHÁC xe chính thức phân công (xem _resolve_and_reload_detail)
        self._current_allowance = None
        self._history_records = []
        self._editing_record_id = None
        self._updating_selectors = False
        self._last_teacher_text = ""
        self._last_xe_text = ""
        self._build_ui()
        self._load_all_assignments()
        self._on_selector_changed()

    def showEvent(self, event):
        super().showEvent(event)
        if not self.cbo_teacher.currentText().strip():  # mở tab ra là gõ được ngay
            QTimer.singleShot(0, self.cbo_teacher.setFocus)

    def refresh(self):
        """Nạp lại danh sách khóa/giáo viên/xe khi tự đồng bộ có dữ liệu mới
        (xem main.py _on_git_done) - GIỮ NGUYÊN những gì người dùng đang nhập
        dở (số lượng, ghi chú..., kể cả đang sửa 1 phiếu) nếu vẫn đúng bộ
        giáo viên/khóa/xe đó - trước đây mỗi lần đồng bộ là form bị xóa trắng."""
        state = self._form_state()
        ma, xe = self.cbo_khoa.currentData(), self.cbo_xe.currentText().strip()
        self._load_all_assignments()
        ma_dang_co = {a["ma_khoa"] for a in self._all_assignments}
        if ma and ma not in ma_dang_co:  # khóa thêm tay vừa được khóa chính thức thay
            ma = khoa_tay.ma_moi_cua(ma)
            if state:
                gv, _ma, xe_cu = state["key"]
                state["key"] = (gv, ma, xe_cu)
        self._nap_lai_giao_vien()
        # Nạp lại danh sách khóa (có thể vừa thêm khóa) rồi chọn lại như cũ.
        self._set_combo_blank(self.cbo_khoa)
        self._set_combo_blank(self.cbo_xe)
        self._on_selector_changed()
        i = self.cbo_khoa.findData(ma) if ma else -1
        if i >= 0 and i != self.cbo_khoa.currentIndex():
            self._set_combo_blank(self.cbo_xe)
            self.cbo_khoa.setCurrentIndex(i)
        if i >= 0 and xe and xe != self.cbo_xe.currentText().strip() and self._la_bien_so_hop_le(xe):
            self.cbo_xe.setCurrentText(xe)
            self._on_selector_changed("xe")
        self._restore_form_state(state)

    def _nap_lai_giao_vien(self):
        """Đang chọn 1 giáo viên: thêm giáo viên mới vào danh sách, giữ tên đang chọn."""
        ten = self.cbo_teacher.currentText().strip()
        cu = {self.cbo_teacher.itemText(i) for i in range(self.cbo_teacher.count())}
        if ten and cu != {a["giao_vien"] for a in self._all_assignments if a["giao_vien"]}:
            self._repopulate_teacher_combo(self._all_assignments)
            self.cbo_teacher.blockSignals(True)
            self.cbo_teacher.setCurrentIndex(self.cbo_teacher.findText(ten))
            self.cbo_teacher.setEditText(ten)
            self.cbo_teacher.blockSignals(False)

    def _assignment_key(self):
        a = self._current_assignment
        if not a or self.stack.currentIndex() != 1:
            return None
        return (a["giao_vien"], a["ma_khoa"], attach_files.normalize_plate(a["xe"]))

    def _form_state(self):
        key = self._assignment_key()
        if key is None:
            return None
        return {
            "key": key,
            "editing": self._editing_record_id,
            "date": self.date_edit.date(),
            "so_luong": self.txt_so_luong.text(),
            "so_phieu": self.txt_so_phieu.text(),
            "ghi_chu": self.txt_ghi_chu.text(),
            "nhien_lieu": self._nhien_lieu_dang_chon(),
            "loai_so": self._loai_so_dang_chon(),
            "focus": QApplication.focusWidget(),
        }

    def _restore_form_state(self, state):
        if not state or self._assignment_key() != state["key"]:
            return
        editing = state["editing"]
        if editing and not any(r.get("id") == editing for r in self._history_records):
            return  # phiếu đang sửa đã bị xóa (ở máy khác) - để form trống như cũ
        self._editing_record_id = editing
        self.date_edit.setDate(state["date"])
        self.txt_so_luong.setText(state["so_luong"])
        self.txt_so_phieu.setText(state["so_phieu"])
        self.txt_ghi_chu.setText(state["ghi_chu"])
        if state["nhien_lieu"]:
            self._chon_nhien_lieu(state["nhien_lieu"], state["loai_so"] or None)
        if editing:
            self.btn_submit.setText("Lưu thay đổi")
            self.btn_cancel_edit.setVisible(True)
            self.btn_delete_record.setVisible(True)
        fw = state["focus"]
        if fw is not None and self.isAncestorOf(fw):
            # Sau lệnh focus ô Số lượng mà _cancel_edit đã hẹn (singleShot 0).
            QTimer.singleShot(0, fw.setFocus)

    def _load_all_assignments(self):
        self._all_assignments = self.model.all_assignments()

    # ---------------- UI ----------------
    def _build_ui(self):
        # MỘT khung duy nhất (không chia 3 hộp Chọn GV/Định mức/Cấp xăng như
        # trước) - màn hình khách nhỏ, thao tác chủ yếu ở phần cấp xăng. Mọi
        # hàng dùng chung 1 kiểu lưới 4 cột (nhãn | ô | nhãn | ô, cùng độ
        # rộng nhãn _NHAN_RONG + cùng stretch) nên phần chọn GV/khóa ở trên
        # và phần nhập ở trong stack thẳng cột với nhau.
        # Bọc ngoài bằng QScrollArea - màn hình nhỏ hơn nữa thì cuộn được.
        content = QWidget()
        outer = QVBoxLayout(content)
        outer.setContentsMargins(6, 4, 6, 4)
        outer.setSpacing(4)

        self.card = QFrame()
        self.card.setObjectName("capXangCard")
        self.card.setStyleSheet(
            "#capXangCard { background: #ffffff; border: 1px solid #dde1e8; border-radius: 8px; }"
            "#capXangCard QStackedWidget, #cxPage { background: #ffffff; }"
            + _NUT_CHON_QSS
        )
        card_v = QVBoxLayout(self.card)
        card_v.setContentsMargins(10, 8, 10, 8)
        card_v.setSpacing(6)
        card_v.addLayout(self._build_selector_grid())

        # QStackedWidget: trang 0 = chưa chọn đủ GV/khóa (lời nhắc), trang 1 =
        # đủ (định mức + form cấp + lịch sử) - trang nào cũng nhận stretch=1.
        self.stack = QStackedWidget()
        self.stack.addWidget(self._build_placeholder_page())
        self.stack.addWidget(self._build_detail_page())
        card_v.addWidget(self.stack, 1)
        outer.addWidget(self.card, 1)

        scroll = QScrollArea()
        scroll.setWidgetResizable(True)
        scroll.setFrameShape(QFrame.NoFrame)
        scroll.setWidget(content)
        root = QVBoxLayout(self)
        root.setContentsMargins(0, 0, 0, 0)
        root.addWidget(scroll)

    def _build_placeholder_page(self):
        page = QWidget()
        page.setObjectName("cxPage")
        v = QVBoxLayout(page)
        v.addStretch(1)
        icon_lbl = QLabel("⛽")
        icon_lbl.setAlignment(Qt.AlignmentFlag.AlignCenter)
        icon_lbl.setStyleSheet("font-size: 32pt; background: transparent;")
        v.addWidget(icon_lbl)
        self.lbl_placeholder = QLabel("")
        self.lbl_placeholder.setWordWrap(True)
        self.lbl_placeholder.setAlignment(Qt.AlignmentFlag.AlignCenter)
        self.lbl_placeholder.setStyleSheet("font-size: 12pt; color: #5b6372; font-weight: 600; background: transparent;")
        v.addWidget(self.lbl_placeholder)
        v.addStretch(1)
        return page

    @staticmethod
    def _form_grid():
        grid = QGridLayout()
        grid.setContentsMargins(0, 0, 0, 0)
        grid.setHorizontalSpacing(10)
        grid.setVerticalSpacing(6)
        grid.setColumnStretch(1, 1)
        grid.setColumnStretch(3, 1)
        return grid

    def _build_detail_page(self):
        page = QWidget()
        page.setObjectName("cxPage")
        v = QVBoxLayout(page)
        v.setContentsMargins(0, 0, 0, 0)
        v.setSpacing(6)

        self.lbl_xe_canh_bao = QLabel("")
        self.lbl_xe_canh_bao.setWordWrap(True)
        self.lbl_xe_canh_bao.setStyleSheet(
            "background: #fff1dc; border: 1px solid #f0c48a; border-radius: 4px; "
            "padding: 4px; color: #5a3b00; font-weight: 600;"
        )
        self.lbl_xe_canh_bao.hide()
        v.addWidget(self.lbl_xe_canh_bao)

        # Định mức (1 dòng) + form cấp xăng chung 1 lưới.
        self.box_entry = QWidget()
        self.box_entry.setObjectName("cxPage")
        grid = self._form_grid()
        self.box_entry.setLayout(grid)
        self._build_dinh_muc_row(grid, 0)
        self._build_entry_rows(grid, 1)
        v.addWidget(self.box_entry)
        self.box_dinh_muc = self.box_entry  # tooltip định mức gắn vào khung nhập

        line = QFrame()
        line.setFrameShape(QFrame.HLine)
        line.setStyleSheet("color: #e1e4ea;")
        v.addWidget(line)

        # Tiêu đề + Tổng + nút Mở to/Xuất Excel chung 1 hàng (gọn chiều cao).
        history_header = QHBoxLayout()
        history_header.addWidget(QLabel("Lịch sử các lần cấp trước:"))
        self.lbl_history_total = QLabel("")
        self.lbl_history_total.setStyleSheet("font-weight: 700;")
        history_header.addWidget(self.lbl_history_total)
        history_header.addStretch(1)
        self.btn_export = QPushButton(_icon(self, QStyle.StandardPixmap.SP_DialogSaveButton), "Xuất Excel...")
        self.btn_export.clicked.connect(self._on_export)
        history_header.addWidget(self.btn_export)
        v.addLayout(history_header)

        self.tbl_history = QTableWidget()
        # Lọc kiểu Excel (nút ▼ trên tiêu đề) + bấm tiêu đề để sắp xếp.
        self.history_filter = TableFilter(self.tbl_history)
        self.history_filter.changed.connect(self._update_history_total)
        self.tbl_history.setColumnCount(len(HISTORY_COLUMNS))
        self.tbl_history.setHorizontalHeaderLabels(HISTORY_COLUMNS)
        self.tbl_history.setEditTriggers(QTableWidget.NoEditTriggers)
        self.tbl_history.setAlternatingRowColors(True)
        self.tbl_history.horizontalHeader().setSectionResizeMode(QHeaderView.ResizeToContents)
        self.tbl_history.setSortingEnabled(True)
        self.tbl_history.cellClicked.connect(self._on_history_row_clicked)
        self.tbl_history.setMinimumHeight(100)  # luôn thấy ít nhất ~2-3 dòng
        v.addWidget(self.tbl_history, 1)
        btn_mo_to = add_expand_button(self.tbl_history, "Lịch sử cấp xăng")
        if btn_mo_to is not None:  # dời nút từ dưới bảng lên hàng tiêu đề
            v.removeWidget(btn_mo_to)
            history_header.insertWidget(history_header.count() - 1, btn_mo_to)
        return page

    @staticmethod
    def _make_searchable_combo():
        combo = QComboBox()
        combo.setEditable(True)
        combo.setInsertPolicy(QComboBox.NoInsert)
        return combo

    def _build_selector_grid(self):
        grid = self._form_grid()

        grid.addWidget(_nhan_form("Giáo viên:"), 0, 0)
        self.cbo_teacher = self._make_searchable_combo()
        self.cbo_teacher.lineEdit().setPlaceholderText("Gõ tên giáo viên để tìm...")
        self.cbo_teacher.activated.connect(lambda _i: self._on_selector_changed("giao_vien"))
        self.cbo_teacher.lineEdit().editingFinished.connect(lambda: self._on_selector_changed("giao_vien"))
        grid.addWidget(self.cbo_teacher, 0, 1)

        grid.addWidget(_nhan_form("Khóa học:"), 0, 2)
        # editable để gõ tìm (giống Giáo viên/Biển số xe) - khác 2 ô kia ở
        # chỗ giá trị thật đọc qua currentData() (mã khóa), không phải chữ
        # hiển thị - xem _on_khoa_editing_finished (chặn gõ sai lệch dữ liệu).
        self.cbo_khoa = self._make_searchable_combo()
        self.cbo_khoa.lineEdit().setPlaceholderText("Nhập hoặc chọn...")
        self.cbo_khoa.currentIndexChanged.connect(self._on_khoa_index_changed)
        self.cbo_khoa.lineEdit().editingFinished.connect(self._on_khoa_editing_finished)
        grid.addWidget(self.cbo_khoa, 0, 3)
        # Biển số xe nằm ở phần nhập (_build_entry_rows) - vẫn là self.cbo_xe,
        # logic 3 ô liên kết (_settle_selectors_once) không đổi.
        return grid

    def _build_dinh_muc_row(self, grid, r):
        grid.addWidget(_nhan_form("Định mức:"), r, 0)
        row = QHBoxLayout()
        row.setSpacing(6)
        self.chip_tong = _StatChip("Tổng")
        self.chip_da_cap = _StatChip("Đã cấp")
        self.chip_con_lai = _StatChip("Còn lại")
        row.addWidget(self.chip_tong)
        row.addWidget(self.chip_da_cap)
        row.addWidget(self.chip_con_lai)
        self.lbl_dinh_muc_note = _NoteLabel("")  # rỗng thì ẩn - không chiếm chỗ
        self.lbl_dinh_muc_note.setWordWrap(True)
        row.addWidget(self.lbl_dinh_muc_note, 1)
        row.addStretch(0)
        self.btn_sua_dinh_muc = QPushButton("Sửa định mức...")
        self.btn_sua_dinh_muc.clicked.connect(self._on_sua_dinh_muc)
        row.addWidget(self.btn_sua_dinh_muc)
        self.btn_dinh_muc_goc = QPushButton("Dùng định mức gốc")
        self.btn_dinh_muc_goc.clicked.connect(self._on_dung_dinh_muc_goc)
        row.addWidget(self.btn_dinh_muc_goc)
        grid.addLayout(row, r, 1, 1, 3)

    def _build_entry_rows(self, grid, r0):
        # Xếp từng CẶP liên quan cùng 1 hàng: Ngày/Biển số (khi nào, xe nào),
        # Nhiên liệu/Loại sổ (cấp gì, sổ nào), Số lượng/Số phiếu, Ghi chú/nút.
        grid.addWidget(_nhan_form("Ngày cấp:"), r0, 0)
        self.date_edit = QDateEdit()
        self.date_edit.setCalendarPopup(True)
        self.date_edit.setDisplayFormat("dd/MM/yyyy")
        self.date_edit.setDate(QDate.currentDate())
        grid.addWidget(self.date_edit, r0, 1)

        grid.addWidget(_nhan_form("Biển số xe:"), r0, 2)
        self.cbo_xe = self._make_searchable_combo()
        self.cbo_xe.lineEdit().setPlaceholderText("Nhập hoặc chọn...")
        self.cbo_xe.activated.connect(lambda _i: self._on_selector_changed("xe"))
        self.cbo_xe.lineEdit().editingFinished.connect(lambda: self._on_selector_changed("xe"))
        grid.addWidget(self.cbo_xe, r0, 3)

        grid.addWidget(_nhan_form("Nhiên liệu:"), r0 + 1, 0)
        self.grp_nhien_lieu = QButtonGroup(self)
        hang_nl = QHBoxLayout()
        hang_nl.setSpacing(8)
        for nl in NHIEN_LIEU_OPTIONS:
            btn = self._nut_chon(nl)
            self.grp_nhien_lieu.addButton(btn)
            hang_nl.addWidget(btn)
        hang_nl.addStretch(1)
        self.grp_nhien_lieu.buttonClicked.connect(lambda b: self._on_nhien_lieu_changed(b.text()))
        grid.addLayout(hang_nl, r0 + 1, 1)

        grid.addWidget(_nhan_form("Loại sổ:"), r0 + 1, 2)
        self.grp_loai_so = QButtonGroup(self)
        self.hang_loai_so = QHBoxLayout()
        self.hang_loai_so.setSpacing(8)
        self.hang_loai_so.addStretch(1)
        grid.addLayout(self.hang_loai_so, r0 + 1, 3)

        grid.addWidget(_nhan_form("Số lượng:"), r0 + 2, 0)
        self.txt_so_luong = QLineEdit()
        self.txt_so_luong.setValidator(QRegularExpressionValidator(_SO_LUONG_KY_TU_RE))
        self.txt_so_luong.setPlaceholderText("vd: 2x30, 4x20, 20, 50")
        self.txt_so_luong.setToolTip(_GHI_CHU_SO_LUONG)
        self.txt_so_luong.returnPressed.connect(self._on_submit)
        grid.addWidget(self.txt_so_luong, r0 + 2, 1)

        grid.addWidget(_nhan_form("Số phiếu:"), r0 + 2, 2)
        self.txt_so_phieu = QLineEdit()
        self.txt_so_phieu.setValidator(QRegularExpressionValidator(_SO_PHIEU_KY_TU_RE))
        self.txt_so_phieu.setPlaceholderText("vd: 2,3,4 hoặc 2-4")
        self.txt_so_phieu.setToolTip(_GHI_CHU_SO_PHIEU)
        grid.addWidget(self.txt_so_phieu, r0 + 2, 3)

        grid.addWidget(_nhan_form("Ghi chú:"), r0 + 3, 0)
        self.txt_ghi_chu = QLineEdit()
        grid.addWidget(self.txt_ghi_chu, r0 + 3, 1)

        self._chon_nhien_lieu(NHIEN_LIEU_OPTIONS[0])

        row_nut = QHBoxLayout()
        self.btn_submit = QPushButton(_icon(self, QStyle.StandardPixmap.SP_DialogApplyButton), "Cấp xăng")
        self.btn_submit.setObjectName("primary")
        self.btn_submit.clicked.connect(self._on_submit)
        row_nut.addWidget(self.btn_submit)
        self.btn_cancel_edit = QPushButton("Hủy sửa")
        self.btn_cancel_edit.clicked.connect(self._cancel_edit)
        self.btn_cancel_edit.setVisible(False)
        row_nut.addWidget(self.btn_cancel_edit)
        self.btn_delete_record = QPushButton("Xóa phiếu")
        self.btn_delete_record.clicked.connect(self._on_delete_current)
        self.btn_delete_record.setVisible(False)
        row_nut.addWidget(self.btn_delete_record)
        self.lbl_submit_status = QLabel("")
        self.lbl_submit_status.setStyleSheet("color: #1a7f37; font-weight: 600;")
        row_nut.addWidget(self.lbl_submit_status)
        row_nut.addStretch(1)
        grid.addLayout(row_nut, r0 + 3, 3)

    @staticmethod
    def _nut_chon(text):
        btn = QPushButton(text)
        btn.setObjectName("nutChon")
        btn.setCheckable(True)
        btn.setCursor(Qt.CursorShape.PointingHandCursor)
        return btn

    def _chon_nhien_lieu(self, nhien_lieu, loai_so=None):
        """Bấm sẵn nút Nhiên liệu `nhien_lieu` (từ code, không qua click) rồi
        dựng lại hàng Loại sổ - `loai_so` như _on_nhien_lieu_changed."""
        for btn in self.grp_nhien_lieu.buttons():
            btn.setChecked(btn.text() == nhien_lieu)
        self._on_nhien_lieu_changed(nhien_lieu, loai_so)

    def _on_nhien_lieu_changed(self, nhien_lieu, loai_so=None):
        """Dựng lại hàng nút Loại sổ theo nhiên liệu vừa chọn rồi bấm sẵn
        `loai_so` (mặc định: sổ ĐẦU TIÊN). Phiếu cũ có Loại sổ không nằm trong
        danh sách (vd gõ tay trước đây) thì thêm 1 nút riêng cho giá trị đó -
        sửa phiếu cũ không bị mất/đổi Loại sổ mà người dùng không hề chọn."""
        for btn in self.grp_loai_so.buttons():
            self.grp_loai_so.removeButton(btn)
            self.hang_loai_so.removeWidget(btn)
            # Tách khỏi box NGAY - deleteLater chỉ xóa ở vòng sự kiện sau, lúc
            # đó nút cũ vẫn treo trên box (ngoài layout) và đè lên các ô khác.
            btn.hide()
            btn.setParent(None)
            btn.deleteLater()

        items = list(LOAI_SO_THEO_NHIEN_LIEU.get(nhien_lieu, []))
        if loai_so and loai_so not in items:
            items.append(loai_so)
        chon = loai_so or (items[0] if items else None)
        for i, text in enumerate(items):
            btn = self._nut_chon(text)
            btn.setChecked(text == chon)
            self.grp_loai_so.addButton(btn)
            self.hang_loai_so.insertWidget(i, btn)

    def _nhien_lieu_dang_chon(self):
        btn = self.grp_nhien_lieu.checkedButton()
        return btn.text() if btn else ""

    def _loai_so_dang_chon(self):
        btn = self.grp_loai_so.checkedButton()
        return btn.text() if btn else ""

    # ---------------- 3 combobox liên kết ----------------
    def _on_selector_changed(self, source=None):
        if self._updating_selectors:
            return

        # Gõ tự do ra 1 cái tên/biển số KHÔNG có trong hệ thống (khác lúc
        # BỊ lọc hẹp còn 0 lựa chọn vì chọn kèm 1 ô khác - đây là ô người
        # dùng VỪA gõ xong, so với TOÀN BỘ dữ liệu, không lọc theo 2 ô kia) -
        # báo ngay rồi TRẢ VỀ GIÁ TRỊ CŨ, không để lọt vào luồng lọc liên kết
        # bên dưới (sẽ chỉ làm Khóa học/Biển số xe trống trơn mà không rõ vì
        # sao, như lúc trước khi có kiểm tra này).
        if source == "giao_vien":
            gv_text = self.cbo_teacher.currentText().strip()
            if gv_text and gv_text != self._last_teacher_text and not self._la_giao_vien_hop_le(gv_text):
                QMessageBox.warning(
                    self, "Giáo viên không có trong danh sách",
                    f"Không tìm thấy giáo viên '{gv_text}' - gõ lại tên hoặc chọn 1 tên có sẵn trong danh sách.",
                )
                self.cbo_teacher.blockSignals(True)
                self.cbo_teacher.setCurrentText(self._last_teacher_text)
                self.cbo_teacher.blockSignals(False)
                return
        elif source == "xe":
            xe_text = self.cbo_xe.currentText().strip()
            if xe_text and xe_text != self._last_xe_text and not self._la_bien_so_hop_le(xe_text):
                QMessageBox.warning(
                    self, "Biển số không có trong danh sách",
                    f"Không tìm thấy biển số '{xe_text}' - gõ lại hoặc chọn 1 biển số có sẵn trong danh sách.",
                )
                self.cbo_xe.blockSignals(True)
                self.cbo_xe.setCurrentText(self._last_xe_text)
                self.cbo_xe.blockSignals(False)
                return

        self._updating_selectors = True
        try:
            if source == "giao_vien":
                # Chọn giáo viên MỚI -> RESET Khóa + Xe (khác 2 ô kia, vốn chỉ
                # cập nhật 2 cái còn lại khi đang bỏ trống) - giáo viên là lựa
                # chọn gốc, đổi giáo viên thì lựa chọn khóa/xe cũ (của giáo
                # viên khác) không còn ý nghĩa gì nữa.
                #
                # CHỈ reset khi tên THỰC SỰ đổi (so với _last_teacher_text) -
                # editingFinished phát ra MỖI LẦN ô này mất focus, kể cả khi
                # chữ không đổi (vd tab/click sang ô Số lượng sau khi đã chọn
                # xong cả 3 ô) - nếu cứ reset vô điều kiện thì chỉ cần rời
                # khỏi ô Giáo viên là khóa/xe đã chọn bị xóa sạch, kể cả lúc
                # app tự đưa focus sang ô Số lượng sau khi vừa chọn xong (xem
                # _cancel_edit).
                gv_text = self.cbo_teacher.currentText().strip()
                if gv_text != self._last_teacher_text:
                    # Chọn khóa trước rồi mới gõ giáo viên: giáo viên có dạy
                    # khóa đó thì giữ khóa đã chọn.
                    giu_khoa = not self._last_teacher_text and any(
                        a["ma_khoa"] == self.cbo_khoa.currentData()
                        and attach_files.normalize_name(a["giao_vien"]) == attach_files.normalize_name(gv_text)
                        for a in self._all_assignments)
                    if not giu_khoa:
                        self._set_combo_blank(self.cbo_khoa)
                    self._set_combo_blank(self.cbo_xe)

            # Lặp tối đa vài vòng: mỗi vòng có thể tự chọn luôn 1 combobox
            # (xem _repopulate_*_combo - chỉ có đúng 1 lựa chọn thì tự chọn),
            # việc đó lại làm hẹp thêm lựa chọn của combobox còn lại - lặp
            # tới khi không còn gì đổi thêm (3 trường nên tối đa 3 vòng).
            for _ in range(3):
                if not self._settle_selectors_once(source):
                    break
        finally:
            self._updating_selectors = False

        self._last_teacher_text = self.cbo_teacher.currentText().strip()
        self._last_xe_text = self.cbo_xe.currentText().strip()
        self._resolve_and_reload_detail()

    def _snapshot_matches(self):
        """Đọc giá trị hiện tại của cả 3 ô + lọc `_all_assignments` theo đó -
        tách riêng để `_settle_selectors_once` gọi lại NGAY SAU mỗi lần 1 ô
        vừa được tự chọn, không dùng giá trị CŨ (từ trước khi ô đó có giá
        trị) để lọc ô tiếp theo: nếu không, Khóa học vừa tự chọn và Biển số xe
        có thể KHÔNG khớp nhau."""
        gv = self.cbo_teacher.currentText().strip() or None
        khoa_ma = self.cbo_khoa.currentData()
        xe = self.cbo_xe.currentText().strip() or None

        gv_norm = attach_files.normalize_name(gv) if gv else None
        xe_norm = attach_files.normalize_plate(xe) if xe else None

        matches = [
            a for a in self._all_assignments
            if (not gv_norm or attach_files.normalize_name(a["giao_vien"]) == gv_norm)
            and (not khoa_ma or a["ma_khoa"] == khoa_ma)
            and (not xe_norm or attach_files.normalize_plate(a["xe"]) == xe_norm)
        ]
        return matches, gv, khoa_ma, xe

    def _settle_selectors_once(self, source):
        """1 vòng cập nhật: với mỗi ô CÒN LẠI (khác `source`) - lọc theo giá
        trị các ô khác đang có, nạp lại danh sách từ kết quả đó. Giáo viên để
        trống chờ người dùng gõ; có giáo viên rồi thì Khóa học và Biển số xe
        tự chọn. Trả về True nếu có ô nào vừa
        được tự chọn (cần gọi lại để lọc hẹp thêm ô còn lại)."""
        matches, gv, khoa_ma, xe = self._snapshot_matches()

        changed = False
        if source != "giao_vien" and not gv:
            self._repopulate_teacher_combo(matches)
        if source != "khoa" and not khoa_ma and self._repopulate_khoa_combo(matches, tu_chon=bool(gv)):
            changed = True
            matches, gv, khoa_ma, xe = self._snapshot_matches()
        if source != "xe" and not xe and self._repopulate_xe_combo(matches, gv_khoa_set=bool(gv and khoa_ma)):
            changed = True
        return changed

    @staticmethod
    def _set_combo_blank(combo):
        """Bỏ chọn hẳn (currentText() rỗng) - dùng -1, KHÔNG dùng 0: ô Biển
        số xe lúc đã tự chọn sẵn 1 xe (_repopulate_xe_combo, gv_khoa_set)
        không hề thêm mục rỗng ở đầu danh sách (tu_chon=True), nên mục 0 lúc
        đó là 1 biển số THẬT - setCurrentIndex(0) tưởng là "bỏ trống" nhưng
        lại giữ nguyên biển số xe của lượt chọn giáo viên TRƯỚC ĐÓ, khiến
        giáo viên mới chọn bị lọc nhầm theo xe cũ (tưởng không có khóa nào)."""
        combo.blockSignals(True)
        combo.setCurrentIndex(-1)
        combo.blockSignals(False)

    def _repopulate_teacher_combo(self, matches):
        """Nạp danh sách giáo viên, ĐỂ TRỐNG chờ người dùng gõ tìm (không tự
        chọn ai). Luôn đủ mọi giáo viên - người khớp khóa đang chọn (`matches`)
        xếp trước."""
        khop = {a["giao_vien"] for a in matches if a["giao_vien"]}
        tat_ca = {a["giao_vien"] for a in self._all_assignments if a["giao_vien"]}
        names = sorted(khop, key=attach_files.given_name_sort_key) + sorted(
            tat_ca - khop, key=attach_files.given_name_sort_key)
        self.cbo_teacher.blockSignals(True)
        self.cbo_teacher.clear()
        self.cbo_teacher.addItems(names)
        self.cbo_teacher.setCurrentIndex(-1)
        self._set_completer(self.cbo_teacher, names)
        self.cbo_teacher.blockSignals(False)

    def _repopulate_khoa_combo(self, matches, tu_chon):
        """Nạp lại danh sách khóa từ `matches`. Đã có giáo viên (`tu_chon`) thì
        TỰ CHỌN luôn 1 khóa, chưa có thì để trống. Trả về True nếu vừa tự chọn."""
        by_khoa = {}
        for a in matches:
            by_khoa.setdefault(a["ma_khoa"], a)
        items = sorted(by_khoa.values(), key=lambda a: (a["status"] == "Đã đào tạo", a["ma_khoa"]))
        dang_day = [a for a in items if a["status"] == "Đang đào tạo"]

        self.cbo_khoa.blockSignals(True)
        self.cbo_khoa.clear()
        labels = []
        for a in items:
            label = f"{a['ma_khoa']} ({a['lop']})"
            if a["ma_khoa"].startswith(khoa_tay.MA_TAM):
                label = f"{a['lop']} (thêm tay, chưa có mã khóa)"
            if a.get("tu_ngay") and a.get("den_ngay"):
                label += f" [{a['tu_ngay']} → {a['den_ngay']}]"
            da_ket_thuc = a["status"] == "Đã đào tạo"
            if da_ket_thuc:
                label += " - ĐÃ KẾT THÚC"
            self.cbo_khoa.addItem(label, a["ma_khoa"])
            labels.append(label)
            if da_ket_thuc:
                self.cbo_khoa.setItemData(self.cbo_khoa.count() - 1, _MAU_KHOA_HET_HAN, Qt.ForegroundRole)
        # Mặc định chọn luôn khóa ĐANG DẠY (nếu có), không thì khóa đầu tiên.
        target = -1
        if tu_chon and items:
            target = self._khoa_dang_day_index() if dang_day else 0
        self.cbo_khoa.setCurrentIndex(target)
        self._set_completer(self.cbo_khoa, labels)
        self.cbo_khoa.blockSignals(False)
        return target >= 0

    def _khoa_dang_day_index(self):
        """Vị trí trong ô Khóa học của khóa ĐANG DẠY - dạy nhiều khóa cùng
        lúc thì lấy khóa BẮT ĐẦU GẦN NHẤT. -1 nếu không có."""
        best, best_start = -1, None
        for i in range(self.cbo_khoa.count()):
            ma = self.cbo_khoa.itemData(i)
            a = next((x for x in self._all_assignments
                      if x["ma_khoa"] == ma and x["status"] == "Đang đào tạo"), None)
            if a is None:
                continue
            start = _parse_ngay(a.get("tu_ngay", "")) or date.min
            if best_start is None or start > best_start:
                best, best_start = i, start
        return best

    def _on_khoa_index_changed(self, _index):
        self._on_selector_changed("khoa")

    def _on_khoa_editing_finished(self):
        """Khóa học đọc giá trị qua currentData() (mã khóa thật), không qua
        currentText() (chỉ là nhãn hiển thị) - khác Giáo viên/Biển số xe. Cho
        gõ để tìm (completer) nhưng gõ xong mà KHÔNG khớp đúng mục nào đang
        chọn thì phải trả chữ hiển thị về đúng mục đang chọn (currentIndex
        không đổi) - nếu không, chữ hiển thị sẽ lệch khỏi mã khóa thật đang
        dùng (currentData), gây nhầm lẫn/chọn sai khóa. Gõ ra chữ khác hẳn
        (không rỗng) thì báo luôn, khỏi để người dùng tưởng đã chọn xong mà
        thực ra app vừa âm thầm trả lại giá trị cũ."""
        idx = self.cbo_khoa.currentIndex()
        dung_text = self.cbo_khoa.itemText(idx) if idx >= 0 else ""
        typed = self.cbo_khoa.lineEdit().text().strip()
        if typed and typed != dung_text.strip():
            QMessageBox.warning(
                self, "Khóa học không có trong danh sách",
                f"Không tìm thấy khóa học khớp với '{typed}' - gõ lại hoặc chọn 1 khóa có sẵn trong danh sách.",
            )
        if self.cbo_khoa.lineEdit().text() != dung_text:
            self.cbo_khoa.lineEdit().setText(dung_text)

    def _repopulate_xe_combo(self, matches, gv_khoa_set):
        """Nạp lại danh sách biển số - LUÔN hiện TẤT CẢ biển số đang có trong
        dữ liệu (không chỉ xe của giáo viên/khóa đang chọn - `matches`) để
        giáo viên có thể CẤP CHO XE KHÁC khóa này không chính thức phân công
        (vd xe quen hỏng, mượn tạm xe khác) - xe KHỚP (`matches`, xe chính
        thức của giáo viên/khóa đang chọn) xếp LÊN ĐẦU danh sách, các xe còn
        lại tô đỏ xếp sau để phân biệt, nhưng vẫn chọn được (xem _resolve_
        and_reload_detail - cho phép "override" xe).

        `gv_khoa_set`: đã chọn xong CẢ giáo viên lẫn khóa (nên `matches` phản
        ánh đúng xe chính thức của riêng cặp đó) - chỉ khi đó mới MẶC ĐỊNH
        chọn sẵn xe đúng đầu tiên (không để trống) - còn khi giáo viên/khóa
        chưa chọn xong (matches chưa có nghĩa thật) thì vẫn để trống chờ
        chọn, không tự ý chọn đại 1 xe. Trả về True nếu vừa tự chọn."""
        plates_dung = sorted({a["xe"] for a in matches if a["xe"]})
        plates_dung_set = set(plates_dung)
        plates_khac = sorted({a["xe"] for a in self._all_assignments if a["xe"]} - plates_dung_set)

        self.cbo_xe.blockSignals(True)
        self.cbo_xe.clear()
        tu_chon = gv_khoa_set and bool(plates_dung)
        if not tu_chon:
            self.cbo_xe.addItem("")
        for p in plates_dung:
            self.cbo_xe.addItem(p)
        for p in plates_khac:
            self.cbo_xe.addItem(p)
            self.cbo_xe.setItemData(self.cbo_xe.count() - 1, _MAU_KHOA_HET_HAN, Qt.ForegroundRole)
        self.cbo_xe.setCurrentIndex(0)
        self._set_completer(self.cbo_xe, [*plates_dung, *plates_khac])
        self.cbo_xe.blockSignals(False)
        return tu_chon

    @staticmethod
    def _set_completer(combo, items):
        completer = QCompleter(items, combo)
        completer.setCaseSensitivity(Qt.CaseInsensitive)
        completer.setFilterMode(Qt.MatchContains)
        combo.setCompleter(completer)

    # ---------------- xác định bộ 3 đang chọn + nạp chi tiết ----------------
    def _resolve_and_reload_detail(self):
        gv = self.cbo_teacher.currentText().strip()
        khoa_ma = self.cbo_khoa.currentData()
        xe = self.cbo_xe.currentText().strip()

        if not gv or not khoa_ma or not xe:
            self._current_assignment = None
            self._show_placeholder("Chọn đủ Giáo viên / Khóa học / Biển số xe để cấp xăng." if gv
                                   else "Gõ tên giáo viên để bắt đầu cấp xăng.")
            return

        gv_norm = attach_files.normalize_name(gv)
        xe_norm = attach_files.normalize_plate(xe)
        exact = next(
            (a for a in self._all_assignments
             if attach_files.normalize_name(a["giao_vien"]) == gv_norm
             and a["ma_khoa"] == khoa_ma
             and attach_files.normalize_plate(a["xe"]) == xe_norm),
            None,
        )
        if exact is not None:
            self._current_assignment = exact
            self._xe_override = False
            self._show_detail_content()
            self._reload_allowance_and_history()
            return

        # Không khớp đúng xe nào trong phân công (giáo viên, khóa) này - vẫn
        # CHO PHÉP cấp cho XE KHÁC nếu giáo viên có dạy khóa đó (chỉ khác xe -
        # xem _repopulate_xe_combo, combobox Biển số xe hiện TẤT CẢ xe, tô đỏ
        # xe không chính thức) - vd xe phân công hư, đổi tạm xe khác. Định mức
        # tính theo GIÁO VIÊN trong khóa: phiếu cho xe thay thế vẫn trừ vào
        # định mức của xe phân công (xem CapXangModel.wallet_key_of).
        base = next(
            (a for a in self._all_assignments
             if attach_files.normalize_name(a["giao_vien"]) == gv_norm and a["ma_khoa"] == khoa_ma),
            None,
        )
        if base is None:
            self._current_assignment = None
            self._xe_override = False
            self._show_placeholder(
                f"'{gv}' không được phân công dạy khóa '{khoa_ma}' - kiểm tra lại lựa chọn."
            )
            return

        self._current_assignment = {**base, "xe": xe, "xe_dinh_muc": base["xe"]}
        self._xe_override = True
        self._show_detail_content()
        self._reload_allowance_and_history()

    def _show_placeholder(self, text):
        self.lbl_placeholder.setText(text)
        self.stack.setCurrentIndex(0)
        self.btn_export.setEnabled(False)

    def _show_detail_content(self):
        self.stack.setCurrentIndex(1)

    def _reload_allowance_and_history(self):
        a = self._current_assignment
        if self._xe_override:
            self.lbl_xe_canh_bao.setText(
                f"⚠ Đang cấp cho xe thay thế '{a['xe']}' - xe phân công cho "
                f"'{a['giao_vien']}' trong khóa {a['ma_khoa']} ({a['lop']}) là "
                f"'{a['xe_dinh_muc']}'. Số lít vẫn tính vào định mức của giáo viên này "
                "trong khóa (Định mức / Đã cấp / Còn lại bên dưới)."
            )
            self.lbl_xe_canh_bao.show()
        else:
            self.lbl_xe_canh_bao.hide()
        allowances = self.model.allowances_for_teacher(a["giao_vien"])
        self._current_allowance = allowances.get((a["ma_khoa"], _xe_dinh_muc(a)))
        self._render_dinh_muc_box()
        self._cancel_edit()
        self._render_history()

    # ---------------- khối định mức ----------------
    def _render_dinh_muc_box(self):
        allowance = self._current_allowance
        if not allowance:
            self.chip_tong.set_value("—")
            self.chip_da_cap.set_value("—")
            self.chip_con_lai.set_value("—")
            self.lbl_dinh_muc_note.setText(
                "Chưa có định mức nào ghi nhận cho khóa/xe này - bấm \"Sửa định mức...\" để nhập tay."
            )
            self.box_dinh_muc.setToolTip("")
            self.btn_sua_dinh_muc.setEnabled(True)
            self.btn_dinh_muc_goc.setEnabled(False)
            return

        a = self._current_assignment
        contrib = self.model.contrib_for(allowance, a["giao_vien"]) or {}
        override = contrib.get("override")

        tong, da_cap, con_lai = allowance["tong"], allowance["da_cap"], allowance["con_lai"]

        color = ""
        if con_lai is not None and con_lai < 0:
            color = _MAU_CHU_VUOT
        elif tong and con_lai is not None and con_lai < 0.1 * tong:
            color = _MAU_CHU_SAP_HET

        self.chip_tong.set_value(f"{_fmt_so(tong)} lít" if tong is not None else "Chưa rõ")
        self.chip_da_cap.set_value(f"{_fmt_so(da_cap)} lít")
        self.chip_con_lai.set_value(
            f"{_fmt_so(con_lai)} lít" if con_lai is not None else "—", color or "#1f2328"
        )

        notes = []
        if override:
            dm_goc = contrib.get("dinh_muc_goc")
            if tong_override(contrib) is not None:
                goc_text = (
                    f"{_fmt_so(dm_goc * contrib['so_hoc_vien'])} lít" if dm_goc is not None else "chưa tính được"
                )
                note = f"Định mức phần của '{a['giao_vien']}' ĐÃ SỬA TAY (gốc: {goc_text})"
            else:
                goc_text = f"{_fmt_so(dm_goc)} lít/HV" if dm_goc is not None else "chưa có"
                note = (
                    f"Định mức/HV phần của '{a['giao_vien']}' đã sửa tay cho khóa này: "
                    f"{_fmt_so(contrib['dinh_muc'])} lít/HV (gốc: {goc_text})"
                )
            if override.get("ghi_chu"):
                note += f" - lý do: {override['ghi_chu']}"
            notes.append(note)
        elif tong is None:
            notes.append("Chưa có định mức (lít/học viên) cho xe/giáo viên này.")
        dc = [c for c in (allowance or {}).get("contribs", []) if c.get("dieu_chinh")]
        if dc:
            notes.append("Đã tính điều chỉnh: " + "; ".join(
                (f"{c['giao_vien']}: " if len(allowance["contribs"]) > 1 else "")
                + dieu_chinh_text(c["dieu_chinh"], c.get("dieu_chinh_ghi_chu", ""))
                for c in dc) + ".")
        if con_lai is not None and con_lai < 0:
            notes.append(f"⚠ ĐÃ CẤP VƯỢT ĐỊNH MỨC {_fmt_so(-con_lai)} lít.")
        self.lbl_dinh_muc_note.setText(" ".join(notes))
        self.lbl_dinh_muc_note.setStyleSheet(
            f"color: {_MAU_CHU_VUOT}; font-weight: 600;" if con_lai is not None and con_lai < 0
            else "color: #6c757d;"
        )
        self.box_dinh_muc.setToolTip(format_allowance_tooltip(allowance))
        self.btn_sua_dinh_muc.setEnabled(True)
        self.btn_dinh_muc_goc.setEnabled(bool(override))

    def _on_sua_dinh_muc(self):
        a = self._current_assignment
        if not a:
            return
        allowance = self._current_allowance or {}
        contrib = self.model.contrib_for(allowance, a["giao_vien"]) or {}
        override = contrib.get("override") or {}
        # Không tính điều chỉnh +/- (tab KHÓA HỌC) - nó vẫn được cộng thêm sau.
        current_tong = contrib_sub_tong(contrib, dieu_chinh=False) if contrib else None

        dialog = QDialog(self)
        dialog.setWindowTitle("Sửa định mức")
        layout = QVBoxLayout(dialog)
        label_khoa = f"Khóa {a['ma_khoa']} ({a['lop']}) - xe {_xe_dinh_muc(a)}"
        if len(allowance.get("contribs") or []) > 1:
            label_khoa += f" - chỉ sửa phần của '{a['giao_vien']}' (xe này dùng chung nhiều giáo viên/ca)"
        layout.addWidget(QLabel(label_khoa))

        row1 = QHBoxLayout()
        row1.addWidget(QLabel("Tổng định mức mới (lít):"))
        edit_tong = QLineEdit(_fmt_so(current_tong) if current_tong is not None else "")
        edit_tong.setValidator(QRegularExpressionValidator(_SO_LUONG_MOI_RE))
        row1.addWidget(edit_tong)
        layout.addLayout(row1)

        row2 = QHBoxLayout()
        row2.addWidget(QLabel("Lý do (tùy chọn):"))
        edit_ghi_chu = QLineEdit(override.get("ghi_chu", ""))
        row2.addWidget(edit_ghi_chu)
        layout.addLayout(row2)

        buttons = QDialogButtonBox(QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel)
        buttons.accepted.connect(dialog.accept)
        buttons.rejected.connect(dialog.reject)
        layout.addWidget(buttons)

        if dialog.exec() != QDialog.DialogCode.Accepted:
            return
        text = edit_tong.text().strip().replace(",", ".")
        try:
            tong_lit = float(text)
        except ValueError:
            QMessageBox.warning(self, "Số không hợp lệ", "Nhập 1 số lít hợp lệ.")
            return
        self.model.set_dinh_muc_override(a["ma_khoa"], _xe_dinh_muc(a), a["giao_vien"], tong_lit, edit_ghi_chu.text())
        self._reload_allowance_and_history()
        self.du_lieu_da_doi.emit()

    def _on_dung_dinh_muc_goc(self):
        a = self._current_assignment
        if not a:
            return
        self.model.clear_dinh_muc_override(a["ma_khoa"], _xe_dinh_muc(a), a["giao_vien"])
        self._reload_allowance_and_history()
        self.du_lieu_da_doi.emit()

    def _la_giao_vien_hop_le(self, gv):
        """Tương tự _la_bien_so_hop_le nhưng cho ô "Giáo viên" - gõ tự do để
        tìm/chọn, nhưng phải khớp (sau chuẩn hóa) 1 giáo viên ĐÃ CÓ trong hệ
        thống (_all_assignments)."""
        gv_norm = attach_files.normalize_name(gv)
        return any(attach_files.normalize_name(a["giao_vien"]) == gv_norm for a in self._all_assignments if a["giao_vien"])

    # ---------------- nhập/sửa phiếu ----------------
    def _la_bien_so_hop_le(self, xe):
        """Biển số ô "Biển số xe" cho gõ tự do (để tìm/chọn, hoặc mượn xe
        KHÁC xe chính thức phân công - xem _repopulate_xe_combo/_resolve_
        and_reload_detail) - nhưng KHÔNG cho tự bịa biển số mới lúc lưu
        phiếu: phải khớp (sau chuẩn hóa) 1 biển số ĐÃ CÓ trong hệ thống
        (_all_assignments, không cần đúng xe chính thức của giáo viên/khóa
        đang chọn)."""
        xe_norm = attach_files.normalize_plate(xe)
        return any(attach_files.normalize_plate(x["xe"]) == xe_norm for x in self._all_assignments if x["xe"])

    def _confirm_vuot_dinh_muc(self, assignment, allowance, new_lit, old_lit):
        if not allowance or allowance["tong"] is None:
            return True
        sau_khi_cap = allowance["da_cap"] - old_lit + new_lit
        vuot = sau_khi_cap - allowance["tong"]
        if vuot <= 0:
            return True
        con_lai_truoc = allowance["tong"] - (allowance["da_cap"] - old_lit)
        answer = QMessageBox.question(
            self, "Vượt định mức xăng",
            f"Khóa {assignment['ma_khoa']} - xe {_xe_dinh_muc(assignment)} chỉ còn "
            f"{_fmt_so(con_lai_truoc)} lít (định mức {_fmt_so(allowance['tong'])} lít, "
            f"đã cấp {_fmt_so(allowance['da_cap'] - old_lit)} lít).\n"
            f"Phiếu này {_fmt_so(new_lit)} lít -> VƯỢT định mức {_fmt_so(vuot)} lít.\n\n"
            "Vẫn cấp và lưu phiếu này?",
            QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
            QMessageBox.StandardButton.No,
        )
        return answer == QMessageBox.StandardButton.Yes

    def _on_submit(self):
        a = self._current_assignment
        if not a:
            return
        if not self._la_bien_so_hop_le(a["xe"]):
            QMessageBox.warning(
                self, "Biển số không có trong danh sách",
                f"Biển số '{a['xe']}' không có trong danh sách xe hiện có - gõ/chọn lại "
                "đúng 1 biển số đã có trong hệ thống (ô Biển số xe cho gõ tự do để tìm, "
                "nhưng phải khớp 1 biển số đã có, không tự thêm biển số mới ở đây).",
            )
            return
        so_luong_text = self.txt_so_luong.text().strip()
        if not so_luong_text:
            QMessageBox.information(self, "Thiếu số lượng", "Nhập số lít cần cấp.")
            return
        tong_lit, tong_phieu = parse_so_luong(so_luong_text)
        if tong_lit is None:
            QMessageBox.warning(self, "Số lượng không đúng định dạng", _GHI_CHU_SO_LUONG)
            return
        if tong_lit <= 0:
            QMessageBox.information(self, "Số lượng không hợp lệ", "Số lượng phải lớn hơn 0.")
            return

        so_phieu_text = self.txt_so_phieu.text().strip()
        so_phieu_list = parse_so_phieu(so_phieu_text)
        if so_phieu_list is None:
            QMessageBox.warning(self, "Số phiếu không đúng định dạng", _GHI_CHU_SO_PHIEU)
            return
        if so_phieu_text and len(so_phieu_list) != tong_phieu:
            QMessageBox.warning(
                self, "Số phiếu không khớp Số lượng",
                f"Số lượng \"{so_luong_text}\" ứng với {tong_phieu} phiếu, nhưng Số phiếu "
                f"đang nhập {len(so_phieu_list)} số. Nhập đúng {tong_phieu} số, vd liệt kê "
                f"bằng dấu phẩy hoặc khoảng (xem gợi ý ở ô Số phiếu).",
            )
            return

        ngay_cap = self.date_edit.date().toPython()
        tu = _parse_ngay(a.get("tu_ngay", ""))
        den = _parse_ngay(a.get("den_ngay", ""))
        if tu and ngay_cap < tu:
            QMessageBox.warning(
                self, "Ngày cấp không hợp lệ",
                f"Ngày cấp ({ngay_cap.strftime('%d/%m/%Y')}) trước ngày khóa "
                f"'{a['ma_khoa']}' bắt đầu học ({a['tu_ngay']}).",
            )
            return
        if den and ngay_cap > den:
            QMessageBox.warning(
                self, "Ngày cấp không hợp lệ",
                f"Ngày cấp ({ngay_cap.strftime('%d/%m/%Y')}) sau ngày khóa "
                f"'{a['ma_khoa']}' kết thúc học ({a['den_ngay']}).",
            )
            return

        old_lit = 0
        if self._editing_record_id:
            old_record = next((r for r in self._history_records if r["id"] == self._editing_record_id), None)
            old_lit = (old_record.get("so_luong") or 0) if old_record else 0

        if not self._confirm_vuot_dinh_muc(a, self._current_allowance, tong_lit, old_lit):
            return

        phan_loai_so = self._loai_so_dang_chon()
        fields = {
            "giao_vien": a["giao_vien"], "ma_khoa": a["ma_khoa"], "lop": a["lop"], "xe": a["xe"],
            "ngay_cap": ngay_cap.strftime("%d/%m/%Y"),
            "so_phieu": self.txt_so_phieu.text().strip(),
            "mat_hang": self._nhien_lieu_dang_chon(),
            "so_luong": tong_lit, "so_luong_text": so_luong_text, "so_phieu_count": tong_phieu,
            "ghi_chu": self.txt_ghi_chu.text().strip(),
            "phan_loai_so": phan_loai_so,
        }
        is_new = self._editing_record_id is None
        if self._editing_record_id:
            cap_xang_store.update_record(self._editing_record_id, fields)
        else:
            cap_xang_store.add_record(fields)
        self._reload_allowance_and_history()
        self.du_lieu_da_doi.emit()
        msg = (
            f"✓ Đã cấp {tong_phieu} phiếu ({_fmt_so(tong_lit)} lít) lúc {datetime.now().strftime('%H:%M')}"
            if is_new else "✓ Đã lưu thay đổi."
        )
        self._flash_submit_status(msg)

    def _flash_submit_status(self, text):
        """Hiện ngắn 1 dòng xác nhận đã lưu cạnh nút Cấp xăng rồi tự ẩn - để
        người dùng biết chắc đã lưu mà không cần hộp thoại chặn thao tác tiếp."""
        self.lbl_submit_status.setText(text)
        QTimer.singleShot(4000, lambda: self.lbl_submit_status.setText(""))

    def _on_history_row_clicked(self, row, _col):
        # Lấy phiếu theo ID gắn ở ô đầu dòng - KHÔNG theo số thứ tự dòng (bảng
        # sắp xếp/lọc được nên dòng thứ N không còn là phiếu thứ N).
        item = self.tbl_history.item(row, 0)
        rid = item.data(Qt.ItemDataRole.UserRole) if item else None
        record = next((r for r in self._history_records if r.get("id") == rid), None)
        if record is None:
            return
        self._select_history_record_xe(record)
        self._load_record_into_form(record)

    def _select_history_record_xe(self, record):
        """Lịch sử giờ liệt kê phiếu của MỌI xe (xem _render_history) - bấm
        vào 1 dòng dùng xe KHÁC xe đang chọn trên ô Biển số xe thì phải đổi
        luôn ô đó sang đúng xe của phiếu này rồi giải quyết lại (Định mức/
        cảnh báo override) - nếu không, lúc bấm "Lưu thay đổi" sẽ ghi NHẦM
        phiếu này sang xe đang chọn trước đó (xem _on_submit dùng xe của
        self._current_assignment)."""
        xe = record.get("xe", "")
        if attach_files.normalize_plate(xe) == attach_files.normalize_plate(self.cbo_xe.currentText()):
            return
        idx = self.cbo_xe.findText(xe)
        if idx >= 0:
            self.cbo_xe.setCurrentIndex(idx)
        else:
            # Biển số của phiếu cũ không còn trong danh sách hiện có (hiếm -
            # vd gõ sai/xe đã thanh lý) - vẫn gán thẳng chữ để sửa/xóa được.
            self.cbo_xe.blockSignals(True)
            self.cbo_xe.setEditText(xe)
            self.cbo_xe.blockSignals(False)
        self._on_selector_changed("xe")

    def _load_record_into_form(self, record):
        self._editing_record_id = record["id"]
        ngay = _parse_ngay(record.get("ngay_cap", ""))
        self.date_edit.setDate(QDate(ngay.year, ngay.month, ngay.day) if ngay else QDate.currentDate())
        self.txt_so_luong.setText(record.get("so_luong_text") or _fmt_so(record.get("so_luong")))
        # Phiếu cũ ghi Loại sổ kiểu khác (vd "Xăng 30 lít", "0.05S - 50 lít")
        # -> quy về đúng nút "30 lít"/"50 lít" nếu có, không thì giữ nguyên chữ
        # cũ thành 1 nút riêng (xem _on_nhien_lieu_changed).
        phan_loai_so = (record.get("phan_loai_so") or "").strip()
        nhien_lieu = _nhien_lieu_tu_phieu(record.get("mat_hang"), phan_loai_so)
        m = _SO_LIT_RE.search(phan_loai_so)
        if m and f"{m.group(1)} lít" in LOAI_SO_THEO_NHIEN_LIEU[nhien_lieu]:
            phan_loai_so = f"{m.group(1)} lít"
        self._chon_nhien_lieu(nhien_lieu, phan_loai_so or None)
        self.txt_so_phieu.setText(record.get("so_phieu", ""))
        self.txt_ghi_chu.setText(record.get("ghi_chu", ""))
        self.btn_submit.setText("Lưu thay đổi")
        self.btn_cancel_edit.setVisible(True)
        self.btn_delete_record.setVisible(True)

    def _cancel_edit(self):
        self._editing_record_id = None
        self.date_edit.setDate(QDate.currentDate())
        self.txt_so_luong.clear()
        self.txt_so_phieu.clear()
        self.txt_ghi_chu.clear()
        # Giữ nguyên Nhiên liệu đang chọn (thường cấp liền nhiều phiếu cùng
        # loại), chỉ đưa Loại sổ về sổ đầu tiên của nhiên liệu đó.
        self._on_nhien_lieu_changed(self._nhien_lieu_dang_chon())
        self.btn_submit.setText("Cấp xăng")
        self.btn_cancel_edit.setVisible(False)
        self.btn_delete_record.setVisible(False)
        # Đưa con trỏ sẵn vào ô Số lượng - đúng ô cần gõ tiếp theo trong luồng
        # thao tác nhanh (chọn xong giáo viên/khóa/xe -> gõ số lượng -> Enter),
        # khỏi phải bấm chuột vào ô mỗi lần cấp. HOÃN LẠI (singleShot 0) chứ
        # không setFocus() ngay: _cancel_edit() này chạy TRONG LÚC
        # _on_selector_changed đang xử lý (vd người dùng vừa gõ xong tên giáo
        # viên, ô đó đang có focus) - setFocus() ngay lập tức làm ô giáo viên
        # mất focus, phát editingFinished NGAY, gọi đệ quy lại
        # _on_selector_changed trong khi vòng gọi ngoài chưa chạy xong, làm
        # self._current_assignment bị set về None giữa chừng -> crash ở
        # _render_history ngay sau đó (đã gặp lúc kiểm tra).
        QTimer.singleShot(0, self.txt_so_luong.setFocus)

    def _on_delete_current(self):
        if not self._editing_record_id:
            return
        confirm = QMessageBox.question(self, "Xác nhận", "Xóa phiếu cấp xăng này?")
        if confirm != QMessageBox.StandardButton.Yes:
            return
        cap_xang_store.delete_record(self._editing_record_id)
        self._reload_allowance_and_history()
        self.du_lieu_da_doi.emit()

    # ---------------- lịch sử ----------------
    def _render_history(self):
        """Lịch sử hiện TOÀN BỘ phiếu của (giáo viên, khóa học) đang chọn -
        KHÔNG lọc theo biển số xe nữa (khác hành vi cũ) - để quản lý dễ theo
        dõi khi giáo viên tạm mượn xe khác (vd xe quen hỏng vài bữa): mọi
        phiếu của đúng giáo viên/khóa này đều nằm chung 1 danh sách, không bị
        tách rời theo từng xe. Cột "Biển số" cho biết từng phiếu dùng xe
        nào."""
        a = self._current_assignment
        gv_norm = attach_files.normalize_name(a["giao_vien"])
        all_records = cap_xang_store.load()["records"]
        records = [
            r for r in all_records
            if r.get("ma_khoa", "") == a["ma_khoa"]
            and attach_files.normalize_name(r.get("giao_vien", "")) == gv_norm
        ]
        records.sort(key=lambda r: _parse_ngay(r.get("ngay_cap", "")) or date.min)
        self._history_records = records

        self.tbl_history.setSortingEnabled(False)
        self.tbl_history.setRowCount(len(records))
        for row_idx, r in enumerate(records):
            so_luong_display = r.get("so_luong_text") or _fmt_so(r.get("so_luong"))
            values = [
                (r.get("ngay_cap", ""), date_sort_key(r.get("ngay_cap", ""))),
                (r.get("xe", ""), None), (r.get("so_phieu", ""), None), (r.get("mat_hang", ""), None),
                (so_luong_display, num_sort_key(r.get("so_luong"))),
                (r.get("phan_loai_so", ""), None), (r.get("ghi_chu", ""), None),
            ]
            for c, (val, key) in enumerate(values):
                item = SortItem(val)
                item.setFlags(item.flags() & ~Qt.ItemIsEditable)
                if key is not None:
                    item.setData(SORT_ROLE, key)
                if c == 0:
                    item.setData(Qt.ItemDataRole.UserRole, r["id"])
                self.tbl_history.setItem(row_idx, c, item)
        self.tbl_history.setSortingEnabled(True)
        self.history_filter.apply()  # -> _update_history_total
        self.btn_export.setEnabled(bool(records))

    def _update_history_total(self):
        records = getattr(self, "_history_records", [])
        if not records:
            self.lbl_history_total.setText("Chưa có lần cấp nào cho giáo viên/khóa học này.")
            return
        by_id = {r.get("id"): r for r in records}
        shown = []
        for row in self.history_filter.visible_rows():
            item = self.tbl_history.item(row, 0)
            rec = by_id.get(item.data(Qt.ItemDataRole.UserRole)) if item else None
            if rec is not None:
                shown.append(rec)
        tong = sum(r.get("so_luong") or 0 for r in shown)
        text = f"Tổng: {_fmt_so(tong)} lít ({len(shown)} dòng)."
        if self.history_filter.is_active():
            text = f"Tổng các dòng đang hiện (đang lọc {len(shown)}/{len(records)} dòng): {_fmt_so(tong)} lít."
        self.lbl_history_total.setText(text)

    # ---------------- xuất Excel ----------------
    def _on_export(self):
        if not self._current_assignment or not self._history_records:
            QMessageBox.information(self, "Không có dữ liệu", "Chưa có phiếu nào để xuất cho lựa chọn hiện tại.")
            return
        a = self._current_assignment
        safe_name = re.sub(r"[^\w]+", "_", a["giao_vien"], flags=re.UNICODE).strip("_")
        default_name = f"CapXang_{safe_name}_{a['ma_khoa']}_{datetime.now().strftime('%Y%m%d_%H%M')}.xlsx"
        path = ask_report_path(self, "Xuất Excel", default_name)
        if not path:
            return

        rows = []
        for r in self._history_records:
            so_luong_display = r.get("so_luong_text") or _fmt_so(r.get("so_luong"))
            rows.append([
                _parse_ngay(r.get("ngay_cap", "")) or r.get("ngay_cap", ""), r.get("xe", ""),
                r.get("so_phieu", ""), r.get("mat_hang", ""), so_luong_display,
                r.get("phan_loai_so", ""), r.get("ghi_chu", ""),
            ])
        vuot = _vuot(self._current_allowance)
        try:
            report = ReportWorkbook()
            report.add_sheet("Lich su cap xang", HISTORY_COLUMNS, rows, highlight=[vuot] * len(rows))
            report.save(path)
        except Exception as exc:
            QMessageBox.warning(self, "Không xuất được", str(exc))
            return
        show_export_done(self, f"Đã xuất {len(rows)} dòng ra:\n{path}\n\n{GHI_CHU_TO_DO}", path)
