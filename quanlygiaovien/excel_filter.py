"""(Chép từ quanlycapxang/excel_filter.py - 2 app build riêng nên mỗi app giữ
1 bản; sửa ở đây thì cân nhắc sửa cả bản bên kia.)

Bộ lọc cột KIỂU EXCEL cho QTableWidget: mỗi tiêu đề cột có nút ▼ - bấm
vào mở bảng chọn: sắp xếp tăng/giảm, ô tìm, danh sách giá trị có ô tick
(bỏ tick = ẩn các dòng có giá trị đó), "Xóa lọc cột này". Cột đang lọc thì
nút ▼ tô xanh. Bấm vào chỗ khác trên tiêu đề vẫn sắp xếp như cũ.

Dùng (QTableWidget - xem RecordFilter cho cây/bảng tự dựng từ dữ liệu):
    filt = TableFilter(table)           # gọi TRƯỚC khi chỉnh header của bảng
    ...đổ dữ liệu vào bảng...
    filt.apply()                        # sau mỗi lần đổ lại dữ liệu
    filt.changed.connect(cap_nhat_tong) # lọc đổi -> tính lại tổng dòng đang hiện

Lọc lưu theo GIÁ TRỊ BỊ BỎ TICK (không phải giá trị được chọn) - đổ lại dữ
liệu có giá trị mới (vd vừa sửa định mức) thì dòng đó vẫn hiện, không tự
nhiên biến mất.

Ô dùng SortItem (hoặc đặt SORT_ROLE) để cột số/ngày sắp đúng theo giá trị
thay vì theo chữ ("9" > "10")."""
from PySide6.QtCore import QObject, QPoint, QRect, Qt, Signal
from PySide6.QtGui import QColor, QPainter, QPolygon
from PySide6.QtWidgets import (
    QFrame,
    QHBoxLayout,
    QHeaderView,
    QLineEdit,
    QListWidget,
    QListWidgetItem,
    QPushButton,
    QStyle,
    QStyleOptionHeader,
    QTableWidgetItem,
    QVBoxLayout,
)

import attach_files

SORT_ROLE = Qt.UserRole + 1
_EMPTY_LABEL = "(Trống)"
_ALL_LABEL = "(Chọn tất cả)"
_BTN_W = 16
_MAU_NUT = QColor("#5b6372")
_MAU_NUT_LOC = QColor("#1a73e8")


class SortItem(QTableWidgetItem):
    """Ô sắp theo giá trị đặt ở SORT_ROLE (số/ngày "yyyymmdd"...) nếu có,
    không thì theo chữ hiển thị."""

    def __lt__(self, other):
        a, b = self.data(SORT_ROLE), other.data(SORT_ROLE)
        if a is None or b is None or type(a) is not type(b):
            # KHÔNG gọi super().__lt__: PySide chuyển nó về operator< ảo của
            # C++, mà operator< lại gọi ngược __lt__ này -> đệ quy vô hạn.
            return attach_files.normalize_name(self.text()) < attach_files.normalize_name(other.text())
        return a < b


def date_sort_key(text):
    """Khóa sắp cho chữ ngày dd/mm/yyyy (hoặc d/m/yy) -> "yyyymmdd"; không
    đọc được -> "" (xếp đầu khi tăng dần)."""
    from datetime import datetime
    t = (text or "").strip()
    for fmt in ("%d/%m/%Y", "%d/%m/%y"):
        try:
            return datetime.strptime(t, fmt).strftime("%Y%m%d")
        except ValueError:
            continue
    return ""


def num_sort_key(value):
    """Khóa sắp cho số (None/"—" -> âm vô cùng, xếp đầu khi tăng dần)."""
    try:
        return float(value)
    except (TypeError, ValueError):
        return float("-inf")


def raw_sort_key(value):
    """Khóa sắp cho giá trị ô đọc từ Excel (số/ngày/chữ): số -> float, ngày
    -> "yyyymmddHHMMSS", chữ dạng ngày dd/mm/yyyy -> "yyyymmdd", còn lại None
    (sắp theo chữ hiển thị)."""
    from datetime import date, datetime
    if isinstance(value, bool):
        return None
    if isinstance(value, (int, float)):
        return float(value)
    if isinstance(value, datetime):
        return value.strftime("%Y%m%d%H%M%S")
    if isinstance(value, date):
        return value.strftime("%Y%m%d") + "000000"
    if isinstance(value, str):
        d = date_sort_key(value)
        if d:
            return d + "000000"
    return None


def _value_sort_key(text):
    """Sắp danh sách giá trị trong bảng chọn: số theo số, chữ theo chữ (bỏ
    dấu), số đứng trước chữ, "(Trống)" cuối cùng."""
    if text == "":
        return (2, 0, "")
    try:
        return (0, float(text.replace(",", ".")), "")
    except ValueError:
        return (1, 0, attach_files.normalize_name(text))


class FilterHeaderView(QHeaderView):
    filter_clicked = Signal(int)  # logical index của cột vừa bấm nút ▼

    def __init__(self, parent=None):
        super().__init__(Qt.Horizontal, parent)
        self.setSectionsClickable(True)
        self.setHighlightSections(False)
        # Tự vẽ mũi tên sắp xếp cạnh nút ▼ (mũi tên mặc định của style cũng
        # nằm sát mép phải, đè lên nút).
        self.setSortIndicatorShown(False)
        self._active = set()
        self._sort_col, self._sort_order = -1, Qt.AscendingOrder
        self.sortIndicatorChanged.connect(self._on_sort_changed)

    def _on_sort_changed(self, col, order):
        self._sort_col, self._sort_order = col, order
        self.viewport().update()

    def set_active(self, cols):
        self._active = set(cols)
        self.viewport().update()

    @staticmethod
    def _btn_rect(rect):
        return QRect(rect.right() - _BTN_W - 2, rect.center().y() - 7, _BTN_W, 14)

    def sectionSizeFromContents(self, logical_index):
        size = super().sectionSizeFromContents(logical_index)
        size.setWidth(size.width() + _BTN_W + 14)  # chỗ cho nút ▼ + mũi tên sắp xếp
        return size

    def paintSection(self, painter, rect, logical_index):
        # Vẽ nền ô tiêu đề trên CẢ ô, nhưng chữ chỉ căn giữa trong phần BÊN
        # TRÁI vùng nút ▼ + mũi tên sắp xếp - trước đây chữ căn giữa cả ô nên
        # cột hẹp (vd "Số HV") bị nút/mũi tên đè lên chữ.
        painter.save()
        opt = QStyleOptionHeader()
        self.initStyleOptionForIndex(opt, logical_index)
        opt.rect = rect
        style = self.style()
        style.drawControl(QStyle.ControlElement.CE_HeaderSection, opt, painter, self)
        opt.rect = rect.adjusted(0, 0, -(_BTN_W + 14), 0)
        style.drawControl(QStyle.ControlElement.CE_HeaderLabel, opt, painter, self)
        painter.restore()
        btn = self._btn_rect(rect)
        active = logical_index in self._active
        painter.save()
        painter.setRenderHint(QPainter.Antialiasing)
        color = _MAU_NUT_LOC if active else _MAU_NUT
        if active:
            painter.setPen(Qt.NoPen)
            painter.setBrush(QColor("#d2e3fc"))
            painter.drawRoundedRect(btn, 3, 3)
        painter.setPen(Qt.NoPen)
        painter.setBrush(color)
        cx, cy = btn.center().x(), btn.center().y()
        painter.drawPolygon(QPolygon([QPoint(cx - 4, cy - 2), QPoint(cx + 4, cy - 2), QPoint(cx, cy + 3)]))
        if logical_index == self._sort_col:
            ax = btn.left() - 8
            if self._sort_order == Qt.AscendingOrder:
                tri = [QPoint(ax - 3, cy + 2), QPoint(ax + 3, cy + 2), QPoint(ax, cy - 2)]
            else:
                tri = [QPoint(ax - 3, cy - 2), QPoint(ax + 3, cy - 2), QPoint(ax, cy + 2)]
            painter.setBrush(_MAU_NUT)
            painter.drawPolygon(QPolygon(tri))
        painter.restore()

    def _hit_button(self, pos):
        idx = self.logicalIndexAt(pos)
        if idx < 0:
            return -1
        rect = QRect(self.sectionViewportPosition(idx), 0, self.sectionSize(idx), self.height())
        # Chừa ~5px sát mép phải ô cho việc KÉO đổi độ rộng cột (ui_sizes.py) -
        # trước đây vùng bấm nút ▼ lấn ra tận mép nên không kéo cột được.
        if pos.x() > rect.right() - 5:
            return -1
        return idx if self._btn_rect(rect).adjusted(-3, -4, 3, 4).contains(pos) else -1

    def mousePressEvent(self, event):
        idx = self._hit_button(event.position().toPoint())
        if idx >= 0:
            self.filter_clicked.emit(idx)
            event.accept()
            return
        super().mousePressEvent(event)

    def mouseReleaseEvent(self, event):
        if self._hit_button(event.position().toPoint()) >= 0:
            event.accept()  # không để nhả chuột trên nút ▼ kích hoạt sắp xếp
            return
        super().mouseReleaseEvent(event)


class _FilterPopup(QFrame):
    def __init__(self, owner, col, values, excluded, parent):
        super().__init__(parent, Qt.Popup)
        self.setFrameShape(QFrame.StyledPanel)
        self._tf, self._col = owner, col
        v = QVBoxLayout(self)
        v.setContentsMargins(8, 8, 8, 8)

        for text, order in (("Sắp xếp tăng dần (A → Z, nhỏ → lớn)", Qt.AscendingOrder),
                            ("Sắp xếp giảm dần (Z → A, lớn → nhỏ)", Qt.DescendingOrder)):
            b = QPushButton(text)
            b.setFlat(True)
            b.setStyleSheet("text-align: left; padding: 4px;")
            b.clicked.connect(lambda _=False, o=order: self._sort(o))
            v.addWidget(b)
        self.btn_clear = QPushButton("Xóa lọc cột này")
        self.btn_clear.setFlat(True)
        self.btn_clear.setStyleSheet("text-align: left; padding: 4px;")
        self.btn_clear.setEnabled(bool(excluded))
        self.btn_clear.clicked.connect(self._clear)
        v.addWidget(self.btn_clear)

        self.txt_search = QLineEdit()
        self.txt_search.setPlaceholderText("Tìm...")
        self.txt_search.setClearButtonEnabled(True)
        self.txt_search.textChanged.connect(self._on_search)
        v.addWidget(self.txt_search)

        self.lst = QListWidget()
        self.lst.setMinimumSize(260, 240)
        self._all_item = QListWidgetItem(_ALL_LABEL)
        self._all_item.setFlags(self._all_item.flags() | Qt.ItemIsUserCheckable)
        self.lst.addItem(self._all_item)
        for val in sorted(values, key=_value_sort_key):
            it = QListWidgetItem(val if val != "" else _EMPTY_LABEL)
            it.setData(Qt.UserRole, val)
            it.setFlags(it.flags() | Qt.ItemIsUserCheckable)
            it.setCheckState(Qt.Unchecked if val in excluded else Qt.Checked)
            self.lst.addItem(it)
        self._sync_all_box()
        self.lst.itemChanged.connect(self._on_item_changed)
        v.addWidget(self.lst, 1)

        row = QHBoxLayout()
        row.addStretch(1)
        ok = QPushButton("OK")
        ok.setDefault(True)
        ok.clicked.connect(self._ok)
        row.addWidget(ok)
        cancel = QPushButton("Hủy")
        cancel.clicked.connect(self.close)
        row.addWidget(cancel)
        v.addLayout(row)

    def _value_items(self):
        return [self.lst.item(i) for i in range(1, self.lst.count())]

    def _visible_value_items(self):
        return [it for it in self._value_items() if not it.isHidden()]

    def _sync_all_box(self):
        items = self._visible_value_items()
        checked = sum(1 for it in items if it.checkState() == Qt.Checked)
        self.lst.blockSignals(True)
        if items and checked == len(items):
            self._all_item.setCheckState(Qt.Checked)
        elif checked == 0:
            self._all_item.setCheckState(Qt.Unchecked)
        else:
            self._all_item.setCheckState(Qt.PartiallyChecked)
        self.lst.blockSignals(False)

    def _on_item_changed(self, item):
        if item is self._all_item:
            state = Qt.Unchecked if item.checkState() == Qt.Unchecked else Qt.Checked
            self.lst.blockSignals(True)
            for it in self._visible_value_items():
                it.setCheckState(state)
            self.lst.blockSignals(False)
        self._sync_all_box()

    def _on_search(self, text):
        needle = attach_files.normalize_name(text.strip())
        for it in self._value_items():
            it.setHidden(bool(needle) and needle not in attach_files.normalize_name(it.text()))
        self._sync_all_box()

    def _ok(self):
        # Đang gõ tìm: như Excel - chỉ giữ các giá trị KHỚP + đang tick.
        searching = bool(self.txt_search.text().strip())
        excluded = {
            it.data(Qt.UserRole) for it in self._value_items()
            if it.checkState() != Qt.Checked or (searching and it.isHidden())
        }
        self._tf.set_excluded(self._col, excluded)
        self.close()

    def _clear(self):
        self._tf.set_excluded(self._col, set())
        self.close()

    def _sort(self, order):
        self._tf.sort_column(self._col, order)
        self.close()


class _FilterBase(QObject):
    """Phần chung: trạng thái lọc từng cột + mở bảng chọn từ nút ▼. Lớp con
    cho biết lấy giá trị cột ở đâu (_texts_for) và áp lọc/sắp xếp thế nào."""

    changed = Signal()  # lọc vừa đổi

    def __init__(self, header, parent):
        super().__init__(parent)
        self._excluded = {}  # col -> set(text bị bỏ tick)
        self.header = header
        header.filter_clicked.connect(self._open_popup)

    def _texts_for(self, col):
        """Mọi giá trị (chữ hiển thị) của cột `col` ở các dòng đang qua được
        lọc của CÁC CỘT KHÁC (như Excel - không tính lọc của chính cột này)."""
        raise NotImplementedError

    def sort_column(self, col, order):
        raise NotImplementedError

    def _passes(self, text_of, skip_col=None):
        for col, ex in self._excluded.items():
            if col != skip_col and ex and text_of(col) in ex:
                return False
        return True

    def _open_popup(self, col):
        values = self._texts_for(col)
        excluded = self._excluded.get(col, set())
        popup = _FilterPopup(self, col, values, excluded, self.header)
        popup.adjustSize()
        x = self.header.sectionViewportPosition(col) + self.header.sectionSize(col) - popup.width()
        popup.move(self.header.mapToGlobal(QPoint(max(x, 0), self.header.height())))
        popup.show()
        popup.txt_search.setFocus()

    def set_excluded(self, col, excluded):
        if excluded:
            self._excluded[col] = set(excluded)
        else:
            self._excluded.pop(col, None)
        self.apply()

    def clear_all(self):
        self._excluded.clear()
        self.apply()

    def is_active(self):
        return any(self._excluded.values())

    def active_columns(self):
        return sorted(c for c, ex in self._excluded.items() if ex)

    def apply(self):
        self.header.set_active(self.active_columns())
        self.changed.emit()


class TableFilter(_FilterBase):
    """Lọc + sắp xếp cho QTableWidget: ẩn dòng (setRowHidden) không qua lọc.

    extra_predicate(row) -> bool (tùy chọn): điều kiện lọc riêng của tab, vd
    ô "Tìm" sẵn có - kết hợp (VÀ) với lọc cột."""

    def __init__(self, table):
        self.table = table
        header = FilterHeaderView(table)
        table.setHorizontalHeader(header)
        super().__init__(header, table)
        self.extra_predicate = None

    def _text(self, row, col):
        item = self.table.item(row, col)
        return item.text().strip() if item else ""

    def _row_passes(self, row, skip_col=None):
        return self._passes(lambda c: self._text(row, c), skip_col)

    def _texts_for(self, col):
        return {
            self._text(r, col) for r in range(self.table.rowCount())
            if self._row_passes(r, skip_col=col)
        }

    def sort_column(self, col, order):
        self.table.sortItems(col, order)

    def apply(self):
        """Ẩn/hiện dòng theo lọc hiện tại - gọi lại sau MỖI lần đổ lại dữ liệu."""
        extra = self.extra_predicate
        for r in range(self.table.rowCount()):
            ok = self._row_passes(r) and (extra is None or extra(r))
            self.table.setRowHidden(r, not ok)
        super().apply()

    def visible_rows(self):
        return [r for r in range(self.table.rowCount()) if not self.table.isRowHidden(r)]


class RecordFilter(_FilterBase):
    """Lọc kiểu Excel cho bảng TỰ DỰNG từ danh sách bản ghi (vd QTreeWidget
    có nhóm ở tab TỔNG HỢP CẤP XĂNG) - lọc ngay trên DỮ LIỆU trước khi vẽ:

        f = RecordFilter(tree, text_of=lambda rec, col: ..., records=lambda: ...,
                         on_sort=lambda col, order: ...)
        f.changed.connect(ve_lai)              # lọc đổi -> tự vẽ lại
        hien = f.filter_records(ban_ghi)       # lúc vẽ
    """

    def __init__(self, view, text_of, records, on_sort):
        header = FilterHeaderView(view)
        view.setHeader(header)
        super().__init__(header, view)
        self._text_of, self._records, self._on_sort = text_of, records, on_sort

    def _texts_for(self, col):
        return {
            (self._text_of(rec, col) or "").strip() for rec in self._records()
            if self._passes(lambda c: (self._text_of(rec, c) or "").strip(), skip_col=col)
        }

    def filter_records(self, records):
        return [
            rec for rec in records
            if self._passes(lambda c: (self._text_of(rec, c) or "").strip())
        ]

    def sort_column(self, col, order):
        self._on_sort(col, order)
