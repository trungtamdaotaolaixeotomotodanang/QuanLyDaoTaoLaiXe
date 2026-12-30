"""Cho người dùng KÉO đổi kích thước mọi bảng/danh sách trong app và NHỚ lại
cho các lần mở sau (QSettings - registry Windows, riêng từng máy):

- Độ rộng cột: kéo mép tiêu đề cột (cả các cột đang tự co theo nội dung -
  bấm vào mép cột là chuyển sang cho kéo). Bấm đúp mép cột = vừa khít nội
  dung. Chuột phải tiêu đề -> "Đặt lại độ rộng cột mặc định" (bảng nào đã có
  menu chuột phải riêng thì bấm đúp dải kéo chiều cao bên dưới để đặt lại).
- Chiều cao bảng: kéo dải mỏng ở MÉP DƯỚI bảng (con trỏ đổi thành mũi tên
  lên/xuống) - kéo to tối đa tới khi hiện ĐỦ mọi dòng. Bấm đúp dải đó = về chiều cao mặc định (và độ rộng cột mặc
  định). Bảng nằm trong khung chia (QSplitter) thì kéo thanh chia - vị trí
  thanh chia cũng được nhớ.

- Số dòng hiện: ô "Hiện [..] dòng" ngay dưới mỗi bảng. "Tự động" = giãn theo
  khung như cũ nhưng tối thiểu _AUTO_ROWS dòng; chọn số = bảng cao đúng bấy
  nhiêu dòng, còn lại cuộn trong bảng. Trang (tab) không đủ chỗ thì được bọc
  thanh cuộn (_wrap_page); hộp thoại thì tự cao thêm, tối đa bằng màn hình.

Không phải sửa từng tab: install(app, ten_app) gắn 1 bộ lọc sự kiện cho cả
app, tự áp dụng cho mọi bảng/danh sách/thanh chia lúc chúng hiện ra lần đầu
(kể cả trong hộp thoại). Mỗi bảng được nhận diện theo VỊ TRÍ trong cửa sổ
(lớp cửa sổ + chuỗi widget cha) nên lần mở sau vẫn đúng bảng đó.

File này giống hệt nhau ở quanlycapxang/ và quanlygiaovien/ - sửa thì sửa cả 2.
"""
import json
import re

from PySide6.QtCore import QByteArray, QEvent, QObject, QSettings, Qt, QTimer
from PySide6.QtGui import QColor, QPainter
from PySide6.QtWidgets import (
    QAbstractItemView,
    QBoxLayout,
    QCalendarWidget,
    QComboBox,
    QDialog,
    QFileDialog,
    QFrame,
    QHBoxLayout,
    QHeaderView,
    QLabel,
    QMenu,
    QScrollArea,
    QSizePolicy,
    QSplitter,
    QTableView,
    QTabWidget,
    QTreeView,
    QVBoxLayout,
    QWidget,
)

_GROUP = "ui_sizes"
_PROP = "_ui_sizes_done"
_NAME = "_ui_sizes_name"
_MIN_H = 60
_GRIP_H = 6
_AUTO_ROWS = 5
_ROW_CHOICES = (3, 5, 8, 10, 15, 20, 25, 30, 40, 50, 100)
_QWIDGETSIZE_MAX = 16777215

_settings_name = "App"


def _settings():
    return QSettings(_settings_name, _settings_name)


def _load(key):
    raw = _settings().value(f"{_GROUP}/{key}", "")
    try:
        return json.loads(raw) if raw else {}
    except (TypeError, ValueError):
        return {}


def _save(key, data):
    s = _settings()
    if data:
        s.setValue(f"{_GROUP}/{key}", json.dumps(data, ensure_ascii=False))
    else:
        s.remove(f"{_GROUP}/{key}")


class _TableBox(QWidget):
    """Khung bọc bảng + hàng chọn số dòng, khi bảng nằm thẳng trong QSplitter..."""


class _PageScroll(QScrollArea):
    """Thanh cuộn bọc nội dung 1 trang (tab) - xem _wrap_page."""


class _PageBody(QWidget):
    pass


def _freeze_names(parent):
    """Nhớ tên các con của `parent` TRƯỚC khi chuyển chúng vào khung bọc - khóa
    lưu kích thước không đổi, dữ liệu đã lưu từ bản trước vẫn dùng được."""
    for c in parent.children():
        if isinstance(c, QWidget):
            c.setProperty(_NAME, _widget_name(c, parent))


def _widget_name(w, parent):
    return w.property(_NAME) or _raw_name(w, parent)


def _widget_key(w):
    """Khóa ổn định theo vị trí widget trong cửa sổ: Lớp cửa sổ > ... > LớpN.
    Các khung bọc do chính file này thêm vào thì bỏ qua."""
    parts = []
    while w is not None:
        parent = w.parentWidget()
        if not (isinstance(w, (_TableBox, _PageScroll, _PageBody)) or isinstance(parent, _PageScroll)):
            parts.append(_widget_name(w, parent))
        w = parent
    key = ".".join(reversed(parts))
    return re.sub(r"[^\w.]", "_", key)


def _raw_name(w, parent):
    name = w.objectName()
    if not name or name.startswith("qt_"):
        cls = type(w).__name__
        if parent is None:
            name = cls
        else:
            same = [c for c in parent.children() if type(c) is type(w)]
            name = f"{cls}{same.index(w) if w in same else 0}"
    return name


def _excluded(w):
    """Danh sách xổ xuống của combobox, popup lọc cột, lịch chọn ngày... thì bỏ qua."""
    if w.window().windowFlags() & Qt.Popup == Qt.Popup:
        return True
    p = w.parentWidget()
    while p is not None:
        if isinstance(p, (QComboBox, QCalendarWidget, QFileDialog)):
            return True
        p = p.parentWidget()
    return False


def _in_splitter(w):
    p = w.parentWidget()
    while p is not None and p.parentWidget() is not None:
        if isinstance(p, QSplitter):
            return True
        p = p.parentWidget()
    return False


# ---------------- độ rộng cột ----------------
class _HeaderSizer(QObject):
    def __init__(self, view, header, key, owner):
        super().__init__(view)
        self.view, self.header, self.key, self.owner = view, header, key, owner
        self._dragging = False
        self._applying = False
        self._pending = False
        header.viewport().installEventFilter(self)
        header.viewport().setMouseTracking(True)
        header.sectionResized.connect(self._on_section_resized)
        model = view.model()
        if model is not None:
            for sig in (model.modelReset, model.columnsInserted, model.headerDataChanged,
                        model.rowsInserted, model.layoutChanged):
                sig.connect(self._schedule_apply)
        if header.contextMenuPolicy() in (Qt.DefaultContextMenu, Qt.NoContextMenu):
            header.setContextMenuPolicy(Qt.CustomContextMenu)
            header.customContextMenuRequested.connect(self._menu)
        self.apply()

    def _label(self, i):
        model = self.view.model()
        text = model.headerData(i, Qt.Horizontal) if model is not None else None
        text = str(text).strip() if text not in (None, "") else ""
        return text or f"#{i}"

    def _saved_cols(self):
        return self.owner.data().get("cols") or {}

    def apply(self):
        self._pending = False
        cols = self._saved_cols()
        if not cols or self._dragging:
            return
        self._applying = True
        try:
            n = self.header.count()
            for i in range(n):
                w = cols.get(self._label(i))
                if w is None or self.header.isSectionHidden(i):
                    continue
                if self.header.sectionResizeMode(i) != QHeaderView.Interactive:
                    if self.header.sectionResizeMode(i) == QHeaderView.Stretch:
                        self.header.setStretchLastSection(True)
                    self.header.setSectionResizeMode(i, QHeaderView.Interactive)
                if self.header.stretchLastSection() and i == n - 1:
                    continue  # cột cuối tự giãn hết phần còn lại
                if self.header.sectionSize(i) != w:
                    self.header.resizeSection(i, int(w))
        finally:
            self._applying = False

    def _schedule_apply(self, *args):
        if not self._pending and self._saved_cols():
            self._pending = True
            QTimer.singleShot(0, self.apply)

    def _on_section_resized(self, *args):
        # Code của tab tự co cột lại (resizeColumnsToContents) -> áp lại số đã lưu.
        if not self._dragging and not self._applying:
            self._schedule_apply()

    def _near_boundary(self, x):
        return self.header.logicalIndexAt(x - 5) != self.header.logicalIndexAt(x + 5)

    def _make_interactive(self):
        sizes = [self.header.sectionSize(i) for i in range(self.header.count())]
        had_stretch = False
        for i, size in enumerate(sizes):
            mode = self.header.sectionResizeMode(i)
            if mode != QHeaderView.Interactive:
                had_stretch |= mode == QHeaderView.Stretch
                self.header.setSectionResizeMode(i, QHeaderView.Interactive)
                if not self.header.isSectionHidden(i):
                    self.header.resizeSection(i, size)
        if had_stretch:
            self.header.setStretchLastSection(True)

    def _store(self):
        cols = dict(self._saved_cols())
        for i in range(self.header.count()):
            if not self.header.isSectionHidden(i):
                cols[self._label(i)] = self.header.sectionSize(i)
        self.owner.update(cols=cols)

    def eventFilter(self, obj, event):
        t = event.type()
        if t in (QEvent.MouseButtonPress, QEvent.MouseButtonDblClick) and event.button() == Qt.LeftButton:
            x = int(event.position().x())
            if self.header.orientation() == Qt.Horizontal and self._near_boundary(x):
                self._make_interactive()
                self._dragging = True
        elif t == QEvent.MouseMove and not event.buttons():
            # Cột đang tự co theo nội dung: Qt không tự hiện con trỏ kéo.
            x = int(event.position().x())
            if self.header.orientation() == Qt.Horizontal and self._near_boundary(x):
                obj.setCursor(Qt.SplitHCursor)
            else:
                obj.unsetCursor()
        elif t == QEvent.Leave:
            obj.unsetCursor()
        elif t == QEvent.MouseButtonRelease and self._dragging:
            self._dragging = False
            # Bấm đúp mép cột: Qt co cột sau sự kiện thả chuột - lưu sau 1 nhịp.
            QTimer.singleShot(0, self._store)
        return False

    def _menu(self, pos):
        menu = QMenu(self.header)
        act = menu.addAction("Đặt lại độ rộng cột mặc định")
        act.setEnabled(bool(self._saved_cols()))
        if menu.exec(self.header.mapToGlobal(pos)) == act:
            self.owner.update(cols=None)
            self.owner.reset_note()


# ---------------- chiều cao bảng ----------------
class _HeightGrip(QWidget):
    def __init__(self, view, owner):
        super().__init__(view)
        self.view, self.owner = view, owner
        self.setCursor(Qt.SizeVerCursor)
        self.setToolTip("Kéo lên/xuống để đổi chiều cao bảng (app tự nhớ cho lần sau).\n"
                        "Bấm đúp = về kích thước mặc định.")
        self.setMouseTracking(True)
        self._start = None
        self._hover = False
        view.installEventFilter(self)
        self._place()

    def _place(self):
        self.setGeometry(0, self.view.height() - _GRIP_H, self.view.width(), _GRIP_H)
        self.raise_()

    def eventFilter(self, obj, event):
        if event.type() in (QEvent.Resize, QEvent.Show):
            self._place()
        return False

    def paintEvent(self, event):
        if not self._hover and self._start is None:
            return
        p = QPainter(self)
        p.fillRect(self.rect(), QColor(37, 99, 235, 90))

    def enterEvent(self, event):
        self._hover = True
        self.update()

    def leaveEvent(self, event):
        self._hover = False
        self.update()

    def mousePressEvent(self, event):
        if event.button() == Qt.LeftButton:
            # Kéo to tối đa = vừa hiện đủ mọi dòng (tính 1 lần lúc bấm).
            cap = _content_height(self.view)
            if cap is not None:
                cap = max(cap, self.view.height(), _MIN_H)
            self._start = (event.globalPosition().y(), self.view.height(), cap)

    def mouseMoveEvent(self, event):
        if self._start is None:
            return
        y0, h0, cap = self._start
        h = max(_MIN_H, int(h0 + event.globalPosition().y() - y0))
        if cap is not None:
            h = min(h, cap)
        self.owner.set_height(h)

    def mouseReleaseEvent(self, event):
        if self._start is not None:
            self._start = None
            self.owner.update(h=self.view.height(), rows=None)
            self.owner.show_choice()
            self.update()

    def mouseDoubleClickEvent(self, event):
        self._start = None
        self.owner.reset()


def _content_height(view):
    """Chiều cao vừa đủ hiện MỌI dòng đang hiện của bảng/danh sách (cộng
    tiêu đề cột, thanh cuộn ngang, viền) - None nếu không tính được."""
    model = view.model()
    if model is None:
        return None
    n = model.rowCount()
    if isinstance(view, QTableView):
        rows = sum(view.rowHeight(r) for r in range(n) if not view.isRowHidden(r))
        header = view.horizontalHeader()
        rows += header.height() if header.isVisible() else 0
    elif isinstance(view, QTreeView):
        return None  # cây mở/đóng nhánh - không giới hạn
    else:
        rows = sum(view.sizeHintForRow(r) for r in range(n) if not view.isRowHidden(r))
        rows += 2 * getattr(view, "spacing", lambda: 0)() * n
    hbar = view.horizontalScrollBar()
    rows += hbar.sizeHint().height() if hbar.isVisible() else 0
    return rows + 2 * view.frameWidth() + 2


def _rows_height(view, n):
    """Chiều cao để hiện đúng n dòng (bảng ít dòng hơn thì chừa chỗ trống)."""
    if isinstance(view, QTableView):
        header, total = view.horizontalHeader(), view.model().rowCount() if view.model() else 0
        default = view.verticalHeader().defaultSectionSize()
        rows = []
        for r in range(total):
            if len(rows) == n:
                break
            if not view.isRowHidden(r):
                rows.append(view.rowHeight(r))
    else:
        header, rows = view.header(), []
        index = view.model().index(0, 0) if view.model() else None
        while index is not None and index.isValid() and len(rows) < n:
            rows.append(view.visualRect(index).height())
            index = view.indexBelow(index)
        default = rows[-1] if rows else view.fontMetrics().height() + 6
    h = sum(rows) + default * (n - len(rows))
    if not header.isHidden():
        h += max(header.height(), header.sizeHint().height())
    if view.horizontalScrollBar().maximum() > 0:
        h += view.horizontalScrollBar().sizeHint().height()
    return h + 2 * view.frameWidth()


class _NoWheelCombo(QComboBox):
    def wheelEvent(self, event):
        event.ignore()  # lăn chuột để cuộn trang, không đổi nhầm số dòng


class _RowsBar(QWidget):
    """Hàng "Hiện [..] dòng" dưới bảng; nút "⛶ Mở to" (nếu có) được dời vào đây."""

    def __init__(self, owner):
        super().__init__()
        self.owner = owner
        h = QHBoxLayout(self)
        h.setContentsMargins(0, 0, 0, 0)
        h.addWidget(QLabel("Hiện"), 0, Qt.AlignTop)
        self.cbo = _NoWheelCombo()
        self.cbo.setToolTip("Số dòng nhìn thấy của bảng này (app tự nhớ). Dữ liệu nhiều hơn thì cuộn trong bảng.")
        self.cbo.addItem("Tự động", 0)
        for n in _ROW_CHOICES:
            self.cbo.addItem(str(n), n)
        self.cbo.activated.connect(lambda _i: owner.choose_rows(self.cbo.currentData()))
        h.addWidget(self.cbo, 0, Qt.AlignTop)
        h.addWidget(QLabel("dòng"), 0, Qt.AlignTop)
        h.addStretch(1)
        for i in (0, 2):
            h.itemAt(i).widget().setMinimumHeight(self.cbo.sizeHint().height())
        self.set_absorb(False)

    def set_absorb(self, on):
        """Bảng cao cố định: hàng này nhận phần khung còn thừa."""
        self.setSizePolicy(QSizePolicy.Preferred, QSizePolicy.Expanding if on else QSizePolicy.Fixed)


def _find_layout(layout, widget):
    """-> (layout con trực tiếp chứa widget, vị trí) - dò cả layout lồng nhau."""
    if layout is None:
        return None, -1
    i = layout.indexOf(widget)
    if i >= 0:
        return layout, i
    for k in range(layout.count()):
        child = layout.itemAt(k).layout()
        if child is not None:
            found, j = _find_layout(child, widget)
            if found is not None:
                return found, j
    return None, -1


def _wrap_page(view):
    """Bọc trang (tab) chứa `view` trong thanh cuộn nếu chưa có - để bảng cao
    thêm thì cuộn trang chứ không ép các phần khác. Giữ nguyên widget trang
    (code của app vẫn dùng setCurrentWidget(tab)), chỉ chuyển layout vào trong."""
    page = view.parentWidget()
    while page is not None and not page.isWindow():
        if isinstance(page, QScrollArea):
            return
        stack = page.parentWidget()
        # Tab con nằm trong khung chia: không bọc riêng (hàng chọn số dòng sẽ khuất
        # dưới thanh cuộn con) - để khung chia cao thêm và trang ngoài cuộn.
        if stack is not None and isinstance(stack.parentWidget(), QTabWidget) and not _in_splitter(stack.parentWidget()):
            break
        page = stack
    if page is None or page.isWindow() or page.layout() is None:
        return
    _freeze_names(page)
    body, scroll = _PageBody(), _PageScroll()
    body.setLayout(page.layout())
    scroll.setFrameShape(QFrame.NoFrame)
    scroll.setWidgetResizable(True)
    scroll.setWidget(body)
    body.setAutoFillBackground(False)
    scroll.viewport().setAutoFillBackground(False)
    outer = QVBoxLayout(page)
    outer.setContentsMargins(0, 0, 0, 0)
    outer.addWidget(scroll)
    # Hiện ngay: để Qt tự hiện thì phải đợi tab nạp xong dữ liệu, trang trống 1 lúc.
    scroll.show()
    outer.activate()


def _min_height(w):
    """Chiều cao tối thiểu của cửa sổ, tính cả nhãn dài tự xuống dòng."""
    layout = w.layout()
    h = w.minimumSizeHint().height()
    if layout is not None and layout.hasHeightForWidth():
        h = max(h, layout.totalMinimumHeightForWidth(w.width()))
    return h


class _PaneMin(QObject):
    """QSplitter không tính nhãn tự xuống dòng (cao thêm khi khung hẹp) nên ép
    phần chia quá thấp, các hàng đè lên nhau - tự đặt chiều cao tối thiểu đúng."""

    def __init__(self, pane):
        super().__init__(pane)
        self.pane, self._orig = pane, pane.minimumHeight()
        pane.installEventFilter(self)
        QTimer.singleShot(0, self, self.apply)

    def eventFilter(self, obj, event):
        if event.type() in (QEvent.Resize, QEvent.LayoutRequest):
            QTimer.singleShot(0, self, self.apply)
        return False

    def apply(self):
        layout = self.pane.layout()
        if layout is None or not layout.hasHeightForWidth():
            return
        h = max(self._orig, layout.totalMinimumHeightForWidth(self.pane.width()))
        if h != self.pane.minimumHeight():
            self.pane.setMinimumHeight(h)


def _watch_panes(view):
    child, p = view, view.parentWidget()
    while p is not None:
        if isinstance(p, QSplitter) and p.orientation() == Qt.Vertical and not hasattr(child, "_ui_pane"):
            child._ui_pane = _PaneMin(child)
        child, p = p, p.parentWidget()


class _ViewSizes:
    """Gom phần lưu/khôi phục của 1 bảng (độ rộng cột + chiều cao)."""

    def __init__(self, view, key):
        self.view, self.key = view, key
        self._orig_min = view.minimumHeight()
        self._orig_max = view.maximumHeight()
        self.header = None
        header = view.horizontalHeader() if isinstance(view, QTableView) else (
            view.header() if isinstance(view, QTreeView) else None)
        if header is not None and not header.isHidden():
            self.header = _HeaderSizer(view, header, key, self)
        self.bar = None
        if not _in_splitter(view):
            self.grip = _HeightGrip(view, self)
            h = self.data().get("h")
            if h:
                self.set_height(int(h))
        if isinstance(view, (QTableView, QTreeView)):
            self._timer = QTimer(view)
            self._timer.setSingleShot(True)
            self._timer.setInterval(0)
            self._timer.timeout.connect(self.apply_rows)
            # Không đổi layout ngay trong lúc Qt đang hiện các widget con.
            QTimer.singleShot(0, view, self._add_bar)

    # ---- số dòng hiện ----
    def _add_bar(self):
        view = self.view
        if self._expanded():
            return
        _wrap_page(view)
        parent = view.parentWidget()
        bar = _RowsBar(self)
        if isinstance(parent, QSplitter):
            _freeze_names(parent)
            # Không dùng replaceWidget(): PySide coi bảng bị thay ra là bỏ đi và
            # xóa luôn. Chèn khung vào rồi chuyển bảng sang.
            box, i, sizes = _TableBox(), parent.indexOf(view), parent.sizes()
            box.setSizePolicy(view.sizePolicy())  # gồm cả hệ số giãn
            collapsible = parent.isCollapsible(i)
            parent.insertWidget(i, box)
            parent.setCollapsible(i, collapsible)
        else:
            layout, i = _find_layout(parent.layout() if parent else None, view)
            if layout is None:
                return
            box = None
            if not (isinstance(layout, QBoxLayout) and layout.direction() == QBoxLayout.TopToBottom):
                _freeze_names(parent)
                box = _TableBox()
                box.setSizePolicy(view.sizePolicy())
                _keep = layout.replaceWidget(view, box)  # noqa: F841 - giữ tới khi chuyển xong
        if box is not None:
            layout, i = QVBoxLayout(box), 0
            layout.setContentsMargins(0, 0, 0, 0)
            layout.addWidget(view, 1)
            view.show()
            box.show()
            if isinstance(parent, QSplitter):
                parent.setSizes(sizes)
        button = getattr(getattr(view, "_expander", None), "button", None)
        if button is not None and layout.indexOf(button) == i + 1:
            layout.removeWidget(button)
            bar.layout().addWidget(button, 0, Qt.AlignTop)
        layout.insertWidget(i + 1, bar)
        self.bar = bar
        _watch_panes(view)
        self.show_choice()
        model = view.model()
        for sig in (model.modelReset, model.rowsInserted, model.rowsRemoved, model.layoutChanged,
                    view.horizontalScrollBar().rangeChanged):
            sig.connect(self._schedule_rows)
        if isinstance(view, QTreeView):
            view.expanded.connect(self._schedule_rows)
            view.collapsed.connect(self._schedule_rows)
        self.apply_rows()

    def _expanded(self):
        return getattr(getattr(self.view, "_expander", None), "_dialog", None) is not None

    def _schedule_rows(self, *_args):
        if not self._timer.isActive():
            self._timer.start()

    def show_choice(self):
        """Ô chọn khớp với kích thước đang lưu ("Kéo tay" khi kéo mép dưới bảng)."""
        if self.bar is None:
            return
        cbo, data = self.bar.cbo, self.data()
        i = cbo.findData(-1)
        if data.get("h") and i < 0:
            cbo.addItem("Kéo tay", -1)
        elif not data.get("h") and i >= 0:
            cbo.removeItem(i)
        cbo.setCurrentIndex(max(0, cbo.findData(-1 if data.get("h") else data.get("rows") or 0)))

    def choose_rows(self, n):
        if n < 0:
            return
        self.update(rows=n or None, h=None)
        self.show_choice()
        self.apply_rows()
        QTimer.singleShot(0, self.view, self._fit_around)

    def apply_rows(self):
        if self.bar is None or self._expanded():
            return
        data, view = self.data(), self.view
        if data.get("h"):
            self._absorb(True)
            return
        n = data.get("rows") or 0
        if n:
            h = max(_MIN_H, _rows_height(view, n))
            lo, hi = h, h
        else:
            total = view.model().rowCount() if view.model() is not None else 0
            if isinstance(view, QTreeView) and total:
                total = _AUTO_ROWS
            lo = max(self._orig_min, _rows_height(view, max(1, min(total, _AUTO_ROWS))))
            hi = max(self._orig_max, lo)
        win = view.window()
        if isinstance(win, QDialog) and not self._in_scroll():
            # Hộp thoại không cuộn được: không cao quá màn hình.
            other = max(0, _min_height(win) - view.minimumHeight())
            lo = min(lo, max(_MIN_H, win.screen().availableGeometry().height() - 60 - other))
        if (view.minimumHeight(), view.maximumHeight()) != (lo, hi):
            view.setMinimumHeight(lo)
            view.setMaximumHeight(hi)
        self._absorb(bool(n))

    def _in_scroll(self):
        p = self.view.parentWidget()
        while p is not None:
            if isinstance(p, QScrollArea):
                return True
            p = p.parentWidget()
        return False

    def _absorb(self, on):
        """Bảng cố định chiều cao thì phần thừa của khung dồn xuống dưới hàng
        chọn, trừ khi trong khung còn phần khác tự giãn được."""
        layout = self.bar.parentWidget().layout() if self.bar.parentWidget() else None
        layout, _i = _find_layout(layout, self.bar)
        if on and layout is not None:
            for k in range(layout.count()):
                it = layout.itemAt(k)
                if it.widget() not in (self.view, self.bar) and (
                        layout.stretch(k) or it.expandingDirections() & Qt.Vertical):
                    on = False
                    break
        self.bar.set_absorb(on)

    def _fit_around(self):
        """Vừa chọn số dòng: hộp thoại cao vừa bảng, khung chia dồn chỗ thừa cho
        phần kia."""
        view, win = self.view, self.view.window()
        n = self.data().get("rows")
        if n and isinstance(win, QDialog) and not self._in_scroll() and not win.isMaximized():
            need = view.minimumHeight() - view.height()
            top = win.screen().availableGeometry()
            win.resize(win.width(), min(max(win.height() + need, _min_height(win)), top.height() - 40))
            if win.geometry().bottom() > top.bottom():
                win.move(win.x(), max(top.top(), top.bottom() - win.frameGeometry().height()))
        child, p = view, view.parentWidget()
        while n and p is not None:
            if isinstance(p, QSplitter) and p.orientation() == Qt.Vertical:
                sizes, i = p.sizes(), p.indexOf(child)
                du = sizes[i] - child.minimumSizeHint().height()
                khac = [k for k in range(len(sizes)) if k != i and sizes[k] > 0]
                if du > 0 and khac:
                    sizes[i] -= du
                    sizes[khac[-1]] += du
                    p.setSizes(sizes)
                break
            child, p = p, p.parentWidget()

    def data(self):
        return _load(self.key)

    def update(self, **kw):
        data = self.data()
        for k, v in kw.items():
            if v is None:
                data.pop(k, None)
            else:
                data[k] = v
        _save(self.key, data)

    def set_height(self, h):
        h = max(_MIN_H, h)
        self.view.setMinimumHeight(h)
        self.view.setMaximumHeight(h)

    def reset_note(self):
        """Độ rộng cột về mặc định: chỉ áp dụng lại đầy đủ khi mở lại app
        (chế độ tự co cột ban đầu của tab) - tạm thời co vừa nội dung."""
        if isinstance(self.view, QTableView):
            self.view.resizeColumnsToContents()
        elif isinstance(self.view, QTreeView):
            for i in range(self.view.header().count()):
                self.view.resizeColumnToContents(i)

    def reset(self):
        had_cols = bool(self.data().get("cols"))
        _save(self.key, {})
        self.view.setMinimumHeight(self._orig_min)
        self.view.setMaximumHeight(self._orig_max)
        self.show_choice()
        self.apply_rows()
        if had_cols:
            self.reset_note()


# ---------------- thanh chia (QSplitter) ----------------
class _SplitterSizes(QObject):
    def __init__(self, splitter, key):
        super().__init__(splitter)
        self.splitter, self.key = splitter, key
        data = _load(key)
        if data.get("state"):
            splitter.restoreState(QByteArray.fromBase64(data["state"].encode("ascii")))
        self._timer = QTimer(self)
        self._timer.setSingleShot(True)
        self._timer.setInterval(400)
        self._timer.timeout.connect(self._store)
        splitter.splitterMoved.connect(lambda *a: self._timer.start())

    def _store(self):
        state = bytes(self.splitter.saveState().toBase64()).decode("ascii")
        _save(self.key, {"state": state})


# ---------------- gắn cho cả app ----------------
class _Installer(QObject):
    def eventFilter(self, obj, event):
        if event.type() == QEvent.Show and isinstance(obj, (QAbstractItemView, QSplitter)):
            if not obj.property(_PROP):
                obj.setProperty(_PROP, True)
                try:
                    self._attach(obj)
                except Exception:
                    pass  # không để lỗi phần phụ này làm hỏng app
        return False

    def _attach(self, w):
        if _excluded(w):
            return
        key = _widget_key(w)
        if isinstance(w, QSplitter):
            w._ui_sizes = _SplitterSizes(w, key)
        else:
            w._ui_sizes = _ViewSizes(w, key)


def install(app, settings_name):
    """Gọi 1 lần ngay sau khi tạo QApplication."""
    global _settings_name
    _settings_name = settings_name
    app._ui_sizes_installer = _Installer(app)
    app.installEventFilter(app._ui_sizes_installer)
