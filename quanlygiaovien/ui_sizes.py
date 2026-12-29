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
    QCalendarWidget,
    QComboBox,
    QFileDialog,
    QHeaderView,
    QMenu,
    QSplitter,
    QTableView,
    QTreeView,
    QWidget,
)

_GROUP = "ui_sizes"
_PROP = "_ui_sizes_done"
_MIN_H = 60
_GRIP_H = 6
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


def _widget_key(w):
    """Khóa ổn định theo vị trí widget trong cửa sổ: Lớp cửa sổ > ... > LớpN."""
    parts = []
    while w is not None:
        parent = w.parentWidget()
        name = w.objectName()
        if not name or name.startswith("qt_"):
            cls = type(w).__name__
            if parent is None:
                name = cls
            else:
                same = [c for c in parent.children() if type(c) is type(w)]
                name = f"{cls}{same.index(w) if w in same else 0}"
        parts.append(name)
        w = parent
    key = ".".join(reversed(parts))
    return re.sub(r"[^\w.]", "_", key)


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
            self.owner.update(h=self.view.height())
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
        if not _in_splitter(view):
            self.grip = _HeightGrip(view, self)
            h = self.data().get("h")
            if h:
                self.set_height(int(h))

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
