"""(Chép từ quanlycapxang/table_expand.py, thêm tham số actions - 2 app build
riêng nên mỗi app giữ 1 bản.)

Nút "⛶ Mở to" ngay dưới 1 bảng: bấm -> CHÍNH bảng đó được chuyển sang 1
cửa sổ phóng to toàn màn hình (không phải bản sao) nên vẫn giữ nguyên lọc
cột, sắp xếp, dòng đang chọn, sửa trực tiếp... Đóng cửa sổ (nút "Thu nhỏ
lại" hoặc phím Esc) -> bảng về đúng chỗ cũ trong tab.

Dùng (gọi SAU khi bảng đã nằm trong layout của tab):
    add_expand_button(self.table, "Định mức xăng")
    # actions: thêm nút vào thanh trên cùng của cửa sổ phóng to, vd xuất Excel
    add_expand_button(self.table, "Kết quả", actions=[("Xuất Excel...", self._on_export)])
"""
from PySide6.QtCore import Qt
from PySide6.QtWidgets import (
    QBoxLayout,
    QDialog,
    QHBoxLayout,
    QLabel,
    QPushButton,
    QVBoxLayout,
)

_QWIDGETSIZE_MAX = 16777215


def _find_in_layout(layout, widget):
    """-> (layout con trực tiếp chứa widget, vị trí) - dò cả layout lồng nhau."""
    if layout is None:
        return None, -1
    idx = layout.indexOf(widget)
    if idx >= 0:
        return layout, idx
    for i in range(layout.count()):
        child = layout.itemAt(i).layout()
        if child is not None:
            found, j = _find_in_layout(child, widget)
            if found is not None:
                return found, j
    return None, -1


class _TableExpander:
    def __init__(self, view, title, actions=None):
        self.view = view
        self.title = title
        self.actions = actions or []
        self.button = QPushButton("⛶ Mở to")
        self.button.setToolTip("Mở bảng này to toàn màn hình cho dễ nhìn (Esc để thu nhỏ lại).")
        self.button.clicked.connect(self.open)
        self._dialog = None

    def open(self):
        if self._dialog is not None:
            self._dialog.raise_()
            return
        parent = self.view.parentWidget()
        layout, idx = _find_in_layout(parent.layout() if parent else None, self.view)
        if not isinstance(layout, QBoxLayout):
            return
        self._home = (layout, idx, layout.stretch(idx))
        # Vài bảng bị giới hạn chiều cao trong tab (vd bảng chi tiết) - mở to
        # thì bỏ giới hạn, thu nhỏ lại thì trả như cũ.
        self._max_h = self.view.maximumHeight()
        self._min_h = self.view.minimumHeight()

        dlg = QDialog(self.button.window(), Qt.Window)
        dlg.setWindowTitle(self.title)
        dlg.setWindowModality(Qt.ApplicationModal)
        v = QVBoxLayout(dlg)
        top = QHBoxLayout()
        lbl = QLabel(f"<b>{self.title}</b>")
        top.addWidget(lbl)
        top.addStretch(1)
        for text, fn in self.actions:
            b = QPushButton(text)
            b.clicked.connect(lambda _=False, f=fn: f())
            top.addWidget(b)
        btn_close = QPushButton("Thu nhỏ lại (Esc)")
        btn_close.clicked.connect(dlg.close)
        top.addWidget(btn_close)
        v.addLayout(top)

        layout.removeWidget(self.view)
        self.view.setMaximumHeight(_QWIDGETSIZE_MAX)
        self.view.setMinimumHeight(0)
        v.addWidget(self.view, 1)
        self.view.show()
        dlg.finished.connect(self._restore)
        self._dialog = dlg
        self.button.setEnabled(False)
        dlg.showMaximized()

    def _restore(self, _result=0):
        layout, idx, stretch = self._home
        self._dialog.layout().removeWidget(self.view)
        layout.insertWidget(idx, self.view, stretch)
        self.view.setMinimumHeight(self._min_h)
        self.view.setMaximumHeight(self._max_h)
        self.view.show()
        self._dialog.deleteLater()
        self._dialog = None
        self.button.setEnabled(True)
        sizes = getattr(self.view, "_ui_sizes", None)
        if sizes is not None:
            sizes.apply_rows()  # dữ liệu có thể đổi trong lúc mở to


def add_expand_button(view, title, actions=None):
    """Thêm nút "⛶ Mở to" (căn phải) ngay DƯỚI `view` trong layout chứa nó.
    Trả về nút (hoặc None nếu không tìm được layout phù hợp)."""
    parent = view.parentWidget()
    layout, idx = _find_in_layout(parent.layout() if parent else None, view)
    if not isinstance(layout, QBoxLayout):
        return None
    expander = _TableExpander(view, title, actions)
    view._expander = expander  # giữ tham chiếu sống cùng bảng
    layout.insertWidget(idx + 1, expander.button, 0, Qt.AlignRight)
    return expander.button
