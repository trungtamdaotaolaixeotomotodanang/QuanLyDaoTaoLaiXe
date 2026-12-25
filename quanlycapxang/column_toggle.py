"""Ẩn/hiện cột cho 1 QTableWidget có nhiều cột (vd tab ĐIỀN DỮ LIỆU): nút
"Ẩn/hiện cột" + chuột phải vào tiêu đề cột đều mở cùng 1 menu tick chọn.

Chỉ ẩn trên MÀN HÌNH (setColumnHidden) - dữ liệu ô vẫn còn nguyên trong
bảng, nên chỗ xuất Excel đọc theo columnCount() vẫn xuất ĐỦ mọi cột.

Lưu cột bị ẩn theo TÊN tiêu đề (không theo số thứ tự - file nguồn khác có
thể thêm/bớt cột) vào QSettings (registry Windows, riêng từng máy) để lần
mở app sau vẫn giữ."""
from PySide6.QtCore import QSettings, Qt
from PySide6.QtWidgets import QMenu, QPushButton

_ORG, _APP = "QuanLyCapXang", "QuanLyCapXang"


class _StayOpenMenu(QMenu):
    """Menu không tự đóng sau mỗi lần tick - để ẩn/hiện liền nhiều cột."""

    def mouseReleaseEvent(self, event):
        action = self.activeAction()
        if action is not None and action.isCheckable() and action.isEnabled():
            action.trigger()
            return
        super().mouseReleaseEvent(event)


class ColumnToggle:
    def __init__(self, table, settings_key):
        self.table = table
        self._key = f"hidden_columns/{settings_key}"
        self._hidden = set(self._load())

        header = table.horizontalHeader()
        header.setContextMenuPolicy(Qt.CustomContextMenu)
        header.customContextMenuRequested.connect(
            lambda pos: self._build_menu().exec(header.mapToGlobal(pos))
        )

    # ---------------- lưu/đọc ----------------
    def _load(self):
        value = QSettings(_ORG, _APP).value(self._key, [])
        if isinstance(value, str):  # QSettings trả chuỗi nếu list chỉ có 1 phần tử
            return [value] if value else []
        return list(value or [])

    def _save(self):
        QSettings(_ORG, _APP).setValue(self._key, sorted(self._hidden))

    # ---------------- áp dụng ----------------
    def _headers(self):
        out = []
        for c in range(self.table.columnCount()):
            item = self.table.horizontalHeaderItem(c)
            out.append(item.text() if item else str(c + 1))
        return out

    def apply(self):
        """Gọi lại sau mỗi lần dựng lại cột của bảng (setColumnCount/
        setHorizontalHeaderLabels) - Qt bỏ trạng thái ẩn khi đổi số cột."""
        for c, name in enumerate(self._headers()):
            self.table.setColumnHidden(c, name in self._hidden)

    def _set_hidden(self, name, hidden, action=None):
        if hidden and all(n in self._hidden or n == name for n in self._headers()):
            # Không cho ẩn nốt cột cuối cùng đang hiện (bảng trống trơn).
            if action is not None:
                action.blockSignals(True)
                action.setChecked(True)
                action.blockSignals(False)
            return
        if hidden:
            self._hidden.add(name)
        else:
            self._hidden.discard(name)
        self._save()
        self.apply()

    def _show_all(self):
        for name in self._headers():
            self._hidden.discard(name)
        self._save()
        self.apply()

    # ---------------- menu ----------------
    def _build_menu(self):
        menu = _StayOpenMenu(self.table)
        headers = self._headers()
        if not headers:
            menu.addAction("Chưa có cột nào (bấm \"Điền dữ liệu\" trước)").setEnabled(False)
            return menu
        show_all = menu.addAction("Hiện tất cả cột")
        show_all.triggered.connect(lambda: (self._show_all(), menu.close()))
        menu.addSeparator()
        for name in headers:
            action = menu.addAction(name)
            action.setCheckable(True)
            action.setChecked(name not in self._hidden)
            action.toggled.connect(lambda checked, n=name, a=action: self._set_hidden(n, not checked, a))
        return menu

    def make_button(self, icon=None, text="Ẩn/hiện cột"):
        btn = QPushButton(icon, text) if icon is not None else QPushButton(text)
        btn.setToolTip("Chọn cột hiển thị trên bảng (chuột phải vào tiêu đề cột cũng được). "
                       "Xuất Excel vẫn đủ mọi cột.")
        btn.clicked.connect(lambda: self._build_menu().exec(btn.mapToGlobal(btn.rect().bottomLeft())))
        return btn
