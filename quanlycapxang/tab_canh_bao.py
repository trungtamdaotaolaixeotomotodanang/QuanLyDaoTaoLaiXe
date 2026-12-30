"""Tab CẢNH BÁO của toàn app: mọi chỗ app phải suy đoán hoặc dữ liệu chưa
chuẩn trong phiếu, bảng định mức, danh sách giáo viên/khóa (canh_bao.cua_app).
Tính lại mỗi lần mở tab."""
from PySide6.QtCore import Qt, Signal
from PySide6.QtWidgets import QApplication, QLabel, QVBoxLayout, QWidget

import canh_bao as cb
import so_cap_xang as so
from bang_canh_bao import BangCanhBao


class CanhBaoTab(QWidget):
    mo = Signal(dict)
    so_luong_doi = Signal(int)  # số cảnh báo cần xem (không kể "Lưu ý")

    def __init__(self, model, parent=None):
        super().__init__(parent)
        self.model = model
        v = QVBoxLayout(self)
        hd = QLabel(
            "Những chỗ app phải <b>tự đoán</b> (tên viết tắt, xe thay thế, định mức lấy theo xe...) hoặc dữ liệu chưa "
            "chuẩn. <b>Đang ghi</b> = chữ trong dữ liệu, <b>App hiểu là</b> = app đang tính như thế nào. "
            "Cảnh báo của file Excel xem chi tiết ở tab ĐIỀN FILE - CẢNH BÁO.")
        hd.setWordWrap(True)
        v.addWidget(hd)
        self.bang = BangCanhBao("CanhBao_CapXang")
        self.bang.mo.connect(self.mo)
        v.addWidget(self.bang, 1)

    def showEvent(self, event):
        super().showEvent(event)
        self._tinh()

    def refresh(self):
        if self.isVisible():
            self._tinh()

    def _tinh(self):
        QApplication.setOverrideCursor(Qt.CursorShape.WaitCursor)
        try:
            path = so.file_dang_dung()
            ds = cb.cua_app(self.model, path if path and path.is_file() else None)
        finally:
            QApplication.restoreOverrideCursor()
        self.bang.dat(ds)
        n = self.bang.so_can_sua()
        self.bang.lbl.setText(f"{n} cảnh báo cần xem, {len(ds) - n} lưu ý." if ds else "Không có cảnh báo nào.")
        self.so_luong_doi.emit(n)
