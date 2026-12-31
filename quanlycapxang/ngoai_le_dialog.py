"""Hộp thoại thêm/sửa 1 xe của tab NGOẠI LỆ (xe_rieng.py)."""
import re

from PySide6.QtWidgets import QComboBox, QDialog, QFormLayout, QHBoxLayout, QLabel, QLineEdit, QMessageBox, QPushButton, QVBoxLayout

import attach_files
import cap_xang_store
import so_cap_xang as so
import xe_rieng
from khoa_tay_dialog import combo_go_tim, hoi

_GIAI_THICH = {
    xe_rieng.NOI_BO: "Xe chỉ dạy trong trung tâm, Sở không quản lý. Vẫn ghi được giáo viên và khóa; để trống khóa thì "
                     "app không báo thiếu.",
    xe_rieng.RIENG: "Không phải xe tập lái (vd xe A Thanh). App không ghép xe này với giáo viên hay khóa nào.",
}


class XeNgoaiLeDialog(QDialog):
    def __init__(self, model, muc=None, parent=None):
        super().__init__(parent)
        self.model, self.muc, self.ket_qua = model, muc, None
        self.setWindowTitle("Sửa xe ngoại lệ" if muc else "Thêm xe ngoại lệ")
        self.setMinimumWidth(480)
        v = QVBoxLayout(self)
        f = QFormLayout()
        v.addLayout(f)
        self.cb_loai = QComboBox()
        for loai in (xe_rieng.NOI_BO, xe_rieng.RIENG):
            self.cb_loai.addItem(xe_rieng.TEN_LOAI[loai], loai)
        f.addRow("Loại xe:", self.cb_loai)
        self.lbl = QLabel()
        self.lbl.setWordWrap(True)
        self.lbl.setStyleSheet("color: #5b6372;")
        f.addRow("", self.lbl)
        self.txt_xe = QLineEdit()
        self.txt_xe.setPlaceholderText("vd 43A-123.45")
        f.addRow("Biển số xe:", self.txt_xe)
        self.cb_ten = combo_go_tim(model.all_teachers(), muc["ten"] if muc else "")
        f.addRow("Giáo viên / người dùng xe:", self.cb_ten)
        self.txt_ghi_chu = QLineEdit(muc["ghi_chu"] if muc else "")
        f.addRow("Ghi chú:", self.txt_ghi_chu)
        if muc:
            self.cb_loai.setCurrentIndex(self.cb_loai.findData(muc["loai"]))
            xe = xe_rieng.bien_so_cua(muc)
            self.txt_xe.setText(so.format_plate(xe))
            if not xe:
                self.txt_xe.setPlaceholderText("Máy này chưa biết biển số - để trống là giữ nguyên")
        self.cb_loai.currentIndexChanged.connect(self._doi_loai)
        self._doi_loai()
        h = QHBoxLayout()
        h.addStretch(1)
        b = QPushButton("Hủy")
        b.clicked.connect(self.reject)
        h.addWidget(b)
        b = QPushButton("Lưu")
        b.setDefault(True)
        b.clicked.connect(self._luu)
        h.addWidget(b)
        v.addLayout(h)

    def _doi_loai(self, *_):
        self.lbl.setText(_GIAI_THICH[self.cb_loai.currentData()])

    def _luu(self):
        loai, xe = self.cb_loai.currentData(), attach_files.normalize_plate(self.txt_xe.text())
        ten = " ".join(self.cb_ten.currentText().split())
        cu, loi = self.muc, ""
        if not xe and not (cu and loai == xe_rieng.RIENG and cu["loai"] == loai):
            loi = "Chưa gõ biển số xe."
        elif not ten:
            loi = "Chưa ghi giáo viên / người dùng xe."
        trung = xe_rieng.tim(xe) if xe else None
        if trung and trung["id"] != (cu or {}).get("id"):
            loi = f"Xe {so.format_plate(xe)} đã có trong danh sách ({trung['ten']})."
        if loi:
            QMessageBox.warning(self, "Chưa lưu được", loi)
            return
        nhac = []
        if xe and not re.fullmatch(r"\d{2}[A-Z]{1,2}\d{4,5}", xe):
            nhac.append(f"Biển số \"{self.txt_xe.text().strip()}\" trông không giống biển số xe.")
        lop = [a["lop"] for a in self.model.all_assignments() if attach_files.normalize_plate(a["xe"]) == xe] if xe else []
        if lop and loai == xe_rieng.RIENG:
            nhac.append(f"Xe này đang được phân công dạy khóa {', '.join(dict.fromkeys(lop))}. Đánh dấu xe riêng thì hóa "
                        "đơn của xe sẽ không tính vào các khóa đó nữa.")
        if nhac and not hoi(self, "Kiểm tra lại", "\n\n".join(nhac) + "\n\nVẫn lưu?"):
            return
        phieu = [p for p in cap_xang_store.load()["records"] if cu and p.get("ngoai_le") == cu["id"]]
        m = self.ket_qua = xe_rieng.luu(loai, xe, ten, self.txt_ghi_chu.text().strip(), cu and cu["id"])
        ghi = m.get("xe") or xe_rieng.NHAN
        for p in phieu:  # phiếu đã cấp ở tab NGOẠI LỆ đi theo xe
            if p.get("xe") != ghi:
                cap_xang_store.update_record(p["id"], {"xe": ghi})
        self.accept()
