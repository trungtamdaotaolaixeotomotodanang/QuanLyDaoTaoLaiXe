"""Hộp thoại thêm/sửa 1 dòng giáo viên + xe của khóa, và xem/khôi phục các dòng
gốc đã sửa/xóa (tab KHÓA HỌC) - phần lưu ở phan_cong.py."""
from PySide6.QtCore import Qt
from PySide6.QtWidgets import (
    QCheckBox,
    QDialog,
    QGridLayout,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QListWidget,
    QListWidgetItem,
    QMessageBox,
    QPushButton,
    QVBoxLayout,
)

import attach_files
import dinh_muc_override_store
import khoa_tay
import phan_cong
from khoa_tay_dialog import combo_go_tim, hoi, nguoi_la, xe_moi_nhat_cua_gv


def phieu_bo_roi(course, g, moi=None):
    """Các phiếu của giáo viên dòng `g` mà sau khi đổi thành `moi`/xóa thì người
    đó không còn trong khóa."""
    ten = phan_cong.khoa_dong(g)[0]
    con = {phan_cong.khoa_dong(o)[0] for o in course["groups"] if o is not g}
    if moi is not None:
        con.add(phan_cong.khoa_dong(moi)[0])
    if ten in con:
        return []
    return [p for p in khoa_tay.phieu_cua(course["ma_khoa"]) if attach_files.normalize_name(p.get("giao_vien", "")) == ten]


class DongPhanCongDialog(QDialog):
    def __init__(self, model, course, g=None, parent=None):
        super().__init__(parent)
        self.model, self.course, self.g = model, course, g
        self.moi = None  # dòng vừa lưu
        # Dòng của app quản lý giáo viên có số HV riêng, không chuyển thành "cả lớp".
        self._dong_goc = bool(g) and not (g.get("them_dong") or course.get("them_tay"))
        self._hv_lop = phan_cong.so_hv_lop([o for o in course["groups"] if o is not g])
        self._xe_cua_gv = xe_moi_nhat_cua_gv(model)
        self._ds_gv = model.all_teachers()
        self._ds_xe = sorted({a["xe"] for a in model.all_assignments() if a["xe"]})
        g = g or {}

        self.setWindowTitle(("Sửa" if self.g else "Thêm") + f" giáo viên/xe - khóa {course.get('lop') or course['ma_khoa']}")
        self.resize(560, 0)
        root = QVBoxLayout(self)
        grid = QGridLayout()
        self.cb_gv = combo_go_tim(self._ds_gv, g.get("giao_vien", ""))
        self.cb_xe = combo_go_tim(self._ds_xe, g.get("xe", ""))
        self.cb_ca = combo_go_tim(["", "Ca 1", "Ca 2"], g.get("ca", ""))
        self.cb_ca.lineEdit().setPlaceholderText("Không bắt buộc")
        self.chk_ca_lop = QCheckBox(f"Dạy cả lớp (tự lấy tổng {self._hv_lop} HV của khóa)")
        self.chk_ca_lop.setToolTip("Số HV tự đổi theo khóa, và không cộng thêm vào tổng số học viên của khóa.")
        self.txt_hv = QLineEdit(str(g.get("so_hoc_vien", "")))
        _dm, self._dm_goc, ov = model.group_dinh_muc(course, g) if self.g else (None, None, None)
        self._co_tong_co_dinh = bool(ov) and ov.get("tong_lit") is not None
        self._dm_cu = f"{ov['dinh_muc']:g}" if ov and ov.get("dinh_muc") is not None else ""
        self.txt_dm = QLineEdit(self._dm_cu)
        for i, (nhan, w) in enumerate((("Giáo viên:", self.cb_gv), ("Biển số xe:", self.cb_xe), ("Ca:", self.cb_ca),
                                       ("", self.chk_ca_lop), ("Số HV:", self.txt_hv),
                                       ("Định mức (lít/HV):", self.txt_dm))):
            grid.addWidget(QLabel(nhan), i, 0)
            grid.addWidget(w, i, 1)
        grid.setColumnStretch(1, 1)
        root.addLayout(grid)
        self.lbl_tong = QLabel("")
        self.lbl_tong.setWordWrap(True)
        self.lbl_tong.setStyleSheet("font-weight: 700;")
        root.addWidget(self.lbl_tong)

        row = QHBoxLayout()
        row.addStretch(1)
        b = QPushButton("Hủy")
        b.clicked.connect(self.reject)
        row.addWidget(b)
        self.btn_luu = QPushButton("Lưu")
        self.btn_luu.setObjectName("primary")
        self.btn_luu.clicked.connect(self._luu)
        row.addWidget(self.btn_luu)
        root.addLayout(row)
        for b in self.findChildren(QPushButton):
            b.setAutoDefault(False)

        self.chk_ca_lop.setVisible(not self._dong_goc)
        self.chk_ca_lop.toggled.connect(self._doi_ca_lop)
        # Thêm dòng ở đây chủ yếu là thầy dạy cả lớp -> chọn sẵn.
        self.chk_ca_lop.setChecked(not self._dong_goc and (self.g is None or bool(g.get("day_ca_lop"))))
        self.cb_gv.currentTextChanged.connect(self._doi_gv)
        for tin_hieu in (self.cb_gv.currentTextChanged, self.cb_xe.currentTextChanged, self.txt_hv.textChanged,
                         self.txt_dm.textChanged):
            tin_hieu.connect(self._ve_tong)
        self._ve_tong()

    def _doi_ca_lop(self, bat):
        self.txt_hv.setEnabled(not bat)
        if bat:
            self.txt_hv.setText(str(self._hv_lop))
        elif not self.g or self.g.get("day_ca_lop"):
            self.txt_hv.clear()
            self.txt_hv.setFocus()

    def _doi_gv(self, ten):
        xe = self._xe_cua_gv.get(attach_files.normalize_name(ten))
        if xe:
            self.cb_xe.setCurrentText(xe)

    def _so_dm(self):
        """Định mức đang gõ (None = để trống); ValueError nếu sai."""
        text = self.txt_dm.text().strip().replace(",", ".")
        if not text:
            return None
        so = float(text)
        if not 0 <= so < 100000:
            raise ValueError
        return so

    def _ve_tong(self, *_):
        goc, _k = self.model.lookup_dinh_muc(self.cb_xe.currentText(), self.cb_gv.currentText())
        self.txt_dm.setPlaceholderText(f"{goc:g} (có sẵn)" if goc is not None else "chưa có, nhập vào")
        try:
            dm = self._so_dm()
            dm = goc if dm is None else dm
            hv = int(self.txt_hv.text())
        except ValueError:
            dm = None
        self.lbl_tong.setText("" if dm is None else f"Tổng định mức: {hv} HV × {dm:g} = {hv * dm:g} lít"
                              + (" (đang dùng tổng lít đã sửa tay ở tab CẤP XĂNG, nhập định mức mới sẽ thay tổng đó)"
                                 if self._co_tong_co_dinh else ""))

    def _doc(self):
        gv = " ".join(self.cb_gv.currentText().split())
        xe = attach_files.normalize_plate(self.cb_xe.currentText())
        if not gv or not xe:
            raise ValueError("Nhập giáo viên và biển số xe.")
        gv = next((t for t in self._ds_gv if attach_files.normalize_name(t) == attach_files.normalize_name(gv)), gv)
        xe = next((x for x in self._ds_xe if attach_files.normalize_plate(x) == xe), xe)
        hv = self.txt_hv.text().strip()
        if not (hv.isascii() and hv.isdigit()):
            raise ValueError("Số HV phải là số nguyên.")
        try:
            dm = self._so_dm()
        except ValueError:
            raise ValueError(f"Định mức \"{self.txt_dm.text()}\" không phải số lít hợp lệ (vd 105 hoặc 106.5).") from None
        moi = {"giao_vien": gv, "xe": xe, "ca": self.cb_ca.currentText().strip(), "so_hoc_vien": int(hv)}
        if self.chk_ca_lop.isChecked():
            moi["day_ca_lop"] = True
        if any(o is not self.g and phan_cong.khoa_dong(o) == phan_cong.khoa_dong(moi) for o in self.course["groups"]):
            raise ValueError(f"{phan_cong.ten_dong(moi)} đã có trong khóa này.\n\nSửa dòng đó, hoặc ghi thêm ô Ca (vd "
                             "\"Cả lớp\") để phân biệt 2 dòng.")
        return moi, dm

    def _luu(self):
        try:
            moi, dm = self._doc()
        except ValueError as e:
            QMessageBox.warning(self, "Chưa lưu được", str(e))
            return
        la = nguoi_la(self.model, [moi])
        if la and not hoi(self, "Tên/biển số mới", "Chưa có trong danh sách của app:\n\n- " + "\n- ".join(la)
                          + "\n\nBạn gõ đúng rồi chứ?"):
            return
        if self.g:
            phieu = phieu_bo_roi(self.course, self.g, moi)
            if phieu and not hoi(self, "Giáo viên đã có phiếu", f"{self.g['giao_vien']} đã có {len(phieu)} phiếu trong khóa "
                                 "này. Đổi sang người khác thì các phiếu đó không khớp phân công nữa. Vẫn lưu?"):
                return
        ma, khoa = self.course["ma_khoa"], (moi["xe"], moi["giao_vien"], moi["ca"])
        if self.g is None:
            phan_cong.them(self.course, moi)
        else:
            phan_cong.sua(self.course, self.g, moi)
            if self._dong_goc and moi["so_hoc_vien"] != self.g.get("so_hoc_vien_goc"):
                if moi["so_hoc_vien"] != self.g.get("so_hoc_vien"):
                    dinh_muc_override_store.set_so_hoc_vien(ma, *khoa, moi["so_hoc_vien"])
            elif self.g.get("so_hoc_vien_sua_tay"):
                dinh_muc_override_store.clear_so_hoc_vien(ma, *khoa)  # số mới đã nằm trong dòng/bằng gốc
        if self.txt_dm.text().strip() != self._dm_cu:
            goc, _k = self.model.lookup_dinh_muc(moi["xe"], moi["giao_vien"])
            if dm is None or dm == goc:
                dinh_muc_override_store.clear_override(ma, *khoa)
                dinh_muc_override_store.clear_override(ma, moi["xe"], moi["giao_vien"], "")
            else:
                dinh_muc_override_store.set_dinh_muc_hv(ma, moi["xe"], moi["giao_vien"], dm, "", moi["ca"])
        self.moi = moi
        self.accept()


class KhoiPhucDialog(QDialog):
    """Tick các thay đổi muốn bỏ để dòng quay về đúng phân công gốc."""

    def __init__(self, course, parent=None):
        super().__init__(parent)
        self.course = course
        self.setWindowTitle(f"Dòng gốc đã sửa/xóa - khóa {course.get('lop') or course['ma_khoa']}")
        self.resize(680, 340)
        v = QVBoxLayout(self)
        lbl = QLabel("Tick dòng muốn trả về đúng như app quản lý giáo viên, rồi bấm Khôi phục.")
        lbl.setWordWrap(True)
        v.addWidget(lbl)
        self.ds = QListWidget()
        for m in course.get("phan_cong_muc", []):
            text = {"xoa": "Đã xóa: ", "sua": "Đã sửa: ", "them": "Thêm tay, không dùng tới: "}[m["loai"]]
            text += phan_cong.ten_dong(m["dong"])
            if m["loai"] == "sua":
                text += f"  →  {phan_cong.ten_dong(m['moi'])}"
            if m["loi"]:
                text += f"  [{m['loi']}]"
            it = QListWidgetItem(text)
            it.setFlags(it.flags() | Qt.ItemFlag.ItemIsUserCheckable)
            it.setCheckState(Qt.CheckState.Unchecked)
            it.setData(Qt.ItemDataRole.UserRole, m)
            self.ds.addItem(it)
        self.ds.itemChanged.connect(lambda *_: self.btn.setEnabled(bool(self._chon())))
        v.addWidget(self.ds, 1)
        row = QHBoxLayout()
        row.addStretch(1)
        b = QPushButton("Đóng")
        b.clicked.connect(self.reject)
        row.addWidget(b)
        self.btn = QPushButton("Khôi phục")
        self.btn.setObjectName("primary")
        self.btn.setEnabled(False)
        self.btn.clicked.connect(self._khoi_phuc)
        row.addWidget(self.btn)
        v.addLayout(row)

    def _chon(self):
        return [self.course["phan_cong_muc"][i] for i in range(self.ds.count())
                if self.ds.item(i).checkState() == Qt.CheckState.Checked]

    def _khoi_phuc(self):
        phan_cong.bo_thay_doi(self.course, self._chon())
        self.accept()
