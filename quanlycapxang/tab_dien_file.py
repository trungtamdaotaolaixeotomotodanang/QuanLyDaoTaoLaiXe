"""Tab ĐIỀN FILE - điền file sổ cấp xăng chính ngay trong app. Trên cùng là
tên file gốc + file đã điền; bên dưới 3 tab con, mỗi tab 1 sheet:
- PETROLIMEX (dien_file_petrolimex.py): điền GV / Khóa / Số phiếu cho hóa đơn.
- NLDACAP (dien_file_nldacap.py): thêm/sửa phiếu cấp xăng.
- TONGHOP (tab_tong_hop_petrolimex.py): app tính sẵn, bấm nút để tạo sheet.
Tab con thứ 4 CẢNH BÁO (dien_file_canh_bao.py): gom chỗ chưa chuẩn để sửa.

File gốc không bị sửa: ghi ra file "... - đã điền.xlsx" (so.dich_ghi). Tab này
chỉ giúp điền file, KHÔNG nhập dữ liệu từ file vào app.

Tên 3 sheet cố định; file khác chỉ nhận khi đúng mẫu (so.kiem_tra_file)."""
import html
import os
from datetime import datetime

from PySide6.QtCore import Qt, Signal
from PySide6.QtWidgets import (
    QFileDialog,
    QGroupBox,
    QHBoxLayout,
    QLabel,
    QMessageBox,
    QPushButton,
    QTabWidget,
    QVBoxLayout,
    QWidget,
)

import excel_export
import so_cap_xang as so
import tong_hop_petrolimex as th
from dien_file_canh_bao import CanhBaoFile
from dien_file_nldacap import NldacapGrid
from dien_file_petrolimex import PetrolimexGrid
from tab_tong_hop_petrolimex import TongHopPetrolimexTab


class DienFileTab(QWidget):
    so_da_ghi = Signal()       # vừa ghi file sổ - MainWindow đẩy DuLieuGTCC lên
    file_da_doi = Signal()     # vừa chuyển sang file sổ khác

    def __init__(self, model, parent=None):
        super().__init__(parent)
        self._path = None
        self._chu_ky = None
        self._loi = []
        root = QVBoxLayout(self)

        box = QGroupBox("File sổ cấp xăng")
        lf = QVBoxLayout(box)
        self.lbl_file = QLabel("")
        self.lbl_file.setWordWrap(True)
        self.lbl_file.setTextInteractionFlags(Qt.TextInteractionFlag.TextSelectableByMouse)
        lf.addWidget(self.lbl_file)
        row = QHBoxLayout()
        self.btn_doi = QPushButton("Đổi file gốc...")
        self.btn_doi.setToolTip("File mới phải giống file mẫu: đủ 3 sheet PETROLIMEX, NLDACAP, TONGHOP với đúng các cột.")
        self.btn_doi.clicked.connect(self._chon_file)
        self.btn_mac_dinh = QPushButton("Về file mặc định")
        self.btn_mac_dinh.clicked.connect(lambda: self._doi_file(None))
        self.btn_doc_lai = QPushButton("Đọc lại")
        self.btn_doc_lai.clicked.connect(self._doc_lai)
        self.btn_lam_lai = QPushButton("Điền lại từ file gốc...")
        self.btn_lam_lai.setToolTip("Bỏ file đã điền (có sao lưu) và bắt đầu lại từ file gốc.")
        self.btn_lam_lai.clicked.connect(self._lam_lai)
        b_mo = QPushButton("Mở file bằng Excel")
        b_mo.clicked.connect(lambda: self._mo(excel_export.open_file))
        b_tm = QPushButton("Mở thư mục")
        b_tm.clicked.connect(lambda: self._mo(excel_export.open_folder))
        b_sl = QPushButton("Mở thư mục sao lưu")
        b_sl.setToolTip("Mỗi lần ghi đè file đã điền, app sao lưu bản trước đó vào đây.")
        b_sl.clicked.connect(self._mo_sao_luu)
        for b in (self.btn_doi, self.btn_mac_dinh, self.btn_doc_lai, self.btn_lam_lai, b_mo, b_tm, b_sl):
            row.addWidget(b)
        row.addStretch(1)
        lf.addLayout(row)
        root.addWidget(box)

        self.tab_petrolimex = PetrolimexGrid(model)
        self.tab_nldacap = NldacapGrid(model)
        self.tab_tonghop = TongHopPetrolimexTab(model)
        self.tab_tonghop.truoc_khi_ghi = self._truoc_khi_tao_tonghop
        self.tabs = QTabWidget()
        self._con = ((self.tab_petrolimex, "PETROLIMEX"), (self.tab_nldacap, "NLDACAP"), (self.tab_tonghop, "TONGHOP"))
        self.tab_canh_bao = CanhBaoFile(model, (self.tab_petrolimex, self.tab_nldacap))
        for w, ten in self._con:
            self.tabs.addTab(w, ten)
        self.tabs.addTab(self.tab_canh_bao, "CẢNH BÁO")
        self.tab_canh_bao.mo.connect(self._toi_canh_bao)
        self.tab_canh_bao.so_luong_doi.connect(lambda n: self.tabs.setTabText(3, f"CẢNH BÁO ({n})" if n else "CẢNH BÁO"))
        root.addWidget(self.tabs, 1)

        for w in (self.tab_petrolimex, self.tab_nldacap):
            w.da_sua.connect(self._ten_tab)
        for w, _ten in self._con:
            w.da_ghi.connect(self._on_da_ghi)
        self._da_nap = False  # kiểm tra file mất ~1 giây - để tới lúc mở tab

    def showEvent(self, event):
        if not self._da_nap:
            self._nap_file()
        super().showEvent(event)

    # ---------------- file ----------------
    def _nap_file(self):
        """Kiểm tra file đang chọn, giao cho 3 tab con (bỏ phần chưa ghi)."""
        self._da_nap = True
        self._path = so.file_dang_dung()
        if self._path is None:
            self._loi = ["Không tìm thấy thư mục DuLieuGTCC (phải nằm cùng cấp với thư mục phần mềm)."]
        else:
            self._loi = so.kiem_tra_file(self._path)
        dung_duoc = None if self._loi else self._path
        self.tab_petrolimex.dat_file(dung_duoc)
        self.tab_nldacap.dat_file(dung_duoc)
        self.tab_tonghop.dat_file(dung_duoc)
        self.tab_canh_bao.refresh()
        self._ve_ten_file()
        self._ten_tab()

    def _ve_ten_file(self):
        mac_dinh = so.la_file_mac_dinh()
        self.btn_mac_dinh.setEnabled(not mac_dinh)
        self._chu_ky = None
        if self._path is None:
            self.lbl_file.setText(f"<span style='color:#b3261e'>{self._loi[0]}</span>")
            return
        goc, dien = so.main_file(), so.dich_ghi(self._path)
        da_dien = self._path != goc
        self.btn_lam_lai.setEnabled(da_dien and goc.is_file())
        loai = "file mặc định" if mac_dinh else "file bạn đã chọn"
        txt = (f"File gốc ({loai}, app không sửa): <b>{html.escape(goc.name)}</b><br>"
               f"File đã điền: <b>{html.escape(dien.name)}</b>")
        if self._path.is_file():
            self._chu_ky = so.chu_ky(self._path)
        if da_dien:
            txt += f" - lưu lần cuối {datetime.fromtimestamp(self._path.stat().st_mtime):%d/%m/%Y %H:%M}"
            if goc.is_file() and goc.stat().st_mtime > self._path.stat().st_mtime:
                txt += ("<br><span style='color:#8a6100'>File gốc vừa được sửa sau lần lưu này - phần mới trong file "
                        "gốc CHƯA có trong file đã điền.</span>")
        elif goc != dien:
            txt += " (chưa có - app tạo khi bạn ghi lần đầu)"
        txt += f"<br>{html.escape(str(goc.parent))}"
        if not so.trong_kho_du_lieu(self._path):
            txt += ("<br><span style='color:#8a6100'>File nằm ngoài thư mục DuLieuGTCC nên không tự gửi sang "
                    "máy khác.</span>")
        if self._loi:
            txt += "<br><span style='color:#b3261e'>Không dùng được file này: " + "<br>".join(
                html.escape(x) for x in self._loi) + "</span>"
        self.lbl_file.setText(txt)

    def _chon_file(self):
        start = str(self._path.parent) if self._path else ""
        path, _ = QFileDialog.getOpenFileName(self, "Chọn file sổ cấp xăng", start, "Excel Files (*.xlsx)")
        if path:
            self._doi_file(path)

    def _doi_file(self, path):
        if path is not None:
            loi = so.kiem_tra_file(path)
            if loi:
                QMessageBox.warning(
                    self, "File không đúng mẫu",
                    "Vẫn dùng file cũ. File vừa chọn không dùng được:\n\n- " + "\n- ".join(loi)
                    + "\n\nFile phải có đủ 3 sheet PETROLIMEX, NLDACAP, TONGHOP (đúng tên) với các cột như file mặc định.")
                return
        if not self.cho_bo_phan_chua_ghi():
            return
        so.set_main_file(path)
        self._nap_file()
        self.file_da_doi.emit()

    def _doc_lai(self):
        if self.cho_bo_phan_chua_ghi():
            th._cache.clear()
            self._nap_file()

    def _lam_lai(self):
        nut = QMessageBox.StandardButton
        if QMessageBox.question(
                self, "Điền lại từ file gốc",
                f"Bỏ mọi thứ đã điền trong file:\n{so.dich_ghi(self._path).name}\n\nvà bắt đầu lại từ file gốc? "
                "File đã điền được sao lưu trước khi bỏ.", nut.Yes | nut.No, nut.No) != nut.Yes:
            return
        try:
            so.lam_lai_tu_goc()
        except (so.SoCapXangError, OSError) as e:
            QMessageBox.warning(self, "Không làm lại được", str(e))
            return
        self._nap_file()
        self.so_da_ghi.emit()

    def _mo(self, ham):
        if self._path and self._path.is_file():
            ham(str(self._path))

    def _mo_sao_luu(self):
        folder = so.backup_dir()
        folder.mkdir(parents=True, exist_ok=True)
        os.startfile(str(folder))

    # ---------------- phần chưa ghi ----------------
    def _chua_ghi(self):
        return [(w, ten) for w, ten in self._con[:2] if w.co_sua_tay()]

    def cho_bo_phan_chua_ghi(self):
        """True = không có gì chưa ghi, hoặc người dùng đồng ý bỏ."""
        cho = self._chua_ghi()
        if not cho:
            return True
        nut = QMessageBox.StandardButton
        return QMessageBox.question(
            self, "Còn ô chưa ghi vào file",
            "Có thay đổi chưa ghi vào file:\n" + "\n".join(f"- Sheet {t}: {len(w.dong_doi())} dòng" for w, t in cho)
            + "\n\nBỏ các thay đổi này?", nut.Yes | nut.No, nut.No) == nut.Yes

    def _truoc_khi_tao_tonghop(self):
        """TONGHOP tính từ hóa đơn ĐÃ ghi trong file - còn dở thì nhắc."""
        n = len(self.tab_petrolimex.dong_doi())
        if not n:
            return True
        nut = QMessageBox.StandardButton
        return QMessageBox.question(
            self, "Sheet PETROLIMEX còn dòng chưa ghi",
            f"Sheet PETROLIMEX còn {n} dòng thay đổi chưa ghi vào file - bảng tổng hợp chưa tính các dòng này.\n\n"
            "Vẫn tạo sheet TONGHOP?", nut.Yes | nut.No, nut.No) == nut.Yes

    def _ten_tab(self):
        for w, ten in self._con[:2]:
            n = len(w.dong_doi())
            self.tabs.setTabText(self.tabs.indexOf(w), f"{ten} ({n} chưa ghi)" if n else ten)

    # ---------------- làm mới ----------------
    def _on_da_ghi(self):
        nguon = self.sender()
        self._path = so.file_dang_dung()
        self._ve_ten_file()
        for w, _ten in self._con:
            if w is not nguon:
                w.file_vua_ghi(self._path)
        self.tab_canh_bao.refresh()
        self.so_da_ghi.emit()

    def refresh(self):
        """Khóa/phiếu/file vừa đổi (đồng bộ, tab khác)."""
        if not self._da_nap:
            return
        if self._path is None or self._loi or self._path != so.file_dang_dung() or not self._path.is_file():
            if not self._chua_ghi():
                self._nap_file()  # file có thể vừa được tải về
                return
        elif so.chu_ky(self._path) != self._chu_ky:
            loi = so.kiem_tra_file(self._path)
            if loi and not self._chua_ghi():
                self._nap_file()
                return
            self._ve_ten_file()
        for w, _ten in self._con:
            w.refresh()
        self.tab_canh_bao.refresh()

    def _toi_canh_bao(self, w):
        g = self.tab_petrolimex if w["nguon"].endswith("PETROLIMEX") else self.tab_nldacap
        self.tabs.setCurrentWidget(g)
        g.chi_hien(w["dong"], f"{w['loai']} - {w['ghi']}")

    def mo_canh_bao(self):
        self.tabs.setCurrentWidget(self.tab_canh_bao)
