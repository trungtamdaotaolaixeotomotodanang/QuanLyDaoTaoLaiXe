"""Tab PETROLIMEX - điền 3 cột GV quản lý / Khóa / Số phiếu cho file bảng kê hóa
đơn tải từ Petrolimex (người dùng chọn file + sheet), lưu ra file "- đã điền"
để đưa sếp duyệt. Sếp ký rồi thì "Đưa vào file tổng hợp..." nối các hóa đơn đó
(kèm 3 cột đã điền) vào sheet PETROLIMEX của file sổ, qua tab ĐIỀN FILE.

Bảng điền dùng chung với ĐIỀN FILE - PETROLIMEX (PetrolimexGrid); khác ở chỗ
đọc/ghi file bảng kê (bang_ke_petrolimex) và đối chiếu thêm với file tổng hợp:
số phiếu đã dùng ở đó thì cảnh báo, GV/khóa xe đó từng ghi thì gợi ý.

Xe của bên sát hạch: người dùng chọn/gõ "SH" ở ô Khóa trên bảng (lg.la_sh). Bên khác quản
lý nên không bắt điền GV/Số phiếu và không đưa vào file tổng hợp. App chỉ GỢI Ý
xe nào có thể là SH, không tự đánh dấu (có xe vừa dạy vừa sát hạch)."""
import html
from collections import defaultdict
from datetime import datetime
from pathlib import Path

from PySide6.QtCore import Qt, Signal
from PySide6.QtWidgets import (
    QComboBox,
    QFileDialog,
    QGroupBox,
    QHBoxLayout,
    QLabel,
    QMessageBox,
    QPushButton,
    QVBoxLayout,
    QWidget,
)

import bang_ke_petrolimex as bk
import excel_export
import so_cap_xang as so
import so_cap_xang_logic as lg
import tong_hop_petrolimex as th
import xe_rieng
from dien_file_petrolimex import PetrolimexGrid

_KEY_FILE, _KEY_SHEET = "petrolimex_file", "petrolimex_sheet"
_KEY_AN = "petrolimex_an_nhom"


class BangKeGrid(PetrolimexGrid):
    HANG_NUT_SAT_BANG = True

    def __init__(self, model, parent=None):
        super().__init__(model, parent)
        self.goc, self.sheet, self.dong_tieu_de = None, "", 1
        self._ngoai, self._lich_su = [], {}
        self.btn_ghi.setText("Lưu ra file kết quả")
        self.txt_tim.setPlaceholderText("Tìm theo Số HĐ...")

    def dat_bang_ke(self, goc, path, sheet, dong_tieu_de):
        if (goc, sheet) != (self.goc, self.sheet):
            self.txt_tim.clear()
        self.goc, self.sheet, self.dong_tieu_de = goc, sheet, dong_tieu_de
        self.TIEU_DE = sheet or PetrolimexGrid.TIEU_DE
        self.dat_file(path)

    def _nut_rieng(self, row):
        pass

    def _chu_de_tim(self, t):
        return self._dong(t)["h"]["so_hd"]

    # ---------------- xe sát hạch (SH) ----------------
    def _kiem_tra_dong(self, r):
        f = r["final"]
        if not lg.la_sh(f["khoa"]):
            super()._kiem_tra_dong(r)
            return
        f["khoa"] = lg.KHOA_SH
        if r["auto"].get("gv") and r["auto"]["gv"] == f["gv"]:
            f["gv"] = r["auto"]["gv"] = ""  # GV app đoán theo phân công đào tạo
        r["chk_muc"], r["chk_dong"] = {}, lg.MUC_OK
        r["chk_notes"] = ["Xe sát hạch (SH) - bên khác quản lý, không đưa vào file tổng hợp."]

    def _kiem_tra_cheo(self):
        super()._kiem_tra_cheo()
        for r in self._rows:
            if lg.la_sh(r["final"]["khoa"]):
                r["cheo_muc"], r["cheo_notes"] = {}, []

    def _tom_tat_them(self):
        sh = [r for r in self._rows if lg.la_sh(r["final"]["khoa"])]
        if not sh:
            return ""
        lit = sum(map(self.lit_cua, sh))
        con = sum(map(self.lit_cua, self._rows)) - lit
        return f" Sát hạch (SH): {len(sh)} hóa đơn, {lit:,.0f} lít; còn lại: {len(self._rows) - len(sh)} hóa đơn, {con:,.0f} lít."

    def nap(self, giu_lai=None):
        self._lan_dau = False  # file mới: điền từ dòng đầu, không nhảy xuống cuối như sổ tổng hợp
        return super().nap(giu_lai)

    def _file_dung(self):
        return bk.file_dang_dung(self.goc)

    def _doc_hoa_don(self, path):
        hd = th.load_petrolimex(path, self.sheet, self.dong_tieu_de)
        try:
            tong_hop = th.load_petrolimex(so.file_dang_dung())
        except Exception:  # không có/không đọc được file tổng hợp: vẫn điền được
            tong_hop = []
        cua_minh = {h["ma_tc"] for h in hd if h["ma_tc"]}
        self._ngoai = [
            {"xe": h["xe"], "ngay": h["ngay"], "ngay_sai": h["ngay_sai"], "dong": f"{h['dong']} (file tổng hợp)",
             "khoa": h["khoa"], "so_phieu": h["so_phieu"]}
            for h in tong_hop if h["ma_tc"] not in cua_minh]
        self._lich_su = defaultdict(dict)  # xe -> {(gv, khóa): ngày đổ gần nhất}
        for h in tong_hop:
            if not h["ngay_sai"] and h["xe"] and h["bsx"].upper() != "CAN/PHUY" and h["ma_tc"] not in cua_minh:
                d = self._lich_su[h["xe"]]
                k = (h["gv"], h["khoa"])
                d[k] = max(d.get(k, h["ngay"]), h["ngay"])
        return hd

    def _dong_ngoai(self):
        return self._ngoai

    def _goi_y_dong(self, r, key):
        out = super()._goi_y_dong(r, key)
        if key == "so_phieu" or xe_rieng.ten_cua(r["h"]["bsx"]):
            return out
        gvn = th._name_key(r["final"]["gv"])
        co = {th._name_key(x[0]) for x in out}
        for (gv, khoa), ngay in sorted(self._lich_su.get(r["h"]["xe"], {}).items(), key=lambda x: x[1], reverse=True):
            v = gv if key == "gv" else khoa
            if not v or th._name_key(v) in co or (key == "khoa" and gvn and th._name_key(gv) != gvn):
                continue
            co.add(th._name_key(v))
            out.append((v, f"{v}  (file tổng hợp ngày {ngay:%d/%m/%Y}: {gv} - {khoa})", True))
        if key == "khoa":  # xe không khớp khóa nào: nhiều khả năng là xe sát hạch
            out.append((lg.KHOA_SH, "SH  (xe sát hạch - bên khác quản lý)", not out))
        # Xe không có trong phân công: gõ vài chữ để tìm trong mọi GV/khóa
        # đang học vào ngày hóa đơn.
        for gv, khoa in self._dang_hoc(r["h"]):
            v = gv if key == "gv" else khoa
            if th._name_key(v) in co or (key == "khoa" and gvn and th._name_key(gv) != gvn):
                continue
            co.add(th._name_key(v))
            out.append((v, f"{v}  (khác xe phân công)" if key == "gv" else f"{v}  ({gv}, khác xe phân công)" if gvn else v))
        return out

    def _dang_hoc(self, h):
        """-> [(GV, khóa)] đang học vào ngày hóa đơn, xếp theo tên GV."""
        if h["ngay_sai"]:
            return []
        out = set()
        for c in self.model.courses:
            tu, den = th._to_date(c.get("tu_ngay")), th._to_date(c.get("den_ngay"))
            if tu and den and tu <= h["ngay"] <= den:
                out.update((g["giao_vien"], c.get("lop", "")) for g in c.get("groups", []) if g.get("giao_vien"))
        return sorted(out, key=lambda x: (th._name_key(x[0]), x[1]))

    def _ghi_file(self, doi):
        n, bak = bk.ghi(self._path, self.sheet, self.dong_tieu_de, {r["dong"]: r["final"] for r in doi})
        return f"Đã lưu 3 cột GV quản lý / Khóa / Số phiếu ({n} dòng).", bak


class PetrolimexTab(QWidget):
    da_ghi = Signal()
    da_sua = Signal()
    dua_vao_tong_hop = Signal(str)  # đường dẫn file kết quả

    def __init__(self, model, parent=None):
        super().__init__(parent)
        self._sheets = {}
        self._loi = ""
        self._da_nap = False
        root = QVBoxLayout(self)
        box = QGroupBox("File bảng kê hóa đơn Petrolimex")
        # Nhóm ẩn/hiện được: tên file, hàng nút, chú thích màu, dòng tổng kết. Ẩn
        # thì còn 1 dòng tên file + nút Hiện; có lỗi file thì luôn hiện (_ve_nhom).
        ngoai = QVBoxLayout(box)
        dau = QHBoxLayout()
        self.lbl_gon = QLabel("")
        self.lbl_gon.setWordWrap(True)
        dau.addWidget(self.lbl_gon, 1)
        self.btn_an = QPushButton("")
        self.btn_an.clicked.connect(self._doi_an_nhom)
        dau.addWidget(self.btn_an, 0, Qt.AlignmentFlag.AlignTop)
        ngoai.addLayout(dau)
        self.nhom = QWidget()
        self.nhom.setObjectName("nhomPetrolimex")
        self.nhom.setStyleSheet("#nhomPetrolimex { background: transparent; }")
        ngoai.addWidget(self.nhom)
        lf = QVBoxLayout(self.nhom)
        lf.setContentsMargins(0, 0, 0, 0)
        self.lbl_file = QLabel("")
        self.lbl_file.setWordWrap(True)
        self.lbl_file.setTextInteractionFlags(Qt.TextInteractionFlag.TextSelectableByMouse)
        dau.insertWidget(0, self.lbl_file, 1)
        row = QHBoxLayout()
        b_chon = QPushButton("Chọn file...")
        b_chon.clicked.connect(self._chon_file)
        row.addWidget(b_chon)
        row.addWidget(QLabel("Sheet:"))
        self.cb_sheet = QComboBox()
        self.cb_sheet.setMinimumWidth(180)
        self.cb_sheet.activated.connect(self._chon_sheet)
        row.addWidget(self.cb_sheet)
        b_doc = QPushButton("Đọc lại")
        b_doc.clicked.connect(self._doc_lai)
        b_mo = QPushButton("Mở file bằng Excel")
        b_mo.clicked.connect(lambda: self._mo(excel_export.open_file))
        b_tm = QPushButton("Mở thư mục")
        b_tm.clicked.connect(lambda: self._mo(excel_export.open_folder))
        self.btn_dua = QPushButton("Đưa vào file tổng hợp...")
        self.btn_dua.setToolTip("Sau khi sếp ký: thêm các hóa đơn này, kèm 3 cột đã điền, vào sheet PETROLIMEX của "
                                "file tổng hợp (bỏ qua hóa đơn đã có và xe sát hạch SH). App hỏi lại trước khi ghi.")
        self.btn_dua.clicked.connect(self._dua_vao)
        for b in (b_doc, b_mo, b_tm, self.btn_dua):
            row.addWidget(b)
        row.addStretch(1)
        lf.addLayout(row)
        root.addWidget(box)
        self.grid = BangKeGrid(model)
        for lbl in (self.grid.lbl_huong_dan, self.grid.lbl_tom_tat):
            self.grid.layout().removeWidget(lbl)
            lf.addWidget(lbl)
        self._ve_nhom()
        self.grid.da_ghi.connect(self._on_da_ghi)
        self.grid.da_sua.connect(self.da_sua)
        root.addWidget(self.grid, 1)

    def showEvent(self, event):
        if not self._da_nap:
            self._nap()
        super().showEvent(event)

    # ---------------- ẩn/hiện nhóm phía trên ----------------
    def _doi_an_nhom(self):
        so._settings().setValue(_KEY_AN, int(not self.nhom.isHidden()))
        self._ve_nhom()

    def _ve_nhom(self):
        an = str(so._settings().value(_KEY_AN, 0)) == "1" and not self._loi
        self.nhom.setHidden(an)
        self.lbl_file.setHidden(an)
        self.lbl_gon.setHidden(not an)
        self.btn_an.setText("Hiện ▼" if an else "Ẩn ▲")
        self.btn_an.setEnabled(not self._loi)
        self.btn_an.setToolTip("Hiện lại thông tin file, các nút và chú thích." if an
                               else "Ẩn thông tin file, các nút và chú thích để bảng rộng hơn (app tự nhớ).")

    # ---------------- file / sheet ----------------
    def _goc(self):
        chon = str(so._settings().value(_KEY_FILE, "") or "")
        return Path(chon) if chon else bk.file_moi_nhat()

    def _nap(self):
        """Đọc file đang chọn (bỏ phần chưa lưu)."""
        self._da_nap = True
        goc, self._sheets, self._loi = self._goc(), {}, ""
        path = bk.file_dang_dung(goc) if goc else None
        if path is None:
            self._loi = "Chưa có file - bấm Chọn file..."
        elif not path.is_file():
            self._loi = "Không thấy file này nữa - bấm Chọn file..."
        else:
            try:
                self._sheets = bk.cac_sheet(path)
            except Exception as e:  # file người dùng chọn - hỏng kiểu gì cũng chỉ báo
                self._loi = f"Không đọc được file: {e}"
        nho = str(so._settings().value(_KEY_SHEET, "") or "")
        sheet = nho if nho in self._sheets else next((s for s, d in self._sheets.items() if d), next(iter(self._sheets), ""))
        self.cb_sheet.clear()
        self.cb_sheet.addItems(list(self._sheets))
        self.cb_sheet.setCurrentText(sheet)
        dong = self._sheets.get(sheet)
        if sheet and not dong:
            self._loi = (f"Sheet \"{sheet}\" không phải bảng kê hóa đơn (cần các cột Ngày HĐ, Hàng hóa dv, Số lượng, "
                         "Mã tra cứu, BSX) - chọn sheet khác.")
        self.grid.dat_bang_ke(goc, None if self._loi else path, sheet, dong or 1)
        self._ve_ten_file()
        self.da_sua.emit()

    def _ve_ten_file(self):
        goc = self._goc()
        txt = gon = ""
        if goc:
            gon = f"<b>{html.escape(goc.name)}</b> - sheet {html.escape(self.cb_sheet.currentText())}"
            dien = so.dich_ghi(goc)
            txt = f"File gốc (app không sửa): <b>{html.escape(goc.name)}</b><br>File kết quả: <b>{html.escape(dien.name)}</b>"
            if dien.is_file():
                txt += f" - lưu lần cuối {datetime.fromtimestamp(dien.stat().st_mtime):%d/%m/%Y %H:%M}"
                if goc.is_file() and goc != dien and goc.stat().st_mtime > dien.stat().st_mtime:
                    txt += ("<br><span style='color:#8a6100'>File gốc mới hơn file kết quả - phần mới trong file gốc "
                            "CHƯA có trong file kết quả.</span>")
                    gon += " - <span style='color:#8a6100'>file gốc mới hơn file kết quả, bấm Hiện để xem</span>"
            else:
                txt += " (chưa có - app tạo khi bạn lưu lần đầu)"
            txt += f"<br>{html.escape(str(goc.parent))}"
        if self._loi:
            txt += ("<br>" if txt else "") + f"<span style='color:#b3261e'>{html.escape(self._loi)}</span>"
        self.lbl_file.setText(txt)
        self.lbl_gon.setText(gon)
        self._ve_nhom()
        self.btn_dua.setEnabled(not self._loi)

    def _chon_file(self):
        goc = self._goc()
        path, _ = QFileDialog.getOpenFileName(self, "Chọn file bảng kê hóa đơn Petrolimex",
                                              str(goc.parent) if goc else "", "Excel Files (*.xlsx)")
        if path:
            self.doi_file(path)

    def doi_file(self, path):
        path = Path(path)
        try:
            dung_duoc = any(bk.cac_sheet(path).values())
        except Exception as e:
            QMessageBox.warning(self, "Không đọc được", str(e))
            return
        if not dung_duoc:
            QMessageBox.warning(self, "Không phải bảng kê hóa đơn",
                                "Không sheet nào có đủ các cột Ngày HĐ, Hàng hóa dv, Số lượng, Mã tra cứu, BSX.\n\n"
                                "Vẫn dùng file cũ.")
            return
        if not self.cho_bo_phan_chua_ghi():
            return
        if so.la_file_da_dien(path):  # chọn file kết quả: hiểu là file gốc của nó (nếu còn)
            goc = path.with_name(path.stem[:-len(so.HAU_TO_DA_DIEN)] + path.suffix)
            path = goc if goc.is_file() else path
        st = so._settings()
        st.setValue(_KEY_FILE, str(path))
        st.remove(_KEY_SHEET)
        st.sync()
        self._nap()

    def _chon_sheet(self, *_):
        sheet = self.cb_sheet.currentText()
        if sheet == self.grid.sheet:
            return
        if not self.cho_bo_phan_chua_ghi():
            self.cb_sheet.setCurrentText(self.grid.sheet)
            return
        st = so._settings()
        st.setValue(_KEY_SHEET, sheet)
        st.sync()
        self._nap()

    def _doc_lai(self):
        if self.cho_bo_phan_chua_ghi():
            th._cache.clear()
            self._nap()

    def _mo(self, ham):
        goc = self._goc()
        path = bk.file_dang_dung(goc) if goc else None
        if path and path.is_file():
            ham(str(path))

    # ---------------- ghi ----------------
    def so_dong_chua_ghi(self):
        return len(self.grid.dong_doi())

    def cho_bo_phan_chua_ghi(self):
        """True = không có gì chưa lưu, hoặc người dùng đồng ý bỏ."""
        if not self.grid.co_sua_tay():
            return True
        nut = QMessageBox.StandardButton
        return QMessageBox.question(
            self, "Còn ô chưa lưu", f"Bảng kê Petrolimex còn {self.so_dong_chua_ghi()} dòng chưa lưu ra file kết quả."
            "\n\nBỏ các thay đổi này?", nut.Yes | nut.No, nut.No) == nut.Yes

    def _on_da_ghi(self):
        self._ve_ten_file()
        self.da_ghi.emit()

    def _dua_vao(self):
        path = bk.file_dang_dung(self._goc())
        if self.so_dong_chua_ghi() or not so.la_file_da_dien(path) or not path.is_file():
            QMessageBox.information(self, "Chưa lưu file kết quả",
                                    "Bấm \"Lưu ra file kết quả\" trước, rồi đưa vào file tổng hợp.")
            return
        thieu = sum(1 for r in self.grid._rows if not lg.la_sh(r["final"]["khoa"])
                    and not all(v for k, v in r["final"].items()
                                if k != "khoa" or not lg.khoa_trong_duoc(r["h"]["bsx"], r["cands"])))
        if thieu and not self.grid.hoi("Còn ô trống", f"Còn {thieu} hóa đơn thiếu GV, Khóa hoặc Số phiếu.\n\n"
                                                       "Vẫn đưa vào file tổng hợp?"):
            return
        self.dua_vao_tong_hop.emit(str(path))

    def refresh(self):
        """Khóa/phiếu/file vừa đổi (đồng bộ, tab khác)."""
        if not self._da_nap:
            return
        goc = self._goc()
        if self._loi or (goc and self.grid._path != bk.file_dang_dung(goc)):
            if not self.grid.co_sua_tay():
                self._nap()
                return
        self._ve_ten_file()
        self.grid.refresh()
