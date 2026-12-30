"""Tab PETROLIMEX - điền 3 cột GV quản lý / Khóa / Số phiếu cho file bảng kê hóa
đơn tải từ Petrolimex (người dùng chọn file + sheet), lưu ra file "- đã điền"
để đưa sếp duyệt. Sếp ký rồi thì "Đưa vào file tổng hợp..." nối các hóa đơn đó
(kèm 3 cột đã điền) vào sheet PETROLIMEX của file sổ, qua tab ĐIỀN FILE.

Bảng điền dùng chung với ĐIỀN FILE - PETROLIMEX (PetrolimexGrid); khác ở chỗ
đọc/ghi file bảng kê (bang_ke_petrolimex) và đối chiếu thêm với file tổng hợp:
số phiếu đã dùng ở đó thì cảnh báo, GV/khóa xe đó từng ghi thì gợi ý.

Xe của bên sát hạch: người dùng đánh dấu Khóa = "SH" (lg.la_sh). Bên khác quản
lý nên không bắt điền GV/Số phiếu và không đưa vào file tổng hợp. App chỉ GỢI Ý
xe nào có thể là SH, không tự đánh dấu (có xe vừa dạy vừa sát hạch)."""
import html
from collections import defaultdict
from datetime import datetime
from pathlib import Path

from PySide6.QtCore import Qt, Signal
from PySide6.QtWidgets import (
    QComboBox,
    QCompleter,
    QFileDialog,
    QGroupBox,
    QHBoxLayout,
    QLabel,
    QMessageBox,
    QPushButton,
    QVBoxLayout,
    QWidget,
)

import attach_files
import bang_ke_petrolimex as bk
import excel_export
import so_cap_xang as so
import so_cap_xang_logic as lg
import tong_hop_petrolimex as th
from dien_file_petrolimex import PetrolimexGrid

_TRONG = "(còn trống)"  # mục tìm các dòng chưa điền GV/Khóa
_KEY_FILE, _KEY_SHEET = "petrolimex_file", "petrolimex_sheet"


class BangKeGrid(PetrolimexGrid):
    _dk_tim = ()  # điều kiện của hàng tìm nhanh (xem _dieu_kien_tim)

    def __init__(self, model, parent=None):
        super().__init__(model, parent)
        self.goc, self.sheet, self.dong_tieu_de = None, "", 1
        self._ngoai, self._lich_su = [], {}
        self.btn_ghi.setText("Lưu ra file kết quả")
        self.filter.changed.connect(self._dem_dang_hien)

    def dat_bang_ke(self, goc, path, sheet, dong_tieu_de):
        if (goc, sheet) != (self.goc, self.sheet):
            self.xoa_tim()
        self.goc, self.sheet, self.dong_tieu_de = goc, sheet, dong_tieu_de
        self.TIEU_DE = sheet or PetrolimexGrid.TIEU_DE
        self.dat_file(path)

    def _nut_rieng(self, row):
        pass

    def _khung_tren(self, layout):
        row = QHBoxLayout()
        b = QPushButton("Đánh dấu SH các dòng đang chọn")
        b.setToolTip("Xe sát hạch do bên khác quản lý: ghi Khóa = SH, không cần GV/Số phiếu, không đưa vào file "
                     "tổng hợp. Gõ SH vào ô Khóa cũng được. Ctrl+Z để hoàn tác.")
        b.clicked.connect(self.danh_dau_sh)
        row.addWidget(b)
        b = QPushButton("Đánh dấu SH các xe ngoài phân công...")
        b.setToolTip("Các xe không có trong phân công của khóa nào và chưa từng ghi khóa trong file tổng hợp. "
                     "App hiện danh sách xe để bạn xem trước.")
        b.clicked.connect(self.danh_dau_sh_ngoai_phan_cong)
        row.addWidget(b)
        row.addStretch(1)
        layout.addLayout(row)

        # Hàng tìm nhanh: để người dùng chọn bất kỳ GV/khóa/xe mà kiểm tra lại.
        row = QHBoxLayout()
        self._tim = {}
        for key, nhan, rong in (("gv", "Giáo viên:", 230), ("khoa", "Khóa học:", 160), ("bsx", "Biển số xe:", 160)):
            row.addWidget(QLabel(nhan))
            cb = QComboBox()
            cb.setEditable(True)
            cb.setInsertPolicy(QComboBox.InsertPolicy.NoInsert)
            cb.setFixedWidth(rong)
            cb.completer().setFilterMode(Qt.MatchFlag.MatchContains)
            cb.completer().setCompletionMode(QCompleter.CompletionMode.PopupCompletion)
            cb.lineEdit().setPlaceholderText("Gõ hoặc chọn...")
            cb.currentTextChanged.connect(lambda *_, k=key: self._doi_tim(k))
            self._tim[key] = cb
            row.addWidget(cb)
        self.btn_xoa_tim = QPushButton("Xóa tìm")
        self.btn_xoa_tim.clicked.connect(self.xoa_tim)
        row.addWidget(self.btn_xoa_tim)
        self.lbl_tim = QLabel("")
        self.lbl_tim.setWordWrap(True)  # màn hình nhỏ: xuống dòng, không đẩy rộng cửa sổ
        self.lbl_tim.setStyleSheet("font-weight: 700; color: #1d4ed8;")
        row.addWidget(self.lbl_tim, 1)
        layout.addLayout(row)

    # ---------------- tìm theo GV / khóa / biển số ----------------
    @staticmethod
    def _gia_tri_tim(r, key):
        return r["h"]["bsx"] if key == "bsx" else r["final"][key]

    @staticmethod
    def _chuan_tim(key, text):
        return attach_files.normalize_plate(text) if key == "bsx" else th._name_key(text)

    def _dieu_kien_tim(self, bo_qua=None):
        """-> [(khóa, chữ cần tìm, đúng hẳn?)]. Chọn 1 mục có trong danh sách thì
        khớp đúng mục đó (BK0926 không ra NHBK0926), gõ dở thì khớp 1 phần."""
        out = []
        for key, cb in self._tim.items():
            text = cb.currentText().strip()
            if not text or key == bo_qua:
                continue
            can = "" if text == _TRONG else self._chuan_tim(key, text)
            out.append((key, can, text == _TRONG or any(
                self._chuan_tim(key, self._gia_tri_tim(r, key)) == can for r in self._rows)))
        return out

    def _khop_tim(self, r, dk):
        for key, can, dung_han in dk:
            co = self._chuan_tim(key, self._gia_tri_tim(r, key))
            if co != can if dung_han else can not in co:
                return False
        return True

    def _hien_dong(self, t):
        if not super()._hien_dong(t):
            return False
        r = self._dong(t)
        return r is None or self._khop_tim(r, self._dk_tim)

    def _loc_tim(self):
        self._dk_tim = self._dieu_kien_tim()
        self.filter.apply()

    def _doi_tim(self, key):
        self._nap_muc_tim(tru=key)
        self._loc_tim()

    def xoa_tim(self):
        for cb in self._tim.values():
            cb.blockSignals(True)
            cb.setCurrentIndex(-1)
            cb.clearEditText()
            cb.blockSignals(False)
        self._nap_muc_tim()
        self._loc_tim()

    def _nap_muc_tim(self, tru=None):
        """Danh sách của mỗi ô chỉ gồm mục còn khớp với 2 ô kia."""
        for key, cb in self._tim.items():
            if key == tru:
                continue
            dk = self._dieu_kien_tim(bo_qua=key)
            co = {}
            for r in self._rows:
                if self._khop_tim(r, dk):
                    v = self._gia_tri_tim(r, key)
                    co.setdefault(self._chuan_tim(key, v), v or _TRONG)
            muc = [co[k] for k in sorted(co)]  # "" (còn trống) đứng đầu
            if muc == [cb.itemText(i) for i in range(cb.count())]:
                continue
            text = cb.currentText()
            cb.blockSignals(True)
            cb.clear()
            cb.addItems(muc)
            cb.setCurrentIndex(cb.findText(text) if text else -1)
            cb.setEditText(text)
            cb.blockSignals(False)

    def _dem_dang_hien(self):
        if not self._dk_tim:
            self.lbl_tim.setText("")
            return
        rs = [self._dong(t) for t in self.filter.visible_rows()]
        self.lbl_tim.setText(f"Đang hiện {len(rs)} hóa đơn, {sum(map(self.lit_cua, rs)):,.0f} lít"
                             if rs else "Không có hóa đơn nào khớp")

    def _tom_tat(self):
        super()._tom_tat()
        self._nap_muc_tim()

    # ---------------- xe sát hạch (SH) ----------------
    def danh_dau_sh(self):
        dong = {i.row() for i in self.tbl.selectedIndexes() if not self.tbl.isRowHidden(i.row())}
        if not dong:
            QMessageBox.information(self, "Chưa chọn dòng", "Chọn các dòng của xe sát hạch trong bảng trước.")
            return
        self.sua_dong([(self._dong(t), "khoa", lg.KHOA_SH) for t in sorted(dong)])

    def _co_the_la_sh(self):
        """-> {biển số: [dòng]} xe ngoài phân công, Khóa còn trống."""
        phan_cong = {attach_files.normalize_plate(g.get("xe", "")) for c in self.model.courses for g in c.get("groups", [])}
        co_khoa = {xe for xe, d in self._lich_su.items() if any(k for _gv, k in d)}
        out = {}
        for r in self._rows:
            h = r["h"]
            if (r["final"]["khoa"] or not h["xe"] or h["bsx"].upper() == "CAN/PHUY" or h["xe"] in phan_cong
                    or h["xe"] in co_khoa or h["xe"] in th.XE_SO_TU_DONG):
                continue
            out.setdefault(h["bsx"], []).append(r)
        return out

    def danh_dau_sh_ngoai_phan_cong(self):
        ds = self._co_the_la_sh()
        if not ds:
            QMessageBox.information(self, "Không có xe nào", "Không còn xe ngoài phân công nào đang trống Khóa.")
            return
        n = sum(map(len, ds.values()))
        if self.hoi("Đánh dấu SH", f"{len(ds)} xe ({n} hóa đơn) không có trong phân công của khóa nào:\n\n"
                    + ", ".join(f"{x} ({len(rs)})" for x, rs in sorted(ds.items()))
                    + "\n\nĐánh dấu tất cả là SH? Xe nào không phải sát hạch thì sửa lại ô Khóa sau; Ctrl+Z để hoàn tác hết."):
            self.sua_dong([(r, "khoa", lg.KHOA_SH) for rs in ds.values() for r in rs])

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
        if key == "so_phieu":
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
        lf = QVBoxLayout(box)
        self.lbl_file = QLabel("")
        self.lbl_file.setWordWrap(True)
        self.lbl_file.setTextInteractionFlags(Qt.TextInteractionFlag.TextSelectableByMouse)
        lf.addWidget(self.lbl_file)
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
        self.grid.da_ghi.connect(self._on_da_ghi)
        self.grid.da_sua.connect(self.da_sua)
        root.addWidget(self.grid, 1)

    def showEvent(self, event):
        if not self._da_nap:
            self._nap()
        super().showEvent(event)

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
        txt = ""
        if goc:
            dien = so.dich_ghi(goc)
            txt = f"File gốc (app không sửa): <b>{html.escape(goc.name)}</b><br>File kết quả: <b>{html.escape(dien.name)}</b>"
            if dien.is_file():
                txt += f" - lưu lần cuối {datetime.fromtimestamp(dien.stat().st_mtime):%d/%m/%Y %H:%M}"
                if goc.is_file() and goc != dien and goc.stat().st_mtime > dien.stat().st_mtime:
                    txt += ("<br><span style='color:#8a6100'>File gốc mới hơn file kết quả - phần mới trong file gốc "
                            "CHƯA có trong file kết quả.</span>")
            else:
                txt += " (chưa có - app tạo khi bạn lưu lần đầu)"
            txt += f"<br>{html.escape(str(goc.parent))}"
        if self._loi:
            txt += ("<br>" if txt else "") + f"<span style='color:#b3261e'>{html.escape(self._loi)}</span>"
        self.lbl_file.setText(txt)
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
        thieu = sum(1 for r in self.grid._rows if not lg.la_sh(r["final"]["khoa"]) and not all(r["final"].values()))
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
