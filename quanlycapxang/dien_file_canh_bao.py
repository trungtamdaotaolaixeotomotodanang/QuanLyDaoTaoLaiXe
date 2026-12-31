"""Tab con CẢNH BÁO của tab ĐIỀN FILE: gom mọi chỗ chưa chuẩn của 2 sheet
PETROLIMEX/NLDACAP theo từng kiểu ghi (vd "Le Huỳnh Đức" ở 5 dòng), sửa hàng
loạt theo gợi ý. Sửa ở đây = điền vào bảng của sheet đó, vẫn phải bấm ghi."""
import re

from PySide6.QtCore import Qt, Signal
from PySide6.QtWidgets import QApplication, QLabel, QMessageBox, QPushButton, QVBoxLayout, QWidget

import canh_bao as cb
import so_cap_xang as so
import so_cap_xang_logic as lg
from bang_canh_bao import BangCanhBao

TEN_KHOA = {"gv": "GV", "khoa": "Khóa", "lop": "Khóa", "xe": "Biển số"}


class CanhBaoFile(QWidget):
    mo = Signal(dict)
    so_luong_doi = Signal(int)

    def __init__(self, model, grids, parent=None):
        super().__init__(parent)
        self.model = model
        self.grids = {g.TIEU_DE: g for g in grids}
        self._dirty = True
        v = QVBoxLayout(self)
        hd = QLabel(
            "Mỗi dòng gom các chỗ ghi giống nhau trong file. Chọn 1 hay nhiều cảnh báo rồi bấm <b>Sửa theo gợi ý</b> để "
            "thay hàng loạt (Ctrl+A chọn hết sau khi lọc), hoặc bấm đúp để tới đúng các dòng đó và tự sửa. "
            "Cảnh báo app không chắc thì không có gợi ý sửa.")
        hd.setWordWrap(True)
        v.addWidget(hd)
        self.bang = BangCanhBao("CanhBao_DienFile")
        self.btn_sua = QPushButton("Sửa theo gợi ý")
        self.btn_sua.setObjectName("primary")
        self.btn_sua.clicked.connect(self._sua)
        self.btn_ghi = QPushButton("Ghi vào file")
        self.btn_ghi.clicked.connect(self._ghi)
        self.bang.hang.insertWidget(0, self.btn_sua)
        self.bang.hang.insertWidget(1, self.btn_ghi)
        self.bang.mo.connect(self.mo)
        self.bang.chon_doi.connect(self._ve_nut)
        v.addWidget(self.bang, 1)
        for g in grids:
            g.da_sua.connect(self.danh_dau)

    # ---------------- tính ----------------
    def danh_dau(self):
        """Bảng của 1 sheet vừa đổi."""
        self._dirty = True

    def refresh(self):
        self._dirty = True
        if self.isVisible():
            self.tinh()

    file_vua_ghi = dat_file = lambda self, _path: self.refresh()

    def showEvent(self, event):
        super().showEvent(event)
        if self._dirty or any(g._dirty for g in self.grids.values()):
            self.tinh()

    def tinh(self):
        QApplication.setOverrideCursor(Qt.CursorShape.WaitCursor)
        try:
            for g in self.grids.values():
                if g._dirty and not g._sua_tay:
                    g.nap()
            bc = cb.BoiCanh(self.model)
            items = []
            for ten, g in self.grids.items():
                for r in g._rows:
                    if r.get("xoa"):
                        continue
                    for w in cua_dong(bc, g, r):
                        items.append((f"Sheet {ten}", w, r, r["dong"] or "mới", g.lit_cua(r)))
            ds = cb.gop(items)
        finally:
            QApplication.restoreOverrideCursor()
        self._dirty = False
        self.bang.dat(ds)
        n = self.bang.so_can_sua()
        n_dong = len({id(r) for w in ds if w["muc"] != cb.LUU_Y for r in w["dong"]})
        n_sua = sum(1 for w in ds if w["sua"])
        self.bang.lbl.setText(
            f"{n} cảnh báo cần xem ({n_dong} dòng trong file), {len(ds) - n} lưu ý. {n_sua} cảnh báo có gợi ý sửa." if ds
            else "Không có cảnh báo nào.")
        self._ve_nut()
        self.so_luong_doi.emit(n)

    # ---------------- nút ----------------
    def _ve_nut(self):
        n = sum(1 for w in self.bang.dang_chon() if w["sua"])
        self.btn_sua.setEnabled(n > 0)
        self.btn_sua.setText(f"Sửa theo gợi ý ({n})" if n else "Sửa theo gợi ý")
        cho = sum(len(g.dong_doi()) for g in self.grids.values())
        self.btn_ghi.setEnabled(cho > 0)
        self.btn_ghi.setText(f"Ghi vào file ({cho} dòng)" if cho else "Ghi vào file")

    def _sua(self):
        ds = [w for w in self.bang.dang_chon() if w["sua"]]
        if not ds:
            return
        dong = "\n".join(f"- {w['ghi']}  →  {', '.join(f'{TEN_KHOA[k]}: {v}' for k, v in w['sua'].items())}  "
                         f"({len(w['dong'])} dòng)" for w in ds[:12])
        if len(ds) > 12:
            dong += f"\n... và {len(ds) - 12} cảnh báo khác"
        nut = QMessageBox.StandardButton
        if QMessageBox.question(self, "Sửa theo gợi ý", f"Sửa theo gợi ý của app?\n\n{dong}\n\nChưa ghi vào file - xem lại "
                                "rồi bấm Ghi vào file.", nut.Yes | nut.No) != nut.Yes:
            return
        for ten, g in self.grids.items():
            g.sua_dong([(r, k, v) for w in ds if w["nguon"] == f"Sheet {ten}" for r in w["dong"]
                        for k, v in w["sua"].items()])
        self.tinh()

    def _ghi(self):
        for g in self.grids.values():
            if g.dong_doi():
                g.ghi()
        self.tinh()


def cua_dong(bc, g, r):
    """Mọi cảnh báo của 1 dòng sheet (GV/khóa/xe/ngày + riêng từng sheet)."""
    f, k_khoa = r["final"], "lop" if "lop" in r["final"] else "khoa"
    if "h" in r:
        h = r["h"]
        xe, ngay = h["bsx"], None if h["ngay_sai"] else h["ngay"]
    else:
        xe, ngay = f["xe"], so._to_date(f["ngay"])
    ten_sua = bool(r["orig"]["gv"]) and r["auto"].get("gv") == f["gv"] and bc.model.ten_chuan(r["orig"]["gv"]) == f["gv"] != r["orig"]["gv"]
    auto = {ten for ten, k in (("gv", "gv"), ("khoa", k_khoa))
            if r["auto"].get(k) and r["auto"][k] == f[k] and f[k] != r["orig"][k]}
    if ten_sua:
        auto.discard("gv")
    out = cb.cua_dong_so(bc, f["gv"], f[k_khoa], xe, ngay, r["cands"], auto)
    for w in out:
        sua = {k_khoa if k == "khoa" else k: v for k, v in w["sua"].items()}
        w["sua"] = {k: v for k, v in sua.items() if k in f}  # ô gốc của hóa đơn thì không sửa
    if ten_sua:
        out.append(cb._cb(cb.LUU_Y, "App sửa tên GV", r["orig"]["gv"], f["gv"], "Tên chỉ sai dấu hoặc đảo chữ, khớp đúng 1 "
                          "giáo viên trong danh sách. Bấm ghi/lưu thì file có tên chuẩn."))
    da = {"gv", k_khoa}
    if "h" in r and r["h"]["ngay_sai"]:
        out.append(cb._cb(cb.LOI, "Ngày sai", f"{r['h']['ngay']:%d/%m/%Y}", "", "Ô Ngày HĐ gõ thiếu nên Excel hiểu sai - sửa "
                          "ngày trong Excel."))
    ghi_so = {"so_phieu": "số phiếu", "ngay": "ngày cấp", "xe": "biển số", "so_luong": "số lượng"}
    for k, ten in ghi_so.items():
        muc = r["muc"].get(k, lg.MUC_OK)
        da.add(k)
        if muc in (lg.MUC_OK, lg.MUC_TU_DIEN):
            continue
        if muc == lg.MUC_THIEU:
            out.append(cb._cb(muc, f"Thiếu {ten}", "(trống)", "", "Điền theo tờ phiếu."))
        elif k == "so_phieu":
            # Câu giải thích có số dòng riêng từng dòng nên không gộp được.
            ly_do = " ".join([*(n for n in r["chk_notes"] if n.startswith("Số phiếu")), *r.get("cheo_notes", [])])
            loai = ("Số phiếu không đúng" if "không phải số" in ly_do else
                    "Số phiếu trùng" if re.search(r"đã ghi ở dòng|Trùng xe", ly_do) else "Số phiếu khác phiếu trong app")
            out.append(cb._cb(muc, loai, f"{f['so_phieu']} - xe {xe}, {f[k_khoa]}", "", ly_do))
        else:
            out.append(cb._cb(muc, f"Sai {ten}", f[k], "", "Gõ ngày dạng 15/09/2026." if k == "ngay"
                              else "Gõ số lít, vd 30 hoặc 2x30."))
    if not any(w["muc"] != cb.LUU_Y for w in out) and r["row_muc"] in (lg.MUC_LOI, lg.MUC_CANH_BAO, lg.MUC_THIEU):
        # Xe thay thế: tab của sheet tô vàng, ở đây chỉ là lưu ý.
        if not any(w["loai"] == "Xe thay thế" for w in out):
            out.append(cb._cb(r["row_muc"], "Khác", f"{f['gv']} - xe {xe}, {f[k_khoa]}", "", r["note"]))
    return out
