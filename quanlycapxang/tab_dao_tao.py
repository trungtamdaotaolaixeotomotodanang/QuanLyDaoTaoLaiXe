"""Tab ĐÀO TẠO - xem, kiểm tra và sửa các sheet "ĐÀO TẠO ..." của file NHIÊN LIỆU
XĂNG SÁT HẠCH - ĐÀO TẠO.xlsx (số liệu nguồn của phần tổng hợp).

Trên: danh sách sheet kèm số dòng cần sửa; dưới: hóa đơn của sheet đang chọn (hoặc
mọi sheet), dùng chung bảng điền với tab PETROLIMEX. App CHỈ báo + bôi đỏ, không
tự sửa ô nào (kể cả tên GV sai dấu); người dùng sửa rồi lưu ra file "- đã điền"."""
import html
import re
from datetime import datetime
from pathlib import Path

from PySide6.QtCore import Qt, Signal
from PySide6.QtGui import QBrush, QColor
from PySide6.QtWidgets import (
    QAbstractItemView,
    QFileDialog,
    QHBoxLayout,
    QHeaderView,
    QLabel,
    QMessageBox,
    QPushButton,
    QSplitter,
    QTableWidget,
    QTableWidgetItem,
    QVBoxLayout,
    QWidget,
)

import attach_files
import cap_xang_store
import dao_tao_file as df
import dien_du_lieu_logic as dl
import excel_export
import so_cap_xang as so
import so_cap_xang_logic as lg
import tong_hop_petrolimex as th
from bang_ke_petrolimex import file_dang_dung
from dien_file_grid import DienFileGrid, fmt_so
from dien_file_petrolimex import PetrolimexGrid
from excel_filter import num_sort_key
from tab_petrolimex import _TOI_DA_SO_DONG, BangKeGrid

_KEY_FILE = "dao_tao_file"
_KEY_AN = "dao_tao_an_sheet"
_BIEN_SO_RE = re.compile(r"\d{2}[A-Z]{1,2}\d{4,5}")
_CHU_THICH = ("App chỉ báo, <b>không tự sửa</b>: <span style='background:#f19999'>đỏ</span> = cần sửa, "
              "<span style='background:#fff3b0'>vàng</span> = xem lại, đúng rồi thì để nguyên. Lý do hiện ở dưới bảng.")
_CACH_GO = ("Sửa được Ngày HĐ, BSX, GV, Khóa, Số phiếu: gõ thẳng vào ô, Enter xuống dòng dưới.\nCtrl+D chép ô trên cùng "
            "xuống các ô đang chọn, Ctrl+V dán cả vùng từ Excel, Ctrl+Z hoàn tác, F4 tới ô trống kế tiếp.")


class DaoTaoGrid(BangKeGrid):
    TIEU_DE = "ĐÀO TẠO"
    COLUMNS = ["Dòng", "Sheet", "Ngày HĐ", "Số HĐ", "Hàng hóa", "Giá", "Số lượng", "Tổng tiền", "Mã tra cứu", "BSX",
               "GV quản lý", "Khóa", "Số phiếu"]
    EDIT = {2: "ngay", 9: "bsx", 10: "gv", 11: "khoa", 12: "so_phieu"}

    def __init__(self, model, parent=None):
        super().__init__(model, parent)
        self.sheets, self.bo_qua = [], []
        self.sheet_chon = ""  # "" = mọi sheet
        self.txt_tim.setPlaceholderText("Tìm biển số, giáo viên, khóa, số phiếu, số HĐ...")
        # Chú thích + tổng kết chung 1 hàng cho bảng được cao hơn.
        self.lbl_huong_dan.setText(_CHU_THICH)
        self.lbl_huong_dan.setToolTip(_CACH_GO)
        self.tbl.setToolTip(_CACH_GO)
        lay = self.layout()
        vt = lay.indexOf(self.lbl_huong_dan)
        hang = QHBoxLayout()
        for lbl in (self.lbl_tom_tat, self.lbl_huong_dan):
            lay.removeWidget(lbl)
            hang.addWidget(lbl, 1)
        lay.insertLayout(vt, hang)

    def dat_file_goc(self, goc, path):
        self.goc = goc
        self.sheets, self.bo_qua = [], []
        self.dat_file(path)

    def _nut_rieng(self, row):
        self.btn_dua = QPushButton("Đưa sang file tổng hợp...")
        self.btn_dua.setToolTip("Chép ô đã sửa ở đây sang sheet PETROLIMEX của file tổng hợp và thêm hóa đơn chưa có, để "
                                "TONGHOP tính theo. App hỏi lại trước khi ghi; file gốc giữ nguyên.")
        row.addWidget(self.btn_dua)

    def viec_dua_sang(self, goc):
        """-> (sua, them, so_giu): sua/them như so.dua_dao_tao; so_giu = hóa đơn hai
        bên khác nhau nhưng không chép. Chỉ chép ô người dùng ĐÃ SỬA so với file
        gốc: ô không ai sửa ở đây mà khác thì có thể bên kia đã được sửa đúng.
        Ô trống không đè lên ô có chữ."""
        goc_cu = {}
        if goc != self._path and goc.is_file():
            goc_cu = {(h["sheet"], h["ma_tc"]): h for s in df.doc(goc)[0] for h in s["hoa_don"]}
        tong_hop = {h["ma_tc"]: h for h in th.load_petrolimex(so.file_dang_dung()) if h["ma_tc"]}
        sua, them, giu = {}, [], 0
        for r in self._rows:
            h, f = r["h"], r["final"]
            cu = tong_hop.get(h["ma_tc"])
            if not h["ma_tc"] or lg.la_sh(f["khoa"]):
                continue
            if cu is None:
                if not h["ngay_sai"]:
                    them.append({**h, **{k: f[k] for k in ("bsx", "gv", "khoa", "so_phieu")}, "hang": h["mat_hang"],
                                 "ngay": lg.as_datetime(h["ngay"])})
                continue
            g = goc_cu.get((h["sheet"], h["ma_tc"]))
            khac = [k for k in ("bsx", "gv", "khoa", "so_phieu") if self._khac(k, cu[k], f[k])]
            if not h["ngay_sai"] and cu["ngay"] != h["ngay"]:
                khac.append("ngay")
            chep = [k for k in khac if f[k] and g is not None
                    and (g["ngay"] != h["ngay"] if k == "ngay" else self._khac(k, g[k], f[k]))]
            if chep:
                sua[h["ma_tc"]] = {k: lg.as_datetime(h["ngay"]) if k == "ngay" else f[k] for k in chep}
            giu += len(chep) < len(khac)
        return sua, them, giu

    # ---------------- đọc ----------------
    def _doc_file(self, path):
        self.sheets, self.bo_qua = df.doc(path)
        self._phieu_index = lg.PhieuIndex(cap_xang_store.load()["records"])
        hd = [h for s in self.sheets for h in s["hoa_don"]]
        self._so = {h["ma_tc"]: h for h in self._doi_chieu_tong_hop(hd) if h["ma_tc"]}
        self._ky = {s["ten"]: s["ky"] for s in self.sheets}
        rows = []
        for h in hd:
            v = {"ngay": f"{h['ngay']:%d/%m/%Y}", **{k: h[k].strip() for k in ("bsx", "gv", "khoa", "so_phieu")}}
            # "dong" là nhãn: số dòng lặp lại giữa các sheet, ghi chú phải nói rõ sheet nào.
            rows.append({"dong": f"{h['dong']} ({h['sheet'].strip()})", "h": h, "cands": [], "cands_cua": None,
                         "orig": v, "final": dict(v), "auto": {}})
        return rows

    def _khoa_dong(self, r):
        h = r["h"]
        return (h["sheet"], h["ma_tc"], h["so_hd"], h["so_luong"])  # không lấy ô người dùng sửa được

    # ---------------- kiểm tra (không sửa ô nào) ----------------
    def _sua_ten_gv(self, r):
        cu = r["final"]["gv"]
        moi = r["final"]["gv"] = self.model.ten_chuan(cu)  # chỉ để đối chiếu, _kiem_tra_dong trả lại
        return [f"Tên GV ghi '{cu}', app hiểu là '{moi}'."] if moi != cu else []

    def _kiem_tra_dong(self, r):
        h, f = r["h"], r["final"]
        ngay = th._to_date(f["ngay"])
        h["bsx"], h["xe"] = f["bsx"], attach_files.normalize_plate(f["bsx"])
        h["ngay"], h["ngay_sai"] = ngay or h["ngay"], ngay is None or ngay.year < 2000
        nguon = (h["ngay"], h["ngay_sai"], h["xe"])
        if r["cands_cua"] != nguon:
            r["cands_cua"] = nguon
            r["cands"] = [] if h["ngay_sai"] else dl.candidates_for_row(self.model, lg.as_datetime(h["ngay"]), h["bsx"])
        giu = dict(f)
        if lg.la_sh(f["khoa"]):
            r["chk_muc"], r["chk_dong"], r["chk_sua"] = {}, lg.MUC_OK, {"khoa"}
            r["chk_notes"] = ["Khóa ghi SH (sát hạch) nhưng nằm trong sheet ĐÀO TẠO."]
        else:
            PetrolimexGrid._kiem_tra_dong(self, r)
            r["chk_notes"] = [n for n in r["chk_notes"] if not n.startswith("Ô Ngày HĐ ghi sai")]
        f.update(giu)
        r["auto"] = {}
        ky = self._ky.get(h["sheet"])
        if h["ngay_sai"]:
            r["chk_sua"].add("ngay")
            r["chk_notes"].insert(0, f"Ngày HĐ '{f['ngay']}' ghi sai - gõ lại dạng ngày/tháng/năm.")
        elif ky and not ky[0] <= h["ngay"] <= ky[1]:
            r["chk_sua"].add("ngay")
            r["chk_notes"].insert(0, f"Ngày HĐ {f['ngay']} nằm ngoài kỳ của sheet ({ky[0]:%d/%m} - {ky[1]:%d/%m/%Y}).")
        if h["bsx"].upper() != "CAN/PHUY" and not _BIEN_SO_RE.fullmatch(h["xe"]):
            r["chk_sua"].add("bsx")
            r["chk_notes"].insert(0, f"Biển số '{h['bsx']}' ghi sai." if h["bsx"] else "Chưa có biển số.")

    def _gop_muc(self, rows):
        super()._gop_muc(rows)
        ma, so_hd = {}, {}
        for r in rows:
            ma.setdefault(r["h"]["ma_tc"], []).append(r["dong"])
            so_hd.setdefault(r["h"]["so_hd"], []).append(r["dong"])
        for r in rows:
            h, f, loi, them = r["h"], r["final"], [], []
            # Báo ở bảng này thì dòng SH không cần xét - khóa SH luôn là sai (BangKeGrid bỏ qua).
            if lg.la_sh(f["khoa"]):
                r["muc"]["khoa"] = r["row_muc"] = lg.MUC_LOI
            trung = [d for d in (ma[h["ma_tc"]] if h["ma_tc"] else so_hd[h["so_hd"]]) if d != r["dong"]]
            if trung:
                loi.append(f"Hóa đơn này ghi 2 lần, trùng dòng {', '.join(trung)} - xóa bớt trong Excel.")
            thanh_tien = h["gia"] * h["so_luong"]
            # Dầu nhờn: đơn giá chưa thuế 8%/10%.
            if thanh_tien and min(abs(h["tong_tien"] / thanh_tien - x) for x in (1, 1.08, 1.1)) > 0.001:
                loi.append(f"Tổng tiền {h['tong_tien']:,.0f} khác giá x số lượng = {thanh_tien:,.0f}.")
            cu = self._so.get(h["ma_tc"]) if h["ma_tc"] else None
            r["trong_so"] = cu is not None
            r["khac_so"] = [] if cu is None else [
                f"{ten} '{cu[k] or '(trống)'}'" for k, ten in (("bsx", "BSX"), ("gv", "GV"), ("khoa", "Khóa"), ("so_phieu", "Số phiếu"))
                if self._khac(k, cu[k], f[k])]
            if cu is not None and not h["ngay_sai"] and cu["ngay"] != h["ngay"]:
                r["khac_so"].append(f"Ngày {cu['ngay']:%d/%m/%Y}")
            if r["khac_so"]:
                them.append(f"File tổng hợp (dòng {cu['dong']}) đang ghi khác: {', '.join(r['khac_so'])}.")
            if loi:
                r["row_muc"] = lg.MUC_LOI
            r["note"] = " ".join([*loi, r["note"], *them]).strip()

    @staticmethod
    def _khac(k, a, b):
        if k == "bsx":
            return attach_files.normalize_plate(a) != attach_files.normalize_plate(b)
        if k == "so_phieu":
            return sorted(lg.tach_so_phieu(a)) != sorted(lg.tach_so_phieu(b))
        return th._name_key(a) != th._name_key(b)

    # ---------------- bảng ----------------
    def _o_hien(self, r):
        h, f = r["h"], r["final"]
        return [
            (str(h["dong"]), h["dong"], True), (h["sheet"].strip(), None, False), (f["ngay"], h["ngay"].toordinal(), False),
            (h["so_hd"], None, False), (h["mat_hang"], None, False), (fmt_so(h["gia"]), h["gia"], True),
            (fmt_so(h["so_luong"]), h["so_luong"], True), (fmt_so(h["tong_tien"]), h["tong_tien"], True),
            (h["ma_tc"], None, False), (f["bsx"], None, False), (f["gv"], None, False), (f["khoa"], None, False),
            (f["so_phieu"], num_sort_key(f["so_phieu"]), False),
        ]

    def _to_mau(self, t, r):
        super()._to_mau(t, r)
        if r["h"]["ngay_sai"]:  # BangKeGrid tô cột 1 (ở bảng kia là Ngày HĐ)
            self.tbl.item(t, 1).setBackground(self.tbl.item(t, 0).background())

    def _goi_y_dong(self, r, key):
        if key in ("ngay", "bsx"):
            return []
        return [x for x in super()._goi_y_dong(r, key) if x[0] != lg.KHOA_SH]

    def _chu_de_tim(self, t):
        return DienFileGrid._chu_de_tim(self, t)

    def _hien_dong(self, t):
        r = self._dong(t)
        return (r is None or not self.sheet_chon or r["h"]["sheet"] == self.sheet_chon) and super()._hien_dong(t)

    def chon_sheet(self, ten):
        self.sheet_chon = ten
        self._chi_dong = None
        self.btn_bo_chi.setVisible(False)
        self.tbl.setColumnHidden(1, bool(ten))
        self.filter.apply()
        self.tbl.scrollToTop()
        self._tom_tat()

    def dong_can_sua(self):
        """Dòng cần sửa của sheet đang chọn (nút "Chỉ hiện dòng cần sửa" dùng)."""
        return [r for r in super().dong_can_sua() if not self.sheet_chon or r["h"]["sheet"] == self.sheet_chon]

    def tong_can_sua(self):
        return len(super().dong_can_sua())

    def toi_dong(self, i):
        r = self._rows[i]
        for lan in range(2):
            t = next((t for t in range(self.tbl.rowCount()) if self._dong(t) is r and not self.tbl.isRowHidden(t)), None)
            if t is not None:
                cot = next((c for c, k in self.EDIT.items() if r["muc"][k] == lg.MUC_LOI), 10)
                self.tbl.setCurrentCell(t, cot)
                self.tbl.scrollToItem(self.tbl.item(t, cot), self.tbl.ScrollHint.PositionAtCenter)
                self.tbl.setFocus()
                return
            self.xoa_loc()

    def _tom_tat(self):
        ds = self.dong_can_sua()
        o_dau = f"sheet {html.escape(self.sheet_chon.strip())}" if self.sheet_chon else "mọi sheet"
        if ds:
            vt = {id(r): i for i, r in enumerate(self._rows)}
            txt = f"<b>Còn {len(ds)} dòng cần sửa</b> ở {o_dau}"
            if self.sheet_chon:
                txt += " - dòng số: " + ", ".join(f"<a href='{vt[id(r)]}' style='color:#b3261e'>{r['h']['dong']}</a>"
                                                  for r in ds[:_TOI_DA_SO_DONG]) + (", ..." if len(ds) > _TOI_DA_SO_DONG else "")
            else:
                txt += " - bấm từng sheet ở bảng trên để xem."
            self.lbl_sua.setText(f"<span style='color:#b3261e'>{txt}</span>")
        else:
            self.lbl_sua.setText(f"<b style='color:#1b7a3d'>Không còn dòng nào cần sửa ở {o_dau}.</b>" if self._rows else "")
        self.btn_sua.setVisible(bool(ds))
        DienFileGrid._tom_tat(self)

    def _tom_tat_them(self):
        return f" Tổng {sum(map(self.lit_cua, self._rows)):,.0f} lít."

    def _ghi_file(self, doi):
        sua = {}
        for r in doi:
            sua.setdefault(r["h"]["sheet"], {})[r["h"]["dong"]] = {k: v for k, v in r["final"].items() if v != r["orig"][k]}
        n, bak = df.ghi(self._path, sua)
        return f"Đã lưu {n} dòng đã sửa ở {len(sua)} sheet.", bak


class DaoTaoTab(QWidget):
    da_ghi = Signal()
    da_sua = Signal()
    dua_vao_tong_hop = Signal(object, object, str)  # sua, them (so.dua_dao_tao), câu ghi chú

    COT = ("Sheet", "Kỳ", "Hóa đơn", "Số lít", "Tổng tiền", "Cần sửa", "Xem lại", "Chưa có trong file tổng hợp",
           "Khác file tổng hợp", "Lỗi chung của sheet")

    def __init__(self, model, parent=None):
        super().__init__(parent)
        self._da_nap, self._loi = False, ""
        root = QVBoxLayout(self)
        tach = QSplitter(Qt.Orientation.Vertical)
        tren = QWidget()
        lt = QVBoxLayout(tren)
        lt.setContentsMargins(0, 0, 0, 0)
        row = QHBoxLayout()
        self.lbl_file = QLabel("")
        self.lbl_file.setWordWrap(True)
        row.addWidget(self.lbl_file, 1)
        for chu, ham in (("Chọn file...", self._chon_file), ("Đọc lại", self._doc_lai),
                         ("Mở file bằng Excel", lambda: self._mo(excel_export.open_file)),
                         ("Mở thư mục", lambda: self._mo(excel_export.open_folder))):
            b = QPushButton(chu)
            b.clicked.connect(lambda *_, h=ham: h())
            row.addWidget(b, 0, Qt.AlignmentFlag.AlignTop)
        self.btn_an = QPushButton("")
        self.btn_an.clicked.connect(self._doi_an)
        row.addWidget(self.btn_an, 0, Qt.AlignmentFlag.AlignTop)
        lt.addLayout(row)
        self.tbl_sheet = QTableWidget(0, len(self.COT))
        self.tbl_sheet.setObjectName("tblSheetDaoTao")
        self.tbl_sheet.setHorizontalHeaderLabels(self.COT)
        self.tbl_sheet.verticalHeader().setVisible(False)
        self.tbl_sheet.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers)
        self.tbl_sheet.setSelectionBehavior(QAbstractItemView.SelectionBehavior.SelectRows)
        self.tbl_sheet.setSelectionMode(QAbstractItemView.SelectionMode.SingleSelection)
        self.tbl_sheet.horizontalHeader().setSectionResizeMode(QHeaderView.ResizeMode.ResizeToContents)
        self.tbl_sheet.horizontalHeader().setStretchLastSection(True)
        self.tbl_sheet.setToolTip("Bấm 1 sheet để xem và sửa hóa đơn của sheet đó.")
        self.tbl_sheet.currentCellChanged.connect(self._doi_sheet)
        lt.addWidget(self.tbl_sheet, 1)
        self.lbl_bo_qua = QLabel("")
        self.lbl_bo_qua.setWordWrap(True)
        self.lbl_bo_qua.setStyleSheet("color: #8a6100;")
        lt.addWidget(self.lbl_bo_qua)
        self.grid = DaoTaoGrid(model)
        tach.addWidget(tren)
        tach.addWidget(self.grid)
        tach.setStretchFactor(0, 0)
        tach.setStretchFactor(1, 1)
        tach.setChildrenCollapsible(False)
        root.addWidget(tach)
        self.tach = tach
        self._ve_an()
        self.grid.da_ghi.connect(self._on_da_ghi)
        self.grid.da_sua.connect(self._ve_sheet)
        self.grid.btn_dua.clicked.connect(lambda: self._dua_sang())

    def showEvent(self, event):
        super().showEvent(event)
        if not self._da_nap:
            self._nap()

    # ---------------- ẩn/hiện danh sách sheet ----------------
    def _an(self):
        return str(so._settings().value(_KEY_AN, 0)) == "1"

    def _doi_an(self):
        so._settings().setValue(_KEY_AN, int(not self._an()))
        self._ve_an()

    def _ve_an(self):
        an = self._an()
        self.tbl_sheet.setHidden(an)
        self.lbl_bo_qua.setHidden(an or not self.grid.bo_qua)
        self.btn_an.setText("Hiện danh sách sheet ▼" if an else "Ẩn danh sách sheet ▲")
        self.tach.setSizes([50, 900] if an else [250, 600])

    # ---------------- file ----------------
    def _goc(self):
        chon = str(so._settings().value(_KEY_FILE, "") or "")
        return Path(chon) if chon else df.file_mac_dinh()

    def _nap(self):
        self._da_nap = True
        goc, self._loi = self._goc(), ""
        path = file_dang_dung(goc) if goc else None
        if path is None or not path.is_file():
            self._loi, path = "Không thấy file này - bấm Chọn file...", None
        self.grid.dat_file_goc(goc, path)
        if not self.isVisible():
            self.grid.nap()
        self._ve_ten_file()

    def _ve_ten_file(self):
        goc = self._goc()
        txt = ""
        if goc:
            dien = so.dich_ghi(goc)
            txt = f"File gốc (app không sửa): <b>{html.escape(goc.name)}</b><br>File kết quả: <b>{html.escape(dien.name)}</b>"
            if dien.is_file():
                txt += f" - lưu lần cuối {datetime.fromtimestamp(dien.stat().st_mtime):%d/%m/%Y %H:%M}"
                if goc.is_file() and goc != dien and goc.stat().st_mtime > dien.stat().st_mtime:
                    txt += ("<br><span style='color:#8a6100'>File gốc mới hơn file kết quả - phần mới trong file gốc CHƯA có "
                            "trong file kết quả.</span>")
            else:
                txt += " (chưa có - app tạo khi bạn lưu lần đầu)"
        if self._loi:
            txt += f"<br><span style='color:#b3261e'>{html.escape(self._loi)}</span>"
        self.lbl_file.setText(txt)
        self.lbl_file.setToolTip(str(goc or ""))

    def _chon_file(self):
        goc = self._goc()
        path, _ = QFileDialog.getOpenFileName(self, "Chọn file nhiên liệu đào tạo", str(goc.parent) if goc else "",
                                              "Excel Files (*.xlsx)")
        if path:
            self.doi_file(path)

    def doi_file(self, path):
        path = Path(path)
        try:
            sheets, _bo = df.doc(path)
        except Exception as e:  # file người dùng chọn - hỏng kiểu gì cũng chỉ báo
            QMessageBox.warning(self, "Không đọc được", str(e))
            return
        if not any(s["hoa_don"] for s in sheets):
            QMessageBox.warning(self, "Không có sheet ĐÀO TẠO", "File không có sheet hóa đơn nào tên bắt đầu bằng "
                                                                "\"Đào Tạo\".\n\nVẫn dùng file cũ.")
            return
        if not self.cho_bo_phan_chua_ghi():
            return
        if so.la_file_da_dien(path):  # chọn file kết quả: hiểu là file gốc của nó (nếu còn)
            goc = path.with_name(path.stem[:-len(so.HAU_TO_DA_DIEN)] + path.suffix)
            path = goc if goc.is_file() else path
        so._settings().setValue(_KEY_FILE, str(path))
        self._nap()

    def _doc_lai(self):
        if self.cho_bo_phan_chua_ghi():
            self._nap()

    def _mo(self, ham):
        goc = self._goc()
        path = file_dang_dung(goc) if goc else None
        if path and path.is_file():
            ham(str(path))

    # ---------------- danh sách sheet ----------------
    def _ve_sheet(self):
        """Đếm lại sau mỗi lần nạp/sửa ô. Dòng đầu = mọi sheet."""
        g, t = self.grid, self.tbl_sheet
        theo = {s["ten"]: [] for s in g.sheets}
        for r in g._rows:
            theo[r["h"]["sheet"]].append(r)
        ds = [("", "Tất cả sheet", None, g._rows, "")]
        for s in g.sheets:
            loi = [s["loi"]] if s["loi"] else []
            if s["khong_doc"]:
                loi.append(f"App không đọc được dòng {', '.join(map(str, s['khong_doc']))} (thiếu/sai ngày, mặt hàng, "
                           "giá hoặc số lượng) - sửa trong Excel.")
            if s["tong"]:
                loi.append(s["tong"])
            ds.append((s["ten"], s["ten"].strip(), s["ky"], theo[s["ten"]], " ".join(loi)))
        t.blockSignals(True)
        t.setRowCount(len(ds) if g.sheets else 0)
        for i, (ten, hien, ky, rows, loi) in enumerate(ds if g.sheets else []):
            sua = sum(r["row_muc"] == lg.MUC_LOI for r in rows)
            chu = (hien, f"{ky[0]:%d/%m} - {ky[1]:%d/%m/%Y}" if ky else "", len(rows), f"{sum(map(g.lit_cua, rows)):,.0f}",
                   f"{sum(r['h']['tong_tien'] for r in rows):,.0f}", sua, sum(r["row_muc"] == lg.MUC_CANH_BAO for r in rows),
                   sum(not r["trong_so"] for r in rows), sum(bool(r["khac_so"]) for r in rows), loi)
            for c, v in enumerate(chu):
                it = QTableWidgetItem(str(v))
                if 2 <= c <= 8:
                    it.setTextAlignment(Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignVCenter)
                if (c == 5 and sua) or (c == 9 and loi):
                    it.setBackground(QBrush(QColor("#f19999" if c == 5 else "#fde3e3")))
                if c == 9:
                    it.setToolTip(loi)
                it.setData(Qt.ItemDataRole.UserRole, ten)
                t.setItem(i, c, it)
        chon = next((i for i, d in enumerate(ds) if d[0] == g.sheet_chon), 0)
        if t.rowCount():
            t.setCurrentCell(chon, 0)
        t.blockSignals(False)
        if g.sheet_chon and g.sheet_chon not in theo:  # đổi sang file khác
            g.chon_sheet("")
            return
        self.lbl_bo_qua.setText(
            "Sheet có hóa đơn nhưng tên không bắt đầu bằng \"Đào Tạo\" nên KHÔNG lấy: <b>"
            + ", ".join(map(html.escape, g.bo_qua)) + "</b>. Cần thì đổi tên sheet trong Excel." if g.bo_qua else "")
        self.lbl_bo_qua.setHidden(self._an() or not g.bo_qua)
        self.da_sua.emit()

    def _doi_sheet(self, dong, *_):
        it = self.tbl_sheet.item(dong, 0)
        if it is not None and it.data(Qt.ItemDataRole.UserRole) != self.grid.sheet_chon:
            self.grid.chon_sheet(it.data(Qt.ItemDataRole.UserRole))

    # ---------------- ghi ----------------
    def so_dong_chua_ghi(self):
        return len(self.grid.dong_doi())

    def cho_bo_phan_chua_ghi(self):
        """True = không có gì chưa lưu, hoặc người dùng đồng ý bỏ."""
        if not self.grid.co_sua_tay():
            return True
        nut = QMessageBox.StandardButton
        return QMessageBox.question(
            self, "Còn ô chưa lưu", f"Tab ĐÀO TẠO còn {self.so_dong_chua_ghi()} dòng chưa lưu ra file kết quả."
            "\n\nBỏ các thay đổi này?", nut.Yes | nut.No, nut.No) == nut.Yes

    def _dua_sang(self):
        g = self.grid
        if not g._rows:
            return
        if g.dong_doi():
            QMessageBox.information(self, "Còn ô chưa lưu", "Bấm \"Lưu ra file kết quả\" trước, rồi đưa sang file tổng hợp.")
            return
        try:
            sua, them, giu = g.viec_dua_sang(self._goc())
        except Exception as e:  # file đang mở dở/hỏng/không thấy
            QMessageBox.warning(self, "Không đọc được file tổng hợp", str(e))
            return
        cau_giu = (f"\n\n{giu} hóa đơn hai bên đang ghi khác nhau nhưng ô đó không được sửa ở tab ĐÀO TẠO (hoặc đang trống) "
                   "- giữ nguyên bên file tổng hợp.") if giu else ""
        if not sua and not them:
            QMessageBox.information(self, "Không có gì để đưa sang", "File tổng hợp đã có đủ hóa đơn và các ô đã sửa." + cau_giu)
            return
        ma = {h["ma_tc"] for h in them} | set(sua)
        do = sum(r["row_muc"] == lg.MUC_LOI and r["h"]["ma_tc"] in ma for r in g._rows)
        self.dua_vao_tong_hop.emit(sua, them, cau_giu + (
            f"\n\n⚠ {do} hóa đơn trong số này còn đỏ (cần sửa). Vẫn đưa được, sửa xong bấm nút này lần nữa." if do else ""))

    def _on_da_ghi(self):
        self._ve_ten_file()
        self.da_ghi.emit()

    def refresh(self):
        """Khóa/phiếu/file vừa đổi (đồng bộ, tab khác)."""
        if not self._da_nap:
            return
        goc = self._goc()
        if (self._loi or (goc and self.grid._path != file_dang_dung(goc))) and not self.grid.co_sua_tay():
            self._nap()
            return
        self._ve_ten_file()
        self.grid.refresh()
