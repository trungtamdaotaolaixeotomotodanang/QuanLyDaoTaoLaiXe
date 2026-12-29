"""Tab con NLDACAP của tab ĐIỀN FILE: sổ phiếu cấp xăng, mỗi phiếu 1 dòng.
- Khung "Thêm phiếu nhanh": gõ ngày + biển số là app điền GV/Khóa; gõ khoảng
  số phiếu (21-25) là ra từng ấy dòng.
- Sửa trực tiếp các dòng đang có; chỉ ghi đúng ô đã sửa, không đụng ô khác.
- Phiếu trong app và sheet này là 2 sổ riêng: "Thay sheet bằng phiếu trong
  app" (ghi đè) và "Nhập phiếu vào app" (qua ExportPhieuPanel) để chuyển qua
  lại khi cần."""
import re
from collections import defaultdict

from PySide6.QtCore import QDate, Qt, Signal
from PySide6.QtWidgets import (
    QComboBox,
    QCompleter,
    QDateEdit,
    QDialog,
    QGroupBox,
    QHBoxLayout,
    QHeaderView,
    QLabel,
    QLineEdit,
    QMessageBox,
    QPushButton,
    QVBoxLayout,
)

import attach_files
import cap_xang_store
import dien_du_lieu_logic as dl
import so_cap_xang as so
import so_cap_xang_logic as lg
import tong_hop_petrolimex as th
from dien_file_grid import DienFileGrid, fmt_so
from excel_filter import num_sort_key

_KHOA = so.PHIEU_COLUMNS


class NldacapGrid(DienFileGrid):
    phieu_app_doi = Signal()  # vừa nhập phiếu từ sheet vào app

    TIEU_DE = so.SHEET_PHIEU
    COLUMNS = ["Dòng", "Số phiếu", "Ngày cấp", "Biển số", "GV quản lý", "Khóa học", "Mặt hàng", "Số lượng",
               "Column1", "Ghi chú", "Phân loại sổ", "Tình trạng", "Ghi chú (app)"]
    EDIT = {i + 1: k for i, k in enumerate(_KHOA)}
    _cac_xe = frozenset()  # chưa có file thì rỗng

    def __init__(self, model, parent=None):
        self._cache_cands = {}
        super().__init__(model, parent)
        # Vài ô ghi cả chục số phiếu - để tự giãn thì cột chiếm nửa màn hình.
        self.tbl.horizontalHeader().setSectionResizeMode(1, QHeaderView.ResizeMode.Interactive)
        self.tbl.setColumnWidth(1, 130)

    # ---------------- khung thêm nhanh ----------------
    def _khung_tren(self, layout):
        box = QGroupBox("Thêm phiếu nhanh")
        v = QVBoxLayout(box)
        h = QHBoxLayout()
        self.in_ngay = QDateEdit(QDate.currentDate())
        self.in_ngay.setCalendarPopup(True)
        self.in_ngay.setDisplayFormat("dd/MM/yyyy")
        self.in_xe = QLineEdit()
        self.in_xe.setPlaceholderText("vd 293.25")
        self.in_gv, self.in_khoa, self.in_hang = QComboBox(), QComboBox(), QComboBox()
        for cb in (self.in_gv, self.in_khoa, self.in_hang):
            cb.setEditable(True)
            cb.setInsertPolicy(QComboBox.InsertPolicy.NoInsert)
        self.in_gv.setMinimumWidth(190)
        self.in_khoa.setMinimumWidth(130)
        self.in_hang.addItems(["Xăng", "Dầu 0.5S"])
        self.in_so = QLineEdit()
        self.in_so.setPlaceholderText("vd 21-25 hoặc 21, 22, 30")
        self.in_lit = QLineEdit("30")
        self.in_lit.setMaximumWidth(70)
        self.in_ghi_chu = QLineEdit()
        for ten, w, co in (("Ngày cấp", self.in_ngay, 0), ("Biển số", self.in_xe, 1), ("GV", self.in_gv, 2),
                           ("Khóa", self.in_khoa, 1), ("Mặt hàng", self.in_hang, 0), ("Số phiếu", self.in_so, 1),
                           ("Lít/phiếu", self.in_lit, 0), ("Ghi chú", self.in_ghi_chu, 1)):
            h.addWidget(QLabel(ten + ":"))
            h.addWidget(w, co)
        self.btn_them = QPushButton("Thêm (Enter)")
        self.btn_them.clicked.connect(self._them_phieu)
        h.addWidget(self.btn_them)
        v.addLayout(h)
        self.lbl_them = QLabel("Gõ biển số (hoặc 5 số cuối) - app điền GV và khóa theo ngày cấp. Khoảng số phiếu "
                               "21-25 tạo 5 dòng, mỗi phiếu 1 dòng.")
        self.lbl_them.setWordWrap(True)
        v.addWidget(self.lbl_them)
        layout.addWidget(box)
        self.in_xe.editingFinished.connect(self._doan_gv_khoa)
        self.in_ngay.dateChanged.connect(self._doan_gv_khoa)
        self.in_gv.activated.connect(self._doan_khoa)
        for w in (self.in_xe, self.in_so, self.in_lit, self.in_ghi_chu):
            w.returnPressed.connect(self._them_phieu)

    def _nut_rieng(self, row):
        b = QPushButton("Xóa dòng đang chọn")
        b.setToolTip("Đánh dấu xóa (bấm lại để bỏ dấu) - chỉ xóa khỏi sheet khi bấm Ghi vào file.")
        b.clicked.connect(self._xoa_dong)
        row.addWidget(b)
        b = QPushButton("Thay sheet bằng phiếu trong app...")
        b.setToolTip("Ghi đè TOÀN BỘ sheet NLDACAP bằng phiếu đã nhập ở tab CẤP XĂNG.")
        b.clicked.connect(self._thay_bang_app)
        row.addWidget(b)
        b = QPushButton("Nhập phiếu từ Excel vào app...")
        b.setToolTip("Xác thực phiếu trong sheet NLDACAP (hoặc file Excel khác) rồi nhập vào app "
                     "(tab XÁC THỰC & NHẬP PHIẾU cũ).")
        b.clicked.connect(self._nhap_vao_app)
        row.addWidget(b)

    def _bien_so(self):
        """Biển số đầy đủ từ ô nhập (cho gõ 5 số cuối nếu chỉ khớp 1 xe)."""
        t = attach_files.normalize_plate(self.in_xe.text())
        if re.fullmatch(r"\d{4,5}", t):
            khop = {x for x in self._cac_xe if x.endswith(t)}
            if len(khop) == 1:
                return khop.pop()
        return t

    def _doan_gv_khoa(self, *_):
        xe = self._bien_so()
        if not xe:
            return
        self.in_xe.setText(so.format_plate(xe))
        cands = self._cands(self.in_ngay.date().toPython(), xe)
        self._cands_them = cands
        gvs = lg.gv_choices(cands)
        self.in_gv.clear()
        for gt, nhan in gvs:
            self.in_gv.addItem(gt)
            self.in_gv.setItemData(self.in_gv.count() - 1, nhan, Qt.ItemDataRole.ToolTipRole)
        # Nhiều GV thì để trống cho người dùng chọn, không đoán bừa.
        self.in_gv.setCurrentIndex(0 if len(gvs) == 1 else -1)
        if len(gvs) != 1:
            self.in_gv.setEditText("")
        self._doan_khoa()
        cu = next((r["final"]["mat_hang"] for r in reversed(self._rows)
                   if attach_files.normalize_plate(r["final"]["xe"]) == xe and r["final"]["mat_hang"]), "")
        if cu:
            self.in_hang.setEditText(cu)
        if not cands:
            self.lbl_them.setText("Biển số này không thuộc khóa nào vào ngày đã chọn - tự gõ GV và khóa.")
        elif len(gvs) > 1 or self.in_khoa.count() > 1:
            self.lbl_them.setText("Xe này có nhiều khả năng: " + "; ".join(
                f"{c['giao_vien']} - {c['khoa_lop']} ({c['tu_ngay']} - {c['den_ngay']})"
                for c in lg.sort_candidates(cands)) + ". Chọn đúng GV/khóa.")
        else:
            self.lbl_them.setText("Đã điền GV và khóa theo biển số + ngày cấp.")

    def _doan_khoa(self, *_):
        gv = self.in_gv.currentText()
        cands = getattr(self, "_cands_them", [])
        khoas = [gt for gt, _nhan in lg.khoa_choices(cands, gv)]
        self.in_khoa.clear()
        self.in_khoa.addItems(khoas)
        self.in_khoa.setCurrentIndex(0 if len(khoas) == 1 else -1)
        if len(khoas) != 1:
            self.in_khoa.setEditText("")

    def _them_phieu(self):
        if self._path is None:
            return
        loi = None
        xe = self._bien_so()
        try:
            so_phieu = lg.mo_rong_so_phieu(self.in_so.text())
            if not xe:
                loi = "Chưa gõ biển số."
            elif not so_phieu:
                loi = "Chưa gõ số phiếu."
            elif not so.so_lit(self.in_lit.text()):
                loi = "Số lít mỗi phiếu không đúng."
        except ValueError as e:
            loi = str(e)
        if loi:
            self.lbl_them.setText(f"<span style='color:#b3261e'>{loi}</span>")
            return
        moi = []
        for s in so_phieu:
            f = dict.fromkeys(_KHOA, "")
            f.update(so_phieu=s, ngay=self.in_ngay.date().toString("dd/MM/yyyy"), xe=so.format_plate(xe),
                     gv=self.in_gv.currentText().strip(), lop=self.in_khoa.currentText().strip(),
                     mat_hang=self.in_hang.currentText().strip(), so_luong=self.in_lit.text().strip(),
                     ghi_chu=self.in_ghi_chu.text().strip())
            moi.append({"dong": 0, "orig": dict.fromkeys(_KHOA, ""), "final": f, "auto": {}})
        for r in moi:
            self._kiem_tra_dong(r)
        dau = len(self._rows)
        self._sua_tay = True
        self._rows += moi
        self._kiem_tra_cheo()
        self._gop_muc(self._rows)
        for i, r in enumerate(moi):
            t = self.tbl.rowCount()
            self.tbl.insertRow(t)
            self._do_dong(t, dau + i, r)
        self._ve_lai({id(r) for r in self._rows})
        self.tbl.scrollToBottom()
        self.lbl_them.setText(f"Đã thêm {len(moi)} dòng ở cuối bảng ({so.format_plate(xe)}, phiếu "
                              f"{self.in_so.text().strip()}). Nhập xong bấm Ghi vào file.")
        self.in_so.clear()
        self.in_xe.clear()
        self.in_xe.setFocus()

    # ---------------- bảng ----------------
    def _cands(self, ngay, xe):
        key = (ngay, attach_files.normalize_plate(xe))
        if key not in self._cache_cands:
            self._cache_cands[key] = dl.candidates_for_row(self.model, lg.as_datetime(ngay), xe) if ngay else []
        return self._cache_cands[key]

    def _doc_file(self, path):
        self._cache_cands = {}
        self._cac_xe = {attach_files.normalize_plate(g.get("xe", "")) for c in self.model.courses
                        for g in c.get("groups", [])} - {""}
        comp = QCompleter(sorted(so.format_plate(x) for x in self._cac_xe), self.in_xe)
        comp.setFilterMode(Qt.MatchFlag.MatchContains)
        comp.setCaseSensitivity(Qt.CaseSensitivity.CaseInsensitive)
        self.in_xe.setCompleter(comp)
        rows = []
        for d in so.doc_nldacap(path):
            v = {k: d[k] for k in _KHOA}
            rows.append({"dong": d["dong"], "orig": v, "final": dict(v), "auto": {}})
        return rows

    def _khoa_dong(self, r):
        return tuple(r["orig"].values())

    def _kiem_tra_dong(self, r):
        f, muc, notes = r["final"], {}, []
        ngay = so._to_date(f["ngay"])
        r["cands"] = self._cands(ngay, f["xe"])
        chk = dl.check_row(self._matcher, lg.as_datetime(ngay), f["xe"], f["gv"], f["lop"], r["cands"])
        for k, k2 in (("gv", "gv"), ("khoa", "lop")):
            if chk[k + "_auto"]:
                r["auto"][k2] = chk[k]
            f[k2] = chk[k]
            if not f[k2]:
                muc[k2] = lg.MUC_THIEU
            elif k in chk["bad"]:
                muc[k2] = lg.MUC_LOI if chk["muc"] == lg.MUC_LOI else lg.MUC_CANH_BAO
        if ngay is None:
            muc["ngay"] = lg.MUC_LOI if f["ngay"] else lg.MUC_THIEU
            notes.append(f"Ngày cấp '{f['ngay']}' không đúng (gõ dạng 15/09/2026)." if f["ngay"] else "Chưa có Ngày cấp.")
        elif ngay.year < 2020 or ngay.year > 2100:
            muc["ngay"] = lg.MUC_LOI
            notes.append(f"Ngày cấp {f['ngay']} sai năm.")
        if not f["xe"]:
            muc["xe"] = lg.MUC_THIEU
            notes.append("Chưa có Biển số.")
        if not f["so_phieu"]:
            muc["so_phieu"] = lg.MUC_THIEU
            notes.append("Chưa có Số phiếu.")
        elif not all(s.isdigit() for s in lg.tach_so_phieu(f["so_phieu"])):
            muc["so_phieu"] = lg.MUC_CANH_BAO
            notes.append(f"Số phiếu '{f['so_phieu']}' không phải số.")
        if not f["so_luong"]:
            muc["so_luong"] = lg.MUC_THIEU
            notes.append("Chưa có Số lượng.")
        elif so.so_lit(f["so_luong"]) is None:
            muc["so_luong"] = lg.MUC_LOI
            notes.append(f"Số lượng '{f['so_luong']}' không phải số lít.")
        r["chk_muc"], r["chk_dong"] = muc, chk["muc"]
        r["chk_notes"] = notes + [n.replace("Ngày HĐ", "Ngày cấp").replace("ngày HĐ", "ngày cấp") for n in chk["notes"]]

    def _kiem_tra_cheo(self):
        """Cùng xe + khóa + ngày mà trùng số phiếu: dễ là nhập 2 lần."""
        dem = defaultdict(list)
        for r in self._rows:
            f = r["final"]
            r["_trung"] = (attach_files.normalize_plate(f["xe"]), th._norm_lop(f["lop"]), so._to_date(f["ngay"]),
                           f["so_phieu"])
            if f["so_phieu"] and not r.get("xoa"):
                dem[r["_trung"]].append(r)
        for r in self._rows:
            khac = [x for x in dem.get(r["_trung"], ()) if x is not r] if r["final"]["so_phieu"] else []
            r["cheo_muc"] = {"so_phieu": lg.MUC_CANH_BAO} if khac else {}
            r["cheo_notes"] = ["Trùng xe, khóa, ngày và số phiếu với dòng "
                               + ", ".join(str(x["dong"] or "mới") for x in khac) + "."] if khac else []

    def _o_hien(self, r):
        f, ngay = r["final"], so._to_date(r["final"]["ngay"])
        khoa_sap = {"so_phieu": num_sort_key(f["so_phieu"]), "ngay": ngay.toordinal() if ngay else 0,
                    "so_luong": so.so_lit(f["so_luong"]) or 0}
        return [(str(r["dong"]) if r["dong"] else "mới", r["dong"] or 10**7, True)] + [
            (f[k], khoa_sap.get(k), k == "so_luong") for k in _KHOA]

    def _goi_y_dong(self, r, key):
        if key == "gv":
            return lg.gv_choices(r["cands"])
        if key == "lop":
            return lg.khoa_choices(r["cands"], r["final"]["gv"])
        if key == "xe":
            return [(x, x) for x in sorted(so.format_plate(x) for x in self._cac_xe)]
        if key in ("mat_hang", "phan_loai_so"):
            return [(v, v) for v in dict.fromkeys(x["final"][key] for x in reversed(self._rows)) if v]
        return []

    def _tom_tat_them(self):
        lit = sum(so.so_lit(r["final"]["so_luong"]) or 0 for r in self._rows if not r.get("xoa"))
        return f" Tổng {fmt_so(lit)} lít."

    def _xoa_dong(self):
        ts = sorted({i.row() for i in self.tbl.selectedIndexes() if not self.tbl.isRowHidden(i.row())}, reverse=True)
        if not ts:
            QMessageBox.information(self, "Xóa dòng", "Chọn dòng cần xóa trong bảng trước.")
            return
        rows = [self._dong(t) for t in ts]
        xoa = not all(r.get("xoa") for r in rows)
        self._sua_tay = True
        for r in rows:
            r["xoa"] = xoa
        moi = {id(r) for r in rows if not r["dong"]}
        if moi:  # dòng chưa ghi thì bỏ hẳn
            self._rows = [r for r in self._rows if id(r) not in moi]
            self._undo = []  # số thứ tự dòng đã đổi
            self._kiem_tra_cheo()
            self._gop_muc(self._rows)
            with_cuon = self.tbl.verticalScrollBar().value()
            self._do_bang()
            self.tbl.verticalScrollBar().setValue(with_cuon)
        self._ve_lai({id(r) for r in rows})

    def _ghi_file(self, doi):
        sua, them, xoa = {}, [], []
        for r in doi:
            if r.get("xoa"):
                xoa.append(r["dong"])
            elif not r["dong"]:
                them.append(r["final"])
            else:
                sua[r["dong"]] = {k: v for k, v in r["final"].items() if v != r["orig"][k]}
        bak = so.ghi_sua_nldacap(self._path, sua, them, xoa)
        self._lan_dau = True
        return (f"Đã ghi sheet NLDACAP: thêm {len(them)} dòng, sửa {len(sua)} dòng, xóa {len(xoa)} dòng.", bak)

    # ---------------- chuyển qua lại với phiếu trong app ----------------
    def _thay_bang_app(self):
        if self._path is None:
            return
        if self.co_sua_tay():
            QMessageBox.information(self, "Còn ô chưa ghi", "Bấm Ghi vào file (hoặc Đọc lại để bỏ) trước.")
            return
        phieu = cap_xang_store.load()["records"]
        app_lit = sum(p.get("so_luong") or 0 for p in phieu)
        lit = sum(so.so_lit(r["orig"]["so_luong"]) or 0 for r in self._rows)
        if not self.hoi("Thay sheet NLDACAP",
                        f"XÓA {len(self._rows)} dòng ({fmt_so(lit)} lít) đang có trong sheet NLDACAP và thay bằng "
                        f"{len(phieu)} phiếu trong app ({fmt_so(app_lit)} lít)?\n\nBản cũ được sao lưu trước khi ghi."):
            return
        try:
            n, bak = so.ghi_nldacap(self._path, phieu)
        except (so.SoCapXangError, OSError) as e:
            QMessageBox.warning(self, "Không ghi được", str(e))
            return
        self.xong(f"Đã thay sheet NLDACAP bằng {n} phiếu trong app.", bak)

    def _nhap_vao_app(self):
        if self._path is None:
            return
        from export_phieu_panel import ExportPhieuPanel

        dlg = QDialog(self, Qt.WindowType.Window)
        dlg.setWindowTitle("Nhập phiếu từ Excel vào app")
        dlg.setWindowModality(Qt.WindowModality.ApplicationModal)
        dlg.resize(1250, 780)
        panel = ExportPhieuPanel(self.model, self._path.parent, self._path, so.SHEET_PHIEU)
        panel.du_lieu_da_doi.connect(self.phieu_app_doi)
        QVBoxLayout(dlg).addWidget(panel)
        dlg.exec()
        dlg.deleteLater()
