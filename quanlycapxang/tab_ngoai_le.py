"""Tab NGOẠI LỆ - xe không có trong phân công chính thức nhưng vẫn được cấp xăng
(xe_rieng.py): xe riêng (A Thanh), xe chỉ dạy nội bộ ở trung tâm.
- Trái: danh sách xe, thêm/sửa/xóa.
- Phải: cấp phiếu KHÔNG cần khóa học + lịch sử của xe đang chọn (phiếu trong app
  và hóa đơn sheet PETROLIMEX).
Phiếu cấp ở đây nằm chung sổ phiếu, có "ngoai_le" = id xe, ma_khoa trống: tính vào
tổng ở TỔNG HỢP CẤP XĂNG, không trừ định mức khóa nào. Muốn trừ định mức của khóa
thì thêm xe vào khóa ở tab KHÓA HỌC rồi cấp ở tab CẤP XĂNG."""
from datetime import date

from PySide6.QtCore import QDate, Qt, Signal
from PySide6.QtWidgets import (
    QAbstractItemView,
    QComboBox,
    QDateEdit,
    QGridLayout,
    QGroupBox,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QMessageBox,
    QPushButton,
    QSplitter,
    QTableWidget,
    QVBoxLayout,
    QWidget,
)

import attach_files
import cap_xang_store
import so_cap_xang as so
import tong_hop_petrolimex as th
import xe_rieng
from excel_filter import SORT_ROLE, SortItem, TableFilter, num_sort_key
from khoa_tay_dialog import combo_go_tim, hoi
from ngoai_le_dialog import XeNgoaiLeDialog
from tab_cap_xang import (
    _GHI_CHU_SO_PHIEU,
    LOAI_SO_THEO_NHIEN_LIEU,
    NHIEN_LIEU_OPTIONS,
    _nhien_lieu_tu_phieu,
    parse_so_luong,
    parse_so_phieu,
)

COT_XE = ["Biển số xe", "Loại", "Giáo viên / người dùng", "Đã cấp (lít)", "Đổ tại cây (lít)", "Ghi chú"]
COT_LS = ["Ngày", "Việc", "Số phiếu", "Người nhận", "Khóa", "Nhiên liệu", "Số lít", "Thành tiền", "Ghi chú"]
_ROLE_ID = Qt.ItemDataRole.UserRole


def _so(v):
    return f"{v:,.0f}".replace(",", ".") if abs(v or 0) >= 1000 else f"{v or 0:g}"


def _bang(cot):
    t = QTableWidget(0, len(cot))
    t.setHorizontalHeaderLabels(cot)
    t.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers)
    t.setSelectionBehavior(QAbstractItemView.SelectionBehavior.SelectRows)
    t.setSelectionMode(QAbstractItemView.SelectionMode.SingleSelection)
    t.verticalHeader().setVisible(False)
    t.setAlternatingRowColors(True)
    return t


def _o(text, key=None, phai=False, ma=None):
    it = SortItem(str(text))
    if key is not None:
        it.setData(SORT_ROLE, key)
    if phai:
        it.setTextAlignment(Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignVCenter)
    if ma:
        it.setData(_ROLE_ID, ma)
    return it


class NgoaiLeTab(QWidget):
    du_lieu_da_doi = Signal()  # phiếu/danh sách xe vừa đổi -> main.py vẽ lại tab khác + đẩy lên

    def __init__(self, model, parent=None):
        super().__init__(parent)
        self.model = model
        self._hoa_don, self._loi_file = [], ""
        self._phieu, self._dang_sua, self._xe_form = {}, None, None
        self._build_ui()

    # ---------------- giao diện ----------------
    def _build_ui(self):
        outer = QVBoxLayout(self)
        lbl = QLabel("Xe không có trong phân công chính thức nhưng vẫn được cấp xăng. Phiếu cấp ở đây <b>không trừ định "
                     "mức khóa nào</b>.")
        lbl.setWordWrap(True)
        outer.addWidget(lbl)
        sp = QSplitter(Qt.Orientation.Horizontal)
        outer.addWidget(sp, 1)

        trai = QGroupBox("Xe ngoại lệ")
        v = QVBoxLayout(trai)
        h = QHBoxLayout()
        self.btn_them = QPushButton("+ Thêm xe...")
        self.btn_sua = QPushButton("Sửa...")
        self.btn_xoa = QPushButton("Xóa")
        for b, ham in ((self.btn_them, self._them_xe), (self.btn_sua, self._sua_xe), (self.btn_xoa, self._xoa_xe)):
            b.clicked.connect(lambda _=False, ham=ham: ham())
            h.addWidget(b)
        h.addStretch(1)
        v.addLayout(h)
        self.tbl_xe = _bang(COT_XE)
        self.tbl_xe.itemSelectionChanged.connect(self._doi_xe)
        self.tbl_xe.cellDoubleClicked.connect(lambda *_: self._sua_xe())
        v.addWidget(self.tbl_xe, 1)
        sp.addWidget(trai)

        phai = QWidget()
        v = QVBoxLayout(phai)
        v.setContentsMargins(0, 0, 0, 0)
        self.box_cap = QGroupBox("Cấp xăng")
        g = QGridLayout(self.box_cap)
        self.ngay = QDateEdit(QDate.currentDate())
        self.ngay.setDisplayFormat("dd/MM/yyyy")
        self.ngay.setCalendarPopup(True)
        self.cb_nguoi = combo_go_tim([])
        self.txt_lop = QLineEdit()
        self.txt_lop.setPlaceholderText("Không bắt buộc")
        self.txt_lop.setToolTip("Tên lớp nội bộ để ghi nhớ - không trừ định mức của khóa.")
        self.cb_nl = QComboBox()
        self.cb_nl.addItems(NHIEN_LIEU_OPTIONS)
        self.cb_so = QComboBox()
        self.cb_nl.currentTextChanged.connect(self._doi_nhien_lieu)
        self._doi_nhien_lieu(self.cb_nl.currentText())
        self.txt_luong = QLineEdit()
        self.txt_luong.setPlaceholderText("vd 2x30 (2 phiếu, mỗi phiếu 30 lít)")
        self.txt_so = QLineEdit()
        self.txt_so.setPlaceholderText("vd 21-22 hoặc 21,22")
        self.txt_so.setToolTip(_GHI_CHU_SO_PHIEU)
        self.txt_ghi_chu = QLineEdit()
        for i, (ten, w) in enumerate((
                ("Ngày cấp", self.ngay), ("Người nhận", self.cb_nguoi), ("Lớp", self.txt_lop), ("Nhiên liệu", self.cb_nl),
                ("Loại sổ", self.cb_so), ("Số lượng", self.txt_luong), ("Số phiếu", self.txt_so),
                ("Ghi chú", self.txt_ghi_chu))):
            r, c = divmod(i, 2)
            g.addWidget(QLabel(ten + ":"), r, c * 2)
            g.addWidget(w, r, c * 2 + 1)
        g.setColumnStretch(1, 1)
        g.setColumnStretch(3, 1)
        h = QHBoxLayout()
        self.btn_cap = QPushButton()
        self.btn_cap.clicked.connect(lambda: self._cap())
        self.btn_huy = QPushButton("Hủy sửa")
        self.btn_huy.clicked.connect(lambda: self._xoa_form())
        h.addWidget(self.btn_cap)
        h.addWidget(self.btn_huy)
        self.lbl_xong = QLabel()
        self.lbl_xong.setStyleSheet("color: #188038; font-weight: 600;")
        h.addWidget(self.lbl_xong)
        h.addStretch(1)
        g.addLayout(h, 4, 0, 1, 4)
        self.lbl_khoa = QLabel()
        self.lbl_khoa.setWordWrap(True)
        g.addWidget(self.lbl_khoa, 5, 0, 1, 4)
        v.addWidget(self.box_cap)

        ls = QGroupBox("Lịch sử cấp và đổ xăng")
        lv = QVBoxLayout(ls)
        h = QHBoxLayout()
        self.lbl_tong = QLabel()
        self.lbl_tong.setWordWrap(True)
        h.addWidget(self.lbl_tong, 1)
        self.btn_sua_phieu = QPushButton("Sửa phiếu")
        self.btn_sua_phieu.clicked.connect(lambda: self._sua_phieu())
        self.btn_xoa_phieu = QPushButton("Xóa phiếu")
        self.btn_xoa_phieu.clicked.connect(lambda: self._xoa_phieu())
        h.addWidget(self.btn_sua_phieu)
        h.addWidget(self.btn_xoa_phieu)
        lv.addLayout(h)
        self.tbl_ls = _bang(COT_LS)
        self.loc_ls = TableFilter(self.tbl_ls)
        self.tbl_ls.itemSelectionChanged.connect(self._ve_nut)
        self.tbl_ls.cellDoubleClicked.connect(lambda *_: self._sua_phieu())
        lv.addWidget(self.tbl_ls, 1)
        v.addWidget(ls, 1)
        sp.addWidget(phai)
        sp.setSizes([660, 740])
        self._xoa_form()

    # ---------------- dữ liệu ----------------
    def refresh(self):
        if self.isVisible():
            self._nap()

    def showEvent(self, event):
        super().showEvent(event)
        self._nap()

    def _nap(self, chon=None):
        try:
            path = th.find_petrolimex_file()
            hd, self._loi_file = (th.load_petrolimex(path) if path else []), ""
        except Exception as e:  # file đang mở dở/hỏng: vẫn hiện phần phiếu
            hd, self._loi_file = [], str(e)
        self._hoa_don = {}
        for h in hd:
            m = xe_rieng.tim(h["bsx"])
            if m:
                self._hoa_don.setdefault(m["id"], []).append(h)
        chon = chon or (self._xe() or {}).get("id")
        records = cap_xang_store.load()["records"]
        ds = xe_rieng.ds()
        self._theo_xe = {m["id"]: xe_rieng.phieu_cua(m, records) for m in ds}
        t = self.tbl_xe
        t.blockSignals(True)
        t.setRowCount(len(ds))
        for r, m in enumerate(ds):
            cap = sum(p.get("so_luong") or 0 for p in self._theo_xe[m["id"]])
            do = sum(h["so_luong"] for h in self._hoa_don.get(m["id"], []))
            xe = so.format_plate(xe_rieng.bien_so_cua(m)) or "(máy này chưa biết)"
            for c, it in enumerate((_o(xe, ma=m["id"]), _o(xe_rieng.TEN_LOAI[m["loai"]]), _o(m["ten"]),
                                    _o(_so(cap), cap, True), _o(_so(do), do, True), _o(m.get("ghi_chu", "")))):
                t.setItem(r, c, it)
        t.resizeColumnsToContents()
        t.clearSelection()
        dong = next((r for r, m in enumerate(ds) if m["id"] == chon), 0 if ds else -1)
        if dong >= 0:
            t.selectRow(dong)
        t.blockSignals(False)
        self._doi_xe()

    def _xe(self):
        r = self.tbl_xe.currentRow()
        it = self.tbl_xe.item(r, 0) if r >= 0 and self.tbl_xe.selectedItems() else None
        return xe_rieng.theo_id(it.data(_ROLE_ID)) if it else None

    def _doi_xe(self):
        m = self._xe()
        self.btn_sua.setEnabled(m is not None)
        self.btn_xoa.setEnabled(m is not None)
        self.box_cap.setEnabled(m is not None)
        if (m or {}).get("id") != self._xe_form:  # vẫn xe đó (vd vừa đồng bộ) thì giữ nguyên chữ đang gõ
            self._xoa_form()
        self._ve_lich_su(m)

    def _ve_lich_su(self, m):
        phieu = self._theo_xe.get(m["id"], []) if m else []
        hd = self._hoa_don.get(m["id"], []) if m else []
        self._phieu = {p["id"]: p for p in phieu}
        rows = [(th._to_date(p.get("ngay_cap")), "Cấp phiếu", p.get("so_phieu", ""), p.get("giao_vien", ""),
                 p.get("lop", ""), p.get("mat_hang", ""), p.get("so_luong") or 0, None, p.get("ghi_chu", ""), p["id"])
                for p in phieu]
        rows += [(None if h.get("ngay_sai") else h["ngay"], "Đổ tại cây", h["so_phieu"], h["gv"], h["khoa"],
                  h["mat_hang"], h["so_luong"], h["tong_tien"], f"HĐ {h['so_hd']}", None) for h in hd]
        rows.sort(key=lambda r: r[0] or date.min, reverse=True)
        t = self.tbl_ls
        t.setSortingEnabled(False)
        t.setRowCount(len(rows))
        for i, (ngay, viec, sp, nguoi, lop, mh, lit, tien, gc, ma) in enumerate(rows):
            for c, it in enumerate((
                    _o(f"{ngay:%d/%m/%Y}" if ngay else "(ngày sai)", ngay.toordinal() if ngay else 0, ma=ma), _o(viec),
                    _o(sp, num_sort_key(sp)), _o(nguoi), _o(lop), _o(mh), _o(_so(lit), lit, True),
                    _o(_so(tien) if tien is not None else "", tien or 0, True), _o(gc))):
                t.setItem(i, c, it)
        t.resizeColumnsToContents()
        self.loc_ls.apply()
        cap, do = sum(p.get("so_luong") or 0 for p in phieu), sum(h["so_luong"] for h in hd)
        self.lbl_tong.setText(
            (f"<b>{m['ten']}</b>: đã cấp <b>{_so(cap)}</b> lít ({len(phieu)} dòng phiếu), đổ tại cây <b>{_so(do)}</b> lít "
             f"({len(hd)} hóa đơn, {_so(sum(h['tong_tien'] for h in hd))} đ)." if m else "Chọn 1 xe ở bên trái.")
            + (f" <span style='color:#b3261e'>Không đọc được file sổ: {self._loi_file}</span>" if self._loi_file else ""))
        lop = [a["lop"] for a in self.model.all_assignments()
               if m and m.get("xe") and attach_files.normalize_plate(a["xe"]) == m["xe"] and a["status"] == "Đang đào tạo"]
        self.lbl_khoa.setText(f"Xe này đang có trong khóa <b>{', '.join(dict.fromkeys(lop))}</b>. Cấp cho khóa đó thì dùng "
                              "tab CẤP XĂNG để trừ đúng định mức." if lop else "")
        self.lbl_khoa.setVisible(bool(lop))
        self._ve_nut()

    # ---------------- danh sách xe ----------------
    def _them_xe(self):
        self._mo_dialog(None)

    def _sua_xe(self):
        if self._xe():
            self._mo_dialog(self._xe())

    def _mo_dialog(self, m):
        d = XeNgoaiLeDialog(self.model, m, self)
        if d.exec():
            self._xe_form = None  # người nhận mặc định có thể đã đổi
            self._nap(d.ket_qua["id"])
            self.du_lieu_da_doi.emit()

    def _xoa_xe(self):
        m = self._xe()
        if not m:
            return
        n = sum(1 for p in self._theo_xe[m["id"]] if p.get("ngoai_le"))
        if not hoi(self, "Xóa xe ngoại lệ", f"Xóa xe của {m['ten']} khỏi danh sách ngoại lệ?\n\nApp sẽ coi đây là xe thường: "
                   "báo biển số lạ nếu xe không có trong phân công."
                   + (f"\n\n{n} dòng phiếu đã cấp vẫn còn ở tab TỔNG HỢP CẤP XĂNG." if n else "")):
            return
        xe_rieng.xoa(m["id"])
        self._nap()
        self.du_lieu_da_doi.emit()

    # ---------------- cấp phiếu ----------------
    def _doi_nhien_lieu(self, ten):
        self.cb_so.clear()
        self.cb_so.addItems(LOAI_SO_THEO_NHIEN_LIEU.get(ten, []))

    def _xoa_form(self):
        """Form trống cho xe đang chọn."""
        m = self._xe()
        self._dang_sua, self._xe_form = None, (m or {}).get("id")
        self.cb_nguoi.clear()
        self.cb_nguoi.addItems(self.model.all_teachers())
        self.cb_nguoi.setCurrentIndex(-1)
        self.cb_nguoi.setEditText(m["ten"] if m else "")
        for w in (self.txt_lop, self.txt_luong, self.txt_so, self.txt_ghi_chu):
            w.clear()
        self.lbl_xong.clear()
        self._ve_nut()

    def _ve_nut(self):
        self.btn_cap.setText("Lưu thay đổi" if self._dang_sua else "Cấp xăng")
        self.btn_huy.setVisible(bool(self._dang_sua))
        p = self._phieu_chon()
        self.btn_sua_phieu.setEnabled(p is not None)
        self.btn_xoa_phieu.setEnabled(p is not None)

    def _phieu_chon(self):
        """Phiếu cấp ở tab này đang chọn (phiếu theo khóa thì sửa ở tab CẤP XĂNG)."""
        r = self.tbl_ls.currentRow()
        it = self.tbl_ls.item(r, 0) if r >= 0 and self.tbl_ls.selectedItems() else None
        p = self._phieu.get(it.data(_ROLE_ID)) if it else None
        return p if p and p.get("ngoai_le") else None

    def _cap(self):
        m = self._xe()
        if not m:
            return
        nguoi = " ".join(self.cb_nguoi.currentText().split())
        luong, sp = self.txt_luong.text().strip(), self.txt_so.text().strip()
        lit, n = parse_so_luong(luong) if luong else (None, None)
        ds = parse_so_phieu(sp)
        loi = ("Chưa ghi người nhận." if not nguoi else
               "Chưa gõ số lượng." if not luong else
               "Số lượng không đúng. Gõ như 2x30 hoặc 30." if not lit or lit <= 0 else
               _GHI_CHU_SO_PHIEU if ds is None else
               f"Số lượng \"{luong}\" là {n} phiếu, nhưng Số phiếu đang gõ {len(ds)} số." if sp and len(ds) != n else "")
        if loi:
            QMessageBox.warning(self, "Chưa cấp được", loi)
            return
        fields = {
            "giao_vien": nguoi, "ma_khoa": "", "lop": self.txt_lop.text().strip(), "xe": m.get("xe") or xe_rieng.NHAN,
            "ngay_cap": self.ngay.date().toString("dd/MM/yyyy"), "so_phieu": sp, "mat_hang": self.cb_nl.currentText(),
            "so_luong": lit, "so_luong_text": luong, "so_phieu_count": n, "ghi_chu": self.txt_ghi_chu.text().strip(),
            "phan_loai_so": self.cb_so.currentText(), "ngoai_le": m["id"],
        }
        sua = self._dang_sua
        if sua:
            cap_xang_store.update_record(sua, fields)
        else:
            cap_xang_store.add_record(fields)
        self._xoa_form()
        self._nap(m["id"])
        self.lbl_xong.setText("✓ Đã lưu thay đổi." if sua else f"✓ Đã cấp {n} phiếu ({_so(lit)} lít).")
        self.du_lieu_da_doi.emit()

    def _sua_phieu(self):
        p = self._phieu_chon()
        if not p:
            return
        self._xoa_form()
        self._dang_sua = p["id"]
        self.ngay.setDate(QDate.fromString(p.get("ngay_cap", ""), "dd/MM/yyyy"))
        self.cb_nguoi.setEditText(p.get("giao_vien", ""))
        self.txt_lop.setText(p.get("lop", ""))
        self.cb_nl.setCurrentText(_nhien_lieu_tu_phieu(p.get("mat_hang", ""), p.get("phan_loai_so", "")))
        self.cb_so.setCurrentText(p.get("phan_loai_so", ""))
        self.txt_luong.setText(p.get("so_luong_text") or _so(p.get("so_luong")))
        self.txt_so.setText(p.get("so_phieu", ""))
        self.txt_ghi_chu.setText(p.get("ghi_chu", ""))
        self._ve_nut()

    def _xoa_phieu(self):
        p = self._phieu_chon()
        if not p or not hoi(self, "Xóa phiếu", f"Xóa phiếu ngày {p.get('ngay_cap')} - {p.get('giao_vien')}, "
                                               f"{_so(p.get('so_luong'))} lít?"):
            return
        cap_xang_store.delete_record(p["id"])
        if self._dang_sua == p["id"]:
            self._xoa_form()
        self._nap()
        self.du_lieu_da_doi.emit()
