"""Tab SỔ CẤP XĂNG - app đọc và cập nhật đúng 1 file sổ chính (xem
so_cap_xang.py):

1. Sheet PETROLIMEX (hóa đơn đổ tại cây xăng): "Thêm hóa đơn mới từ file
   bảng kê..." nối hóa đơn chưa có vào cuối sheet; bảng bên dưới hiện từng
   hóa đơn với 3 cột GV quản lý / Khóa / Số phiếu - app tự điền ô nào đoán
   chắc (xanh), ô còn lại nhấp đúp để chọn trong danh sách gợi ý hoặc gõ tay;
   ô sai tô đỏ, cần xem lại tô vàng, còn thiếu tô cam (lý do ở cột Ghi chú).
   "Ghi vào sổ" ghi 3 cột + Ghi chú (app) lại sheet PETROLIMEX.
2. Sheet NLDACAP: ghi đè bằng phiếu đã cấp trong app.
3. Sheet TONGHOP: ghi đè bằng bảng tổng hợp của app (như tab TỔNG HỢP
   PETROLIMEX), Còn lại = Tổng - Đổ tại cây xăng.
Mỗi lần ghi đều sao lưu bản cũ trước (so_cap_xang.backup) và phát
so_da_ghi để MainWindow đẩy thư mục DuLieuGTCC lên cho máy khác."""
import os
from datetime import datetime

from PySide6.QtCore import Qt, QTimer, Signal
from PySide6.QtGui import QColor
from PySide6.QtWidgets import (
    QComboBox,
    QFileDialog,
    QGroupBox,
    QHBoxLayout,
    QHeaderView,
    QLabel,
    QMessageBox,
    QPushButton,
    QStyle,
    QStyledItemDelegate,
    QTableWidget,
    QVBoxLayout,
    QWidget,
)

import cap_xang_store
import dien_du_lieu_logic as dl
import excel_export
import so_cap_xang as so
import so_cap_xang_logic as lg
import tong_hop_petrolimex as th
from excel_filter import SORT_ROLE, SortItem, TableFilter, num_sort_key
from fast_fill import fast_fill
from style import icon as _icon
from table_expand import add_expand_button

COLUMNS = ["Dòng", "Ngày HĐ", "Số HĐ", "Mặt hàng", "Số lượng", "Tổng tiền", "BSX",
           "GV quản lý", "Khóa", "Số phiếu", "Tình trạng", "Ghi chú (app)"]
(C_DONG, C_NGAY, C_SOHD, C_HANG, C_SL, C_TIEN, C_BSX, C_GV, C_KHOA, C_SP, C_TT, C_NOTE) = range(len(COLUMNS))
_EDIT_COLS = {C_GV: "gv", C_KHOA: "khoa", C_SP: "so_phieu"}

_MAU = {lg.MUC_OK: QColor("#ffffff"), lg.MUC_TU_DIEN: QColor("#dbeafe"), lg.MUC_THIEU: QColor("#fff1dc"),
        lg.MUC_CANH_BAO: QColor("#fff3b0"), lg.MUC_LOI: QColor("#f8d0d0")}
_MAU_CHU = {lg.MUC_LOI: QColor("#b3261e"), lg.MUC_CANH_BAO: QColor("#8a6100"),
            lg.MUC_TU_DIEN: QColor("#1d4ed8"), lg.MUC_THIEU: QColor("#9a4d00"), lg.MUC_OK: QColor("#5b6372")}
# Chỉ ghi màu những ô KHÔNG đúng vào file (ô đúng bỏ màu app tô).
_MUC_FILE = {lg.MUC_TU_DIEN: "tu_dien", lg.MUC_THIEU: "thieu", lg.MUC_CANH_BAO: "canh_bao", lg.MUC_LOI: "loi"}


def _so(v):
    return f"{v:,.2f}".rstrip("0").rstrip(".").replace(",", "\u202f") if v else "0"


def _tien(v):
    return f"{v:,.0f}".replace(",", ".") if v else "0"


class _ChoiceDelegate(QStyledItemDelegate):
    """Ô GV/Khóa/Số phiếu: hộp chọn gõ được, danh sách = gợi ý của dòng."""

    def __init__(self, panel):
        super().__init__(panel)
        self.panel = panel

    def createEditor(self, parent, option, index):
        cb = QComboBox(parent)
        cb.setEditable(True)
        cb.setInsertPolicy(QComboBox.InsertPolicy.NoInsert)
        cb.addItem("", "")
        for value, label in self.panel.choices_for(index.row(), index.column()):
            cb.addItem(label, value)
        if cb.count() > 1:
            QTimer.singleShot(0, cb.showPopup)
        return cb

    def setEditorData(self, editor, index):
        editor.setEditText(index.data() or "")

    def setModelData(self, editor, model, index):
        text = editor.currentText().strip()
        i = editor.findText(text)
        value = editor.itemData(i) if i > 0 else text
        model.setData(index, (value or "").strip())


class SoCapXangPanel(QWidget):
    so_da_ghi = Signal()  # vừa ghi file sổ - MainWindow đẩy DuLieuGTCC lên

    def __init__(self, model, parent=None):
        super().__init__(parent)
        self.model = model
        self._path = None
        self._rows = []     # mỗi hóa đơn 1 dict, xem _load_rows
        self._dirty = True
        self._nguoi_dung_sua = False  # có ô người dùng sửa tay mà chưa ghi
        self._build_ui()

    # ---------------- UI ----------------
    def _build_ui(self):
        root = QVBoxLayout(self)

        box_file = QGroupBox("File sổ cấp xăng (app chỉ đọc và ghi file này)")
        lf = QVBoxLayout(box_file)
        self.lbl_file = QLabel("")
        self.lbl_file.setWordWrap(True)
        self.lbl_file.setTextInteractionFlags(Qt.TextInteractionFlag.TextSelectableByMouse)
        lf.addWidget(self.lbl_file)
        row = QHBoxLayout()
        b = QPushButton(_icon(self, QStyle.StandardPixmap.SP_BrowserReload), "Đọc lại")
        b.clicked.connect(self.reload)
        row.addWidget(b)
        b = QPushButton("Mở file")
        b.clicked.connect(lambda: self._path and excel_export.open_file(str(self._path)))
        row.addWidget(b)
        b = QPushButton("Mở thư mục")
        b.clicked.connect(lambda: self._path and excel_export.open_folder(str(self._path)))
        row.addWidget(b)
        b = QPushButton("Mở thư mục sao lưu")
        b.setToolTip("Mỗi lần app ghi sổ đều sao lưu bản cũ vào đây.")
        b.clicked.connect(self._mo_sao_luu)
        row.addWidget(b)
        row.addStretch(1)
        lf.addLayout(row)
        root.addWidget(box_file)

        box_23 = QGroupBox("Sheet 2 NLDACAP và sheet 3 TONGHOP (app ghi đè từ dữ liệu trong app)")
        l23 = QHBoxLayout(box_23)
        self.btn_nldacap = QPushButton(_icon(self, QStyle.StandardPixmap.SP_DialogSaveButton),
                                       "Ghi phiếu trong app vào sheet NLDACAP")
        self.btn_nldacap.clicked.connect(self._ghi_nldacap)
        l23.addWidget(self.btn_nldacap)
        self.btn_tonghop = QPushButton(_icon(self, QStyle.StandardPixmap.SP_DialogSaveButton),
                                       "Ghi tổng hợp vào sheet TONGHOP")
        self.btn_tonghop.clicked.connect(self._ghi_tonghop)
        l23.addWidget(self.btn_tonghop)
        self.lbl_23 = QLabel("")
        self.lbl_23.setWordWrap(True)
        l23.addWidget(self.lbl_23, 1)
        root.addWidget(box_23)

        box_1 = QGroupBox("Sheet 1 PETROLIMEX - hóa đơn đổ tại cây xăng: điền GV quản lý / Khóa / Số phiếu")
        l1 = QVBoxLayout(box_1)
        row = QHBoxLayout()
        self.btn_them = QPushButton(_icon(self, QStyle.StandardPixmap.SP_FileDialogNewFolder),
                                    "Thêm hóa đơn mới từ file bảng kê...")
        self.btn_them.setToolTip("Chọn file bảng kê hóa đơn tải từ Petrolimex (vd BKeHDMST.xlsx) - "
                                 "app thêm vào cuối sheet các hóa đơn chưa có (so theo Mã tra cứu).")
        self.btn_them.clicked.connect(self._them_hoa_don)
        row.addWidget(self.btn_them)
        self.btn_ghi = QPushButton(_icon(self, QStyle.StandardPixmap.SP_DialogSaveButton),
                                   "Ghi vào sổ (sheet PETROLIMEX)")
        self.btn_ghi.clicked.connect(self._ghi_petrolimex)
        row.addWidget(self.btn_ghi)
        self.btn_xoa_loc = QPushButton("Xóa lọc cột")
        row.addWidget(self.btn_xoa_loc)
        self.btn_can_xu_ly = QPushButton("Chỉ hiện dòng cần xử lý")
        self.btn_can_xu_ly.setCheckable(True)
        self.btn_can_xu_ly.toggled.connect(self._apply_view_filter)
        row.addWidget(self.btn_can_xu_ly)
        row.addStretch(1)
        l1.addLayout(row)
        huong_dan = QLabel(
            "Cách điền: <b>1.</b> GV quản lý - app tự điền theo biển số + ngày HĐ (ô <span style='background:#dbeafe'>"
            "xanh</span>). <b>2.</b> Số phiếu - gõ số ghi trên tờ phiếu đi kèm hóa đơn. <b>3.</b> Khóa - nếu "
            "chưa có, nhấp đúp ô để chọn khóa gợi ý (khóa bắt đầu sớm hơn đứng trước). Ô "
            "<span style='background:#fff1dc'>cam</span> = còn thiếu, <span style='background:#fff3b0'>vàng"
            "</span> = cần xem lại, <span style='background:#f8d0d0'>đỏ</span> = sai - lý do ở cột Ghi chú. "
            "Xong bấm <b>Ghi vào sổ</b>.")
        huong_dan.setWordWrap(True)
        l1.addWidget(huong_dan)
        self.lbl_tom_tat = QLabel("")
        self.lbl_tom_tat.setWordWrap(True)
        self.lbl_tom_tat.setStyleSheet("font-weight: 700;")
        l1.addWidget(self.lbl_tom_tat)

        self.tbl = QTableWidget(0, len(COLUMNS))
        self.tbl.setHorizontalHeaderLabels(COLUMNS)
        self.filter = TableFilter(self.tbl)
        self.btn_xoa_loc.clicked.connect(self.filter.clear_all)
        self.tbl.setSortingEnabled(True)
        self.tbl.setAlternatingRowColors(False)
        self.tbl.verticalHeader().setVisible(False)
        self.tbl.horizontalHeader().setSectionResizeMode(QHeaderView.ResizeMode.ResizeToContents)
        self.tbl.horizontalHeader().setSectionResizeMode(C_NOTE, QHeaderView.ResizeMode.Stretch)
        self.tbl.setEditTriggers(QTableWidget.EditTrigger.DoubleClicked | QTableWidget.EditTrigger.EditKeyPressed
                                 | QTableWidget.EditTrigger.AnyKeyPressed)
        delegate = _ChoiceDelegate(self)
        for c in _EDIT_COLS:
            self.tbl.setItemDelegateForColumn(c, delegate)
        self.tbl.cellChanged.connect(self._on_cell_changed)
        l1.addWidget(self.tbl, 1)
        add_expand_button(self.tbl, "Sheet PETROLIMEX")
        root.addWidget(box_1, 1)

    # ---------------- nạp ----------------
    def refresh(self):
        """Phiếu/khóa vừa đổi ở tab khác - tính lại khi tab đang hiện, không
        thì lúc mở tab."""
        self._dirty = True
        if self.isVisible() and not self._nguoi_dung_sua:
            self.reload()

    def showEvent(self, event):
        super().showEvent(event)
        # Đang sửa dở (chưa ghi) thì không tự nạp lại - mất phần đã sửa.
        if self._dirty and not self._nguoi_dung_sua:
            self.reload()

    def reload(self):
        self._dirty = False
        self._nguoi_dung_sua = False
        self._path = so.main_file()
        self._phieu = cap_xang_store.load()["records"]
        self._phieu_index = lg.PhieuIndex(self._phieu)
        hoa_don, loi = [], ""
        if self._path is None:
            loi = "Không tìm thấy thư mục DuLieuGTCC (phải nằm cùng cấp với thư mục phần mềm)."
        elif not self._path.is_file():
            loi = f"Chưa có file sổ:\n{self._path}"
        else:
            try:
                hoa_don = th.load_petrolimex(self._path)
            except Exception as e:  # đang mở dở/hỏng
                loi = f"Không đọc được file sổ: {e}"
        ok = not loi
        for b in (self.btn_ghi, self.btn_them, self.btn_nldacap, self.btn_tonghop):
            b.setEnabled(ok)
        if loi:
            self.lbl_file.setText(f"<span style='color:#b3261e'>{loi}</span>")
        else:
            sua = datetime.fromtimestamp(self._path.stat().st_mtime)
            self.lbl_file.setText(f"<b>{self._path}</b><br>Sửa lần cuối {sua:%d/%m/%Y %H:%M} - "
                                  f"sheet PETROLIMEX có {len(hoa_don)} hóa đơn.")
        self._load_rows(hoa_don)
        self._update_23()

    def _load_rows(self, hoa_don):
        self._matcher = th._Matcher(self.model.courses)
        self._rows = []
        for h in hoa_don:
            ngay = None if h["ngay_sai"] else h["ngay"]
            cands = dl.candidates_for_row(self.model, lg.as_datetime(ngay), h["bsx"]) if ngay else []
            r = {"h": h, "cands": cands, "orig": (h["gv"].strip(), h["khoa"].strip(), h["so_phieu"].strip()),
                 "auto": {"gv": None, "khoa": None}}
            self._check_row(r, h["gv"], h["khoa"], h["so_phieu"])
            self._rows.append(r)
        self._check_so_phieu()
        with fast_fill(self.tbl):
            self._fill_table()
        self._update_summary()

    def _check_row(self, r, gv, khoa, so_phieu):
        h = r["h"]
        chk = dl.check_row(self._matcher, lg.as_datetime(h["ngay"]), h["bsx"], gv, khoa, r["cands"])
        if chk["gv_auto"]:
            r["auto"]["gv"] = chk["gv"]
        if chk["khoa_auto"]:
            r["auto"]["khoa"] = chk["khoa"]
        if h["ngay_sai"]:
            chk["muc"] = lg.worst(chk["muc"], lg.MUC_LOI)
            chk["notes"].insert(0, f"Ô Ngày HĐ ghi sai ({h['ngay']:%d/%m/%Y}) - sửa lại ngày trong file.")
        r["chk"] = chk
        r["final"] = (chk["gv"], chk["khoa"], (so_phieu or "").strip())

    def _check_so_phieu(self):
        data = [{"xe": r["h"]["xe"], "ngay": r["h"]["ngay"], "ngay_sai": r["h"]["ngay_sai"],
                 "khoa": r["final"][1], "so_phieu": r["final"][2], "dong": r["h"]["dong"]} for r in self._rows]
        for r, sp in zip(self._rows, lg.check_so_phieu_all(data, self._phieu_index)):
            r["sp"] = sp
        self._used = lg.used_so_phieu(data)

    # ---------------- bảng ----------------
    def _cell_muc(self, r, key):
        if key == "so_phieu":
            return r["sp"]["muc"]
        chk, val = r["chk"], r["final"][0 if key == "gv" else 1]
        if not val:
            return lg.MUC_THIEU
        if key in chk["bad"]:
            return lg.MUC_LOI if chk["muc"] == lg.MUC_LOI else lg.MUC_CANH_BAO
        if r["auto"][key] and r["auto"][key] == val:
            return lg.MUC_TU_DIEN
        return lg.MUC_OK

    def _row_muc(self, r):
        return lg.worst(r["chk"]["muc"], r["sp"]["muc"])

    def _note(self, r):
        return " ".join([*r["chk"]["notes"], r["sp"]["note"]]).strip()

    def _fill_table(self):
        self.tbl.blockSignals(True)
        self.tbl.setSortingEnabled(False)
        self.tbl.setRowCount(len(self._rows))
        for i, r in enumerate(self._rows):
            h = r["h"]
            vals = [
                (str(h["dong"]), h["dong"]), (f"{h['ngay']:%d/%m/%Y}", h["ngay"].toordinal()),
                (h["so_hd"], None), (h["mat_hang"], None), (_so(h["so_luong"]), h["so_luong"]),
                (_tien(h["tong_tien"]), h["tong_tien"]), (h["bsx"], None),
                (r["final"][0], None), (r["final"][1], None), (r["final"][2], num_sort_key(r["final"][2])),
                ("", None), ("", None),
            ]
            for c, (text, key) in enumerate(vals):
                it = SortItem(text)
                flags = Qt.ItemFlag.ItemIsSelectable | Qt.ItemFlag.ItemIsEnabled
                if c in _EDIT_COLS:
                    flags |= Qt.ItemFlag.ItemIsEditable
                it.setFlags(flags)
                if key is not None:
                    it.setData(SORT_ROLE, key)
                if c in (C_SL, C_TIEN, C_DONG):
                    it.setTextAlignment(Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignVCenter)
                self.tbl.setItem(i, c, it)
            self.tbl.item(i, C_DONG).setData(Qt.ItemDataRole.UserRole, i)
            self._paint(i, r)
        self.tbl.setSortingEnabled(True)
        self.tbl.blockSignals(False)
        self.filter.apply()
        self._apply_view_filter()

    def _paint(self, table_row, r):
        note = self._note(r)
        for c, key in _EDIT_COLS.items():
            it = self.tbl.item(table_row, c)
            muc = self._cell_muc(r, key)
            it.setBackground(_MAU[muc])
            it.setToolTip((lg.TEN_MUC[muc] + ". " if muc != lg.MUC_OK else "") + note
                          + "\nNhấp đúp để chọn trong danh sách gợi ý hoặc gõ tay.")
        muc = self._row_muc(r)
        tt = self.tbl.item(table_row, C_TT)
        tt.setText(lg.TEN_MUC[muc])
        tt.setData(SORT_ROLE, lg.RANK[muc])
        tt.setForeground(_MAU_CHU[muc])
        nt = self.tbl.item(table_row, C_NOTE)
        nt.setText(note)
        nt.setToolTip(note)
        nt.setForeground(_MAU_CHU[muc])

    def _src(self, table_row):
        it = self.tbl.item(table_row, C_DONG)
        return it.data(Qt.ItemDataRole.UserRole) if it else None

    def _table_row_of(self, src):
        for t in range(self.tbl.rowCount()):
            if self._src(t) == src:
                return t
        return None

    def choices_for(self, table_row, col):
        src = self._src(table_row)
        if src is None:
            return []
        r = self._rows[src]
        if col == C_GV:
            return lg.gv_choices(r["cands"])
        if col == C_KHOA:
            return lg.khoa_choices(r["cands"], r["final"][0])
        if col == C_SP:
            h = r["h"]
            return self._phieu_index.choices(h["xe"], None if h["ngay_sai"] else h["ngay"],
                                             self._used.get(h["xe"], set()))
        return []

    def _on_cell_changed(self, table_row, col):
        if col not in _EDIT_COLS:
            return
        src = self._src(table_row)
        if src is None:
            return
        r = self._rows[src]
        gv = self.tbl.item(table_row, C_GV).text().strip()
        khoa = self.tbl.item(table_row, C_KHOA).text().strip()
        sp = self.tbl.item(table_row, C_SP).text().strip()
        key = _EDIT_COLS[col]
        if key in r["auto"] and r["auto"][key] != (gv if key == "gv" else khoa):
            r["auto"][key] = None  # người dùng sửa - không còn là ô app điền
        self._nguoi_dung_sua = True
        old_sp = {id(x): x["sp"]["muc"] for x in self._rows}
        self._check_row(r, gv, khoa, sp)
        self._check_so_phieu()
        self.tbl.blockSignals(True)
        sorting = self.tbl.isSortingEnabled()
        self.tbl.setSortingEnabled(False)
        try:
            for c, val in ((C_GV, r["final"][0]), (C_KHOA, r["final"][1]), (C_SP, r["final"][2])):
                it = self.tbl.item(table_row, c)
                if it.text() != val:
                    it.setText(val)
            self._paint(table_row, r)
            # Số phiếu trùng/hết trùng ở dòng khác cũng phải tô lại.
            for i, x in enumerate(self._rows):
                if x is not r and x["sp"]["muc"] != old_sp[id(x)]:
                    t = self._table_row_of(i)
                    if t is not None:
                        self._paint(t, x)
        finally:
            self.tbl.setSortingEnabled(sorting)
            self.tbl.blockSignals(False)
        self._update_summary()

    def _apply_view_filter(self, *_):
        only = self.btn_can_xu_ly.isChecked()
        self.filter.apply()
        if only:
            for t in range(self.tbl.rowCount()):
                src = self._src(t)
                if src is not None and self._row_muc(self._rows[src]) in (lg.MUC_OK, lg.MUC_TU_DIEN):
                    self.tbl.setRowHidden(t, True)

    def _update_summary(self):
        dem = {m: 0 for m in lg.RANK}
        for r in self._rows:
            dem[self._row_muc(r)] += 1
        doi = sum(1 for r in self._rows if r["final"] != r["orig"])
        tu_dien = sum(1 for r in self._rows
                      if any(self._cell_muc(r, k) == lg.MUC_TU_DIEN for k in ("gv", "khoa")))
        parts = [f"{len(self._rows)} hóa đơn: {dem[lg.MUC_OK]} đúng"]
        if tu_dien:
            parts.append(f"{tu_dien} dòng có ô app vừa điền (xanh)")
        for m in (lg.MUC_THIEU, lg.MUC_CANH_BAO, lg.MUC_LOI):
            if dem[m]:
                parts.append(f"{dem[m]} {lg.TEN_MUC[m].lower()}")
        txt = ", ".join(parts) + "."
        if doi:
            txt += f"  <span style='color:#1d4ed8'>{doi} dòng có thay đổi chưa ghi vào sổ.</span>"
        self.lbl_tom_tat.setText(txt)

    def _update_23(self):
        if not self._path or not self._path.is_file():
            self.lbl_23.setText("")
            return
        app_lit = sum(p.get("so_luong") or 0 for p in self._phieu)
        try:
            n, lit = so.tom_tat_nldacap(self._path)
            so_txt = f"sheet NLDACAP hiện có {n} dòng / {_so(lit)} lít"
        except Exception as e:
            so_txt = f"không đọc được sheet NLDACAP ({e})"
        self.lbl_23.setText(f"App có {len(self._phieu)} phiếu / {_so(app_lit)} lít - {so_txt}.")

    # ---------------- ghi file ----------------
    def _xong(self, text, bak):
        self.so_da_ghi.emit()
        excel_export.show_export_done(self, f"{text}\n\nBản cũ đã sao lưu ở:\n{bak}", str(self._path),
                                      title="Đã ghi sổ")

    def _hoi(self, title, text):
        return QMessageBox.question(self, title, text, QMessageBox.StandardButton.Yes
                                    | QMessageBox.StandardButton.No) == QMessageBox.StandardButton.Yes

    def _ghi_petrolimex(self):
        if not self._rows:
            return
        updates, doi, tu_dien = {}, 0, 0
        for r in self._rows:
            gv, khoa, sp = r["final"]
            muc = {k: _MUC_FILE.get(self._cell_muc(r, k), "ok") for k in ("gv", "khoa", "so_phieu")}
            updates[r["h"]["dong"]] = {"gv": gv, "khoa": khoa, "so_phieu": sp, "note": self._note(r), "muc": muc}
            if r["final"] != r["orig"]:
                doi += 1
                tu_dien += any(r["auto"][k] and r["auto"][k] == v for k, v in (("gv", gv), ("khoa", khoa)))
        if not self._hoi("Ghi vào sổ", f"Ghi {doi} dòng thay đổi ({tu_dien} dòng có ô app tự điền) cùng màu và "
                                       f"cột \"{so.NOTE_HEADER}\" vào sheet PETROLIMEX?\n\n{self._path}\n\n"
                                       "Bản cũ được sao lưu trước khi ghi."):
            return
        try:
            n, bak = so.ghi_petrolimex(self._path, updates)
        except (so.SoCapXangError, OSError) as e:
            QMessageBox.warning(self, "Không ghi được", str(e))
            return
        self.reload()
        self._xong(f"Đã ghi sheet PETROLIMEX ({n} dòng đổi giá trị).", bak)

    def _them_hoa_don(self):
        start = str(self._path.parent) if self._path else ""
        path, _ = QFileDialog.getOpenFileName(self, "Chọn file bảng kê hóa đơn Petrolimex", start,
                                              "Excel Files (*.xlsx *.xlsm)")
        if not path:
            return
        try:
            hoa_don = so.doc_bang_ke(path)
            da_co = so.ma_tra_cuu_da_co(self._path)
        except (so.SoCapXangError, OSError, KeyError, ValueError) as e:
            QMessageBox.warning(self, "Không đọc được", str(e))
            return
        moi = [h for h in hoa_don if (("ma", str(h.get("ma_tc") or "").strip().upper()) if h.get("ma_tc")
                                      else ("hd", str(h.get("so_hd") or "").strip())) not in da_co]
        if not moi:
            QMessageBox.information(self, "Không có hóa đơn mới",
                                    f"Cả {len(hoa_don)} hóa đơn trong file đã có trong sheet PETROLIMEX.")
            return
        ds = [h["ngay"] for h in moi]
        if not self._hoi("Thêm hóa đơn", f"File có {len(hoa_don)} hóa đơn, {len(moi)} hóa đơn CHƯA có trong sổ "
                                         f"(từ {min(ds):%d/%m/%Y} đến {max(ds):%d/%m/%Y}).\n\n"
                                         "Thêm vào cuối sheet PETROLIMEX? Sau đó app tự điền GV/Khóa "
                                         "cho các dòng mới - kiểm tra rồi bấm Ghi vào sổ."):
            return
        try:
            n, bo, bak = so.them_hoa_don(self._path, hoa_don)
        except (so.SoCapXangError, OSError) as e:
            QMessageBox.warning(self, "Không ghi được", str(e))
            return
        self.reload()
        self.btn_can_xu_ly.setChecked(False)
        self.tbl.sortItems(C_DONG, Qt.SortOrder.DescendingOrder)
        self._xong(f"Đã thêm {n} hóa đơn mới vào cuối sheet PETROLIMEX (bỏ qua {bo} hóa đơn đã có).", bak)

    def _ghi_nldacap(self):
        app_lit = sum(p.get("so_luong") or 0 for p in self._phieu)
        try:
            n, lit = so.tom_tat_nldacap(self._path)
        except Exception:
            n, lit = 0, 0
        canh_bao = ""
        if lit > app_lit + 0.01 or n > len(self._phieu):
            canh_bao = (f"\n\n⚠ Sheet hiện có NHIỀU hơn app ({n} dòng / {_so(lit)} lít so với "
                        f"{len(self._phieu)} phiếu / {_so(app_lit)} lít) - phần chênh sẽ mất khỏi sheet "
                        "(vẫn còn trong bản sao lưu).")
        if not self._hoi("Ghi sheet NLDACAP",
                         f"Thay TOÀN BỘ sheet NLDACAP bằng {len(self._phieu)} phiếu trong app "
                         f"({_so(app_lit)} lít)?{canh_bao}\n\nBản cũ được sao lưu trước khi ghi."):
            return
        try:
            n, bak = so.ghi_nldacap(self._path, self._phieu)
        except (so.SoCapXangError, OSError) as e:
            QMessageBox.warning(self, "Không ghi được", str(e))
            return
        self._update_23()
        self._xong(f"Đã ghi {n} phiếu vào sheet NLDACAP.", bak)

    def tong_hop_rows(self):
        """Dòng ghi vào TONGHOP: khóa/xe đã có phiếu hoặc hóa đơn, hoặc khóa
        đang đào tạo."""
        hoa_don = th.load_petrolimex(self._path)
        rows = th.build(self.model, hoa_don)["rows"]
        return [r for r in rows if r["co_so_lieu"] or r["trang_thai"] == "Đang đào tạo"]

    def _ghi_tonghop(self):
        try:
            rows = self.tong_hop_rows()
        except Exception as e:
            QMessageBox.warning(self, "Không đọc được", str(e))
            return
        if not self._hoi("Ghi sheet TONGHOP",
                         f"Thay TOÀN BỘ sheet TONGHOP bằng {len(rows)} dòng tổng hợp của app (khóa/xe đã có "
                         "phiếu hoặc hóa đơn, hoặc đang đào tạo)?\nCòn lại = Tổng - Đổ tại cây xăng. Các ô là số "
                         "app tính, không còn công thức.\n\nBản cũ được sao lưu trước khi ghi."):
            return
        try:
            n, bak = so.ghi_tonghop(self._path, rows)
        except (so.SoCapXangError, OSError) as e:
            QMessageBox.warning(self, "Không ghi được", str(e))
            return
        self._xong(f"Đã ghi {n} dòng vào sheet TONGHOP.", bak)

    def _mo_sao_luu(self):
        folder = so.backup_dir()
        folder.mkdir(parents=True, exist_ok=True)
        os.startfile(str(folder))
