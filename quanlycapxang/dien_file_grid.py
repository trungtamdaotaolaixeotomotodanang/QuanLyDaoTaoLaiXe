"""Bảng điền nhanh dùng chung cho 2 tab con PETROLIMEX và NLDACAP của tab
ĐIỀN FILE (tab_dien_file.py): hiện từng dòng của sheet, app tự điền ô đoán
chắc (xanh), kiểm tra và tô màu ô thiếu/cần xem lại/sai kèm lý do.

Thao tác như Excel: gõ thẳng vào ô (có gợi ý), Enter xuống dòng dưới,
Ctrl+C/Ctrl+V dán cả vùng, Ctrl+D chép ô trên cùng xuống các ô đang chọn,
Delete xóa ô, Ctrl+Z hoàn tác, F4 nhảy tới ô trống kế tiếp.

Chỉ ghi vào file khi bấm nút ghi. Lớp con cài các hàm có dòng "lớp con"."""
from PySide6.QtCore import QEvent, Qt, QTimer, Signal
from PySide6.QtGui import QColor, QKeySequence, QStandardItem, QStandardItemModel
from PySide6.QtWidgets import (
    QAbstractItemDelegate,
    QAbstractItemView,
    QApplication,
    QCompleter,
    QHBoxLayout,
    QHeaderView,
    QLabel,
    QLineEdit,
    QMessageBox,
    QPushButton,
    QStyledItemDelegate,
    QTableWidget,
    QVBoxLayout,
    QWidget,
)

import excel_export
import so_cap_xang as so
import so_cap_xang_logic as lg
import tong_hop_petrolimex as th
from excel_filter import SORT_ROLE, SortItem, TableFilter
from fast_fill import fast_fill
from table_expand import add_expand_button

_MAU = {lg.MUC_OK: QColor("#ffffff"), lg.MUC_TU_DIEN: QColor("#dbeafe"), lg.MUC_THIEU: QColor("#fff1dc"),
        lg.MUC_CANH_BAO: QColor("#fff3b0"), lg.MUC_LOI: QColor("#f8d0d0")}
_MAU_GOI_Y = QColor("#c8efd2")  # gợi ý nhiều khả năng đúng (vd GV đang quản lý xe)
_MAU_CHU = {lg.MUC_LOI: QColor("#b3261e"), lg.MUC_CANH_BAO: QColor("#8a6100"),
            lg.MUC_TU_DIEN: QColor("#1d4ed8"), lg.MUC_THIEU: QColor("#9a4d00"), lg.MUC_OK: QColor("#5b6372")}
CHU_THICH_MAU = (
    "Ô <span style='background:#dbeafe'>xanh</span> = app tự điền, <span style='background:#fff1dc'>cam</span> = còn "
    "thiếu, <span style='background:#fff3b0'>vàng</span> = cần xem lại, <span style='background:#f8d0d0'>đỏ</span> = "
    "sai (lý do ở cột Ghi chú). Gõ thẳng vào ô, <b>Enter</b> xuống dòng dưới, <b>Ctrl+V</b> dán cả vùng từ Excel, "
    "<b>Ctrl+D</b> chép ô trên cùng xuống các ô đang chọn, <b>Ctrl+Z</b> hoàn tác, <b>F4</b> tới ô trống kế tiếp.")


def fmt_so(v):
    return f"{v:,.2f}".rstrip("0").rstrip(".").replace(",", "\u202f") if v else "0"


class _GoiYDelegate(QStyledItemDelegate):
    """Ô gõ được, kèm danh sách gợi ý của đúng dòng đó. Danh sách KHÔNG chiếm
    bàn phím nên vẫn gõ liền tay được (hộp chọn thường thì nuốt mất chữ)."""

    def __init__(self, grid):
        super().__init__(grid)
        self.grid = grid

    def createEditor(self, parent, option, index):
        ed = QLineEdit(parent)
        goi_y = self.grid.goi_y(index.row(), index.column())
        ed._gia_tri = {x[1]: x[0] for x in goi_y}
        if goi_y:
            ds = QStandardItemModel(ed)
            for x in goi_y:
                it = QStandardItem(x[1])
                if len(x) > 2 and x[2]:
                    it.setBackground(_MAU_GOI_Y)
                    f = it.font()
                    f.setBold(True)
                    it.setFont(f)
                ds.appendRow(it)
            comp = QCompleter(ds, ed)
            comp.setCaseSensitivity(Qt.CaseInsensitive)
            comp.setFilterMode(Qt.MatchContains)
            comp.setMaxVisibleItems(12)
            ed.setCompleter(comp)
            comp.popup().setMinimumWidth(600 if any(len(x) > 2 for x in goi_y) else 340)
            comp.activated.connect(lambda *_: QTimer.singleShot(0, lambda: self._chon(ed)))
            QTimer.singleShot(0, lambda: self._mo_goi_y(ed))
        return ed

    def eventFilter(self, ed, e):
        """Bấm 1 lần là ô mở ra để chọn - các phím của cả bảng vẫn phải dùng
        được: dán cả vùng từ Excel, Ctrl+Z khi chưa gõ gì trong ô."""
        if e.type() == QEvent.Type.KeyPress and isinstance(ed, QLineEdit):
            ham = None
            if e.matches(QKeySequence.StandardKey.Paste) and any(
                    c in QApplication.clipboard().text().rstrip("\r\n") for c in "\t\n"):
                ham = self.grid.dan
            elif e.matches(QKeySequence.StandardKey.Undo) and not ed.isUndoAvailable():
                ham = self.grid.hoan_tac
            if ham:
                self.closeEditor.emit(ed, QAbstractItemDelegate.EndEditHint.RevertModelCache)
                ham()
                return True
        return super().eventFilter(ed, e)

    @staticmethod
    def _mo_goi_y(ed):
        try:
            if ed.isVisible() and ed.hasFocus() and (not ed.text() or ed.hasSelectedText()):
                ed.completer().setCompletionPrefix("")
                ed.completer().complete()
        except RuntimeError:
            pass  # ô đã đóng

    def _chon(self, ed):
        try:
            self.commitData.emit(ed)
            self.closeEditor.emit(ed, QAbstractItemDelegate.EndEditHint.SubmitModelCache)
        except RuntimeError:
            pass

    def setEditorData(self, editor, index):
        if not editor.isModified():
            editor.setText(index.data() or "")

    def setModelData(self, editor, model, index):
        text = editor.text().strip()
        text = editor._gia_tri.get(text, text)
        if text != (index.data() or ""):
            self.grid.dat_o([(index.row(), index.column(), text)])


class _Bang(QTableWidget):
    def __init__(self, grid, ncol):
        super().__init__(0, ncol)
        self.grid = grid

    def closeEditor(self, editor, hint):
        super().closeEditor(editor, hint)
        if hint == QAbstractItemDelegate.EndEditHint.SubmitModelCache:  # vừa Enter
            self.xuong_dong()

    def xuong_dong(self):
        for r in range(self.currentRow() + 1, self.rowCount()):
            if not self.isRowHidden(r):
                self.setCurrentCell(r, self.currentColumn())
                return

    def keyPressEvent(self, e):
        g = self.grid
        if e.matches(QKeySequence.StandardKey.Copy):
            g.chep()
        elif e.matches(QKeySequence.StandardKey.Paste):
            g.dan()
        elif e.matches(QKeySequence.StandardKey.Undo):
            g.hoan_tac()
        elif e.key() == Qt.Key.Key_D and e.modifiers() == Qt.KeyboardModifier.ControlModifier:
            g.chep_xuong()
        elif e.key() == Qt.Key.Key_Delete:
            g.xoa_o()
        elif e.key() == Qt.Key.Key_F4:
            g.toi_o_trong()
        elif e.key() in (Qt.Key.Key_Return, Qt.Key.Key_Enter):
            # Đang sửa ô: closeEditor lo việc xuống dòng (phím này còn lọt qua đây).
            if self.state() != QAbstractItemView.State.EditingState:
                self.xuong_dong()
        else:
            super().keyPressEvent(e)


class DienFileGrid(QWidget):
    """r (1 dòng) = {"dong": số dòng Excel (0 = dòng mới), "orig"/"final":
    {khóa: chữ}, "auto": {khóa: giá trị app điền}, "muc": {khóa: mức},
    "note": str} + dữ liệu riêng của lớp con."""

    da_ghi = Signal()    # vừa ghi file sổ
    da_sua = Signal()    # số dòng chưa ghi thay đổi

    TIEU_DE = ""
    COLUMNS = []         # gồm cả 2 cột cuối "Tình trạng", "Ghi chú (app)"
    EDIT = {}            # {cột: khóa}
    BAM_LA_MO = ()       # khóa các cột bấm 1 lần là hiện danh sách gợi ý

    def __init__(self, model, parent=None):
        super().__init__(parent)
        self.model = model
        self._path = None
        self._chu_ky = None
        self._rows = []
        self._undo = []
        self._dirty = True
        self._sua_tay = False
        self._lan_dau = True
        self._chi_dong = None  # tập id(r): chỉ hiện các dòng của 1 cảnh báo
        self._build_ui()

    # ---------------- lớp con ----------------
    def _doc_file(self, path):
        """lớp con: -> list dòng r (chưa kiểm tra)."""
        raise NotImplementedError

    def _kiem_tra_dong(self, r):
        """lớp con: tự điền r["final"]/r["auto"], đặt r["chk_muc"] {khóa: mức}
        và r["chk_notes"]."""
        raise NotImplementedError

    def _kiem_tra_cheo(self):
        """lớp con: kiểm tra liên quan nhiều dòng -> đặt r["cheo_muc"], r["cheo_notes"]."""

    def _o_hien(self, r):
        """lớp con: -> [(chữ, khóa sắp xếp|None, căn phải)] cho các cột trừ 2 cột cuối."""
        raise NotImplementedError

    def _goi_y_dong(self, r, key):
        """lớp con: -> [(giá trị, nhãn[, True = nhiều khả năng, tô xanh])]."""
        return []

    def _khoa_dong(self, r):
        """lớp con: nhận ra lại dòng này nếu file bị sửa/xê dịch dòng."""
        raise NotImplementedError

    def _file_dung(self):
        """File đang đọc/điền (file đã điền nếu có, không thì file gốc)."""
        return so.file_dang_dung()

    HANG_NUT_SAT_BANG = False  # True: hàng nút + ô tìm nằm ngay trên bảng, dưới phần chú thích

    def _nut_rieng(self, row):
        """lớp con: thêm nút vào hàng nút."""

    def _khung_tren(self, layout):
        """lớp con: thêm khung phía trên bảng."""

    def lit_cua(self, r):
        """lớp con: số lít của dòng."""
        return 0

    def _tom_tat_them(self):
        return ""

    def _ghi_file(self, doi):
        """lớp con: ghi các dòng `doi` -> (câu báo, bản sao lưu)."""
        raise NotImplementedError

    # ---------------- UI ----------------
    def _build_ui(self):
        root = QVBoxLayout(self)
        self._khung_tren(root)
        row = QHBoxLayout()
        self.btn_ghi = QPushButton(f"Ghi vào file (sheet {self.TIEU_DE})")
        self.btn_ghi.setObjectName("primary")
        self.btn_ghi.clicked.connect(self.ghi)
        row.addWidget(self.btn_ghi)
        self._nut_rieng(row)
        self.btn_o_trong = QPushButton("Tới ô trống kế tiếp (F4)")
        self.btn_o_trong.clicked.connect(self.toi_o_trong)
        row.addWidget(self.btn_o_trong)
        self.btn_can_xu_ly = QPushButton("Chỉ hiện dòng cần xử lý")
        self.btn_can_xu_ly.setCheckable(True)
        row.addWidget(self.btn_can_xu_ly)
        self.btn_xoa_loc = QPushButton("Xóa lọc cột")
        row.addWidget(self.btn_xoa_loc)
        self.txt_tim = QLineEdit()
        self.txt_tim.setPlaceholderText("Tìm biển số, giáo viên, khóa, số phiếu...")
        self.txt_tim.setClearButtonEnabled(True)
        row.addWidget(self.txt_tim, 1)
        if not self.HANG_NUT_SAT_BANG:
            root.addLayout(row)
        self.btn_bo_chi = QPushButton("")
        self.btn_bo_chi.clicked.connect(lambda: self.chi_hien(None))
        self.btn_bo_chi.setVisible(False)
        root.addWidget(self.btn_bo_chi)
        hd = QLabel(CHU_THICH_MAU)
        hd.setWordWrap(True)
        root.addWidget(hd)
        self.lbl_tom_tat = QLabel("")
        self.lbl_tom_tat.setWordWrap(True)
        self.lbl_tom_tat.setStyleSheet("font-weight: 700;")
        root.addWidget(self.lbl_tom_tat)
        if self.HANG_NUT_SAT_BANG:
            root.addLayout(row)

        n = len(self.COLUMNS)
        self._c_tt, self._c_note = n - 2, n - 1
        self.tbl = _Bang(self, n)
        self.tbl.setHorizontalHeaderLabels(self.COLUMNS)
        self.filter = TableFilter(self.tbl)
        self.filter.extra_predicate = self._hien_dong
        self.filter.sort_column = self._sap_xep
        # KHÔNG bật setSortingEnabled: đang điền mà dòng tự nhảy chỗ thì rất
        # khó làm - chỉ sắp khi bấm tiêu đề cột.
        self.tbl.horizontalHeader().sectionClicked.connect(self._bam_tieu_de)
        self._sap = (-1, Qt.SortOrder.AscendingOrder)
        self.tbl.verticalHeader().setVisible(False)
        self.tbl.setSelectionMode(QAbstractItemView.SelectionMode.ExtendedSelection)
        hdr = self.tbl.horizontalHeader()
        hdr.setSectionResizeMode(QHeaderView.ResizeMode.ResizeToContents)
        hdr.setSectionResizeMode(self._c_note, QHeaderView.ResizeMode.Stretch)
        self.tbl.setEditTriggers(QTableWidget.EditTrigger.DoubleClicked | QTableWidget.EditTrigger.EditKeyPressed
                                 | QTableWidget.EditTrigger.AnyKeyPressed)
        delegate = _GoiYDelegate(self)
        for c in self.EDIT:
            self.tbl.setItemDelegateForColumn(c, delegate)
        self.tbl.clicked.connect(self._bam_o)
        root.addWidget(self.tbl, 1)
        add_expand_button(self.tbl, f"Sheet {self.TIEU_DE}")
        # Cột Ghi chú thường hẹp - hiện đủ lý do của dòng đang đứng ở đây.
        self.lbl_dong = QLabel("")
        self.lbl_dong.setWordWrap(True)
        root.addWidget(self.lbl_dong)
        self.tbl.currentCellChanged.connect(lambda *_: self._ve_ghi_chu_dong())
        self.btn_xoa_loc.clicked.connect(self.filter.clear_all)
        self.btn_can_xu_ly.toggled.connect(lambda *_: self.filter.apply())
        self.txt_tim.textChanged.connect(lambda *_: self.filter.apply())

    # ---------------- nạp ----------------
    def file_vua_ghi(self, path):
        """Tab con khác vừa ghi file: chuyển sang file đó, giữ phần đang điền."""
        self._path = path
        if self.co_sua_tay():
            self.nap(giu_lai=self.dong_doi())
        else:
            self.refresh()

    def dat_file(self, path):
        """path None = file sổ không dùng được. Bỏ mọi thay đổi chưa ghi."""
        self._path = path
        self._sua_tay = False
        self._dirty = True
        self._lan_dau = True
        if self.isVisible():
            self.nap()

    def refresh(self):
        """Khóa/phiếu/file vừa đổi - nạp lại, trừ khi đang sửa dở."""
        self._dirty = True
        if self.isVisible() and not self._sua_tay:
            self.nap()

    def showEvent(self, event):
        super().showEvent(event)
        if self._dirty and not self._sua_tay:
            self.nap()

    def nap(self, giu_lai=None):
        """Đọc lại file. giu_lai: các dòng đang sửa dở cần đặt lại lên bản
        mới đọc -> trả về số dòng KHÔNG tìm lại được."""
        self._dirty = False
        self._undo = []
        self._chi_dong = None
        self.btn_bo_chi.setVisible(False)
        rows, loi = [], ""
        if self._path is not None:
            try:
                self._chu_ky = so.chu_ky(self._path)
                rows = self._doc_file(self._path)
            except Exception as e:  # đang mở dở/hỏng
                loi = f"Không đọc được sheet {self.TIEU_DE}: {e}"
        for b in (self.btn_ghi, self.btn_o_trong):
            b.setEnabled(self._path is not None and not loi)
        self._matcher = th._Matcher(self.model.courses)
        mat = 0
        if giu_lai:
            theo_khoa = {}
            for r in rows:
                theo_khoa.setdefault(self._khoa_dong(r), []).append(r)
            for cu in giu_lai:
                if not cu["dong"]:
                    rows.append(cu)
                    continue
                trung = theo_khoa.get(self._khoa_dong(cu), [])
                if len(trung) != 1:
                    trung = [r for r in trung if r["dong"] == cu["dong"]]
                if len(trung) != 1:
                    mat += 1
                    continue
                for k, v in cu["final"].items():
                    if v != cu["orig"][k]:
                        trung[0]["final"][k] = v
                trung[0]["xoa"] = cu.get("xoa", False)
        self._sua_tay = bool(giu_lai)
        self._rows = rows
        for r in rows:
            self._kiem_tra_dong(r)
        self._kiem_tra_cheo()
        self._gop_muc(rows)
        with fast_fill(self.tbl):
            self._do_bang()
        self._ve_ghi_chu_dong()
        self._tom_tat()
        if loi:
            self.lbl_tom_tat.setText(f"<span style='color:#b3261e'>{loi}</span>")
        elif self._lan_dau and rows:
            # Mở ra là tới đúng chỗ đang điền dở: cuối sổ.
            self._lan_dau = False
            QTimer.singleShot(0, self.tbl.scrollToBottom)
        return mat

    def _gop_muc(self, rows):
        for r in rows:
            r["muc"] = {}
            for k in self.EDIT.values():
                m = lg.worst(r["chk_muc"].get(k, lg.MUC_OK), r.get("cheo_muc", {}).get(k, lg.MUC_OK))
                if m == lg.MUC_OK and r["auto"].get(k) and r["auto"][k] == r["final"][k]:
                    m = lg.MUC_TU_DIEN
                r["muc"][k] = m
            r["row_muc"] = lg.worst(r.get("chk_dong", lg.MUC_OK), *r["muc"].values())
            r["note"] = " ".join([*r["chk_notes"], *r.get("cheo_notes", [])]).strip()
            if r.get("xoa"):
                r["row_muc"], r["note"] = lg.MUC_OK, "Sẽ xóa khỏi sheet khi ghi."
                r["muc"] = dict.fromkeys(r["muc"], lg.MUC_OK)

    # ---------------- bảng ----------------
    def _do_bang(self):
        t = self.tbl
        t.setRowCount(0)
        t.setRowCount(len(self._rows))
        for i, r in enumerate(self._rows):
            self._do_dong(i, i, r)
        self.filter.apply()

    def _do_dong(self, t, src, r):
        for c, (text, key, phai) in enumerate([*self._o_hien(r), ("", None, False), ("", None, False)]):
            it = SortItem(text)
            flags = Qt.ItemFlag.ItemIsSelectable | Qt.ItemFlag.ItemIsEnabled
            if c in self.EDIT:
                flags |= Qt.ItemFlag.ItemIsEditable
            it.setFlags(flags)
            if key is not None:
                it.setData(SORT_ROLE, key)
            if phai:
                it.setTextAlignment(Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignVCenter)
            self.tbl.setItem(t, c, it)
        self.tbl.item(t, 0).setData(Qt.ItemDataRole.UserRole, src)
        self._to_mau(t, r)

    def _to_mau(self, t, r):
        for c, key in self.EDIT.items():
            it, muc = self.tbl.item(t, c), r["muc"][key]
            if it.text() != r["final"][key]:
                it.setText(r["final"][key])
            it.setBackground(_MAU[muc])
            f = it.font()
            f.setBold(r["final"][key] != r["orig"][key])  # đậm = chưa ghi
            f.setStrikeOut(bool(r.get("xoa")))
            it.setFont(f)
            it.setToolTip(r["note"])
        muc = r["row_muc"]
        tt, nt = self.tbl.item(t, self._c_tt), self.tbl.item(t, self._c_note)
        tt.setText("Sẽ xóa" if r.get("xoa") else lg.TEN_MUC[muc])
        tt.setData(SORT_ROLE, lg.RANK[muc])
        tt.setForeground(_MAU_CHU[muc])
        nt.setText(r["note"])
        nt.setToolTip(r["note"])
        nt.setForeground(_MAU_CHU[muc])

    def _ve_ghi_chu_dong(self):
        r = self._dong(self.tbl.currentRow())
        self.lbl_dong.setText(f"Dòng {r['dong'] or 'mới'}: {r['note']}" if r is not None and r.get("note") else "")

    def _src(self, t):
        it = self.tbl.item(t, 0)
        return it.data(Qt.ItemDataRole.UserRole) if it else None

    def _dong(self, t):
        src = self._src(t)
        return self._rows[src] if src is not None else None

    def _chu_de_tim(self, t):
        """Chữ của dòng mà ô tìm dò vào (lớp con có thể thu hẹp)."""
        return " ".join(self.tbl.item(t, c).text() for c in range(self._c_tt))

    def _hien_dong(self, t):
        r = self._dong(t)
        if r is None:
            return True
        if self._chi_dong is not None and id(r) not in self._chi_dong:
            return False
        if self.btn_can_xu_ly.isChecked() and r["row_muc"] in (lg.MUC_OK, lg.MUC_TU_DIEN):
            return False
        can = th._name_key(self.txt_tim.text())
        if can:
            return can in th._name_key(self._chu_de_tim(t))
        return True

    def chi_hien(self, rows, ten=""):
        """Từ tab CẢNH BÁO: chỉ hiện các dòng này (None = hiện lại tất cả)."""
        self._chi_dong = None if rows is None else {id(r) for r in rows}
        if rows is not None:
            self.txt_tim.clear()
            self.btn_can_xu_ly.setChecked(False)
            self.filter.clear_all()
            self.btn_bo_chi.setText(f"Đang chỉ hiện {len(self._chi_dong)} dòng: {ten[:110]}  -  bấm để hiện lại tất cả dòng")
        self.btn_bo_chi.setVisible(rows is not None)
        self.filter.apply()
        hien = self.filter.visible_rows()
        if rows is not None and hien:
            self.tbl.setCurrentCell(hien[0], min(self.EDIT))
            self.tbl.scrollToItem(self.tbl.item(hien[0], 0))
            self.tbl.setFocus()

    def sua_dong(self, thay_doi):
        """thay_doi: [(r, khóa, chữ)] - như dat_o nhưng theo dòng dữ liệu."""
        vt = {id(self._dong(t)): t for t in range(self.tbl.rowCount())}
        cot = {k: c for c, k in self.EDIT.items()}
        self.dat_o([(vt[id(r)], cot[k], v) for r, k, v in thay_doi if id(r) in vt])

    def _bam_tieu_de(self, col):
        c, order = self._sap
        nguoc = c == col and order == Qt.SortOrder.AscendingOrder
        self._sap_xep(col, Qt.SortOrder.DescendingOrder if nguoc else Qt.SortOrder.AscendingOrder)

    def _sap_xep(self, col, order):
        self._sap = (col, order)
        self.tbl.sortItems(col, order)
        self.filter.apply()  # dòng ẩn tính theo vị trí - sắp xong phải lọc lại

    def goi_y(self, t, col):
        r = self._dong(t)
        return self._goi_y_dong(r, self.EDIT[col]) if r is not None else []

    def _bam_o(self, index):
        """Bấm 1 lần vào ô (không giữ Ctrl/Shift, không quét vùng): mở gợi ý."""
        if (self.EDIT.get(index.column()) in self.BAM_LA_MO and len(self.tbl.selectedIndexes()) == 1
                and not QApplication.keyboardModifiers()
                and self.tbl.state() != QAbstractItemView.State.EditingState):
            self.tbl.edit(index)

    # ---------------- sửa ô ----------------
    def dat_o(self, thay_doi, hoan_tac=False):
        """thay_doi: [(dòng bảng, cột, chữ)] - sửa 1 lượt rồi kiểm tra lại."""
        cu, dong = [], {}
        for t, col, text in thay_doi:
            key, r = self.EDIT.get(col), self._dong(t)
            text = " ".join(str(text).split())
            if key is None or r is None or r.get("xoa") or r["final"][key] == text:
                continue
            cu.append((self._src(t), col, r["final"][key]))
            r["final"][key] = text
            if r["auto"].get(key) != text:
                r["auto"][key] = None
            dong[id(r)] = r
        if not dong:
            return
        if not hoan_tac:
            self._undo.append(cu)
        self._sua_tay = True
        for r in dong.values():
            self._kiem_tra_dong(r)
        self._ve_lai(dong)

    def _ve_lai(self, chac_doi=()):
        truoc = [(r["row_muc"], r["note"], dict(r["muc"])) for r in self._rows]
        self._kiem_tra_cheo()
        self._gop_muc(self._rows)
        for t in range(self.tbl.rowCount()):
            i = self._src(t)
            r = self._rows[i]
            # Vd số phiếu trùng: dòng KHÁC cũng phải tô lại.
            if id(r) in chac_doi or truoc[i] != (r["row_muc"], r["note"], r["muc"]):
                self._to_mau(t, r)
        self._ve_ghi_chu_dong()
        self._tom_tat()

    def _o_chon(self):
        """Ô sửa được đang chọn và đang hiện."""
        return sorted((i.row(), i.column()) for i in self.tbl.selectedIndexes()
                      if i.column() in self.EDIT and not self.tbl.isRowHidden(i.row()))

    def chep(self):
        o = sorted((i.row(), i.column()) for i in self.tbl.selectedIndexes() if not self.tbl.isRowHidden(i.row()))
        if not o:
            return
        cots = range(min(c for _, c in o), max(c for _, c in o) + 1)
        chon = set(o)
        QApplication.clipboard().setText("\n".join(
            "\t".join(self.tbl.item(r, c).text() if (r, c) in chon else "" for c in cots)
            for r in dict.fromkeys(r for r, _ in o)))

    def dan(self):
        text = QApplication.clipboard().text().rstrip("\r\n")
        o = self._o_chon()
        if not text or not o:
            return
        khoi = [d.split("\t") for d in text.replace("\r\n", "\n").split("\n")]
        if len(khoi) == 1 and len(khoi[0]) == 1:  # 1 ô -> dán vào mọi ô đang chọn
            self.dat_o([(r, c, khoi[0][0]) for r, c in o])
            return
        r0, c0 = o[0][0], min(c for _, c in o)
        hien = [r for r in range(r0, self.tbl.rowCount()) if not self.tbl.isRowHidden(r)]
        self.dat_o([(r, c0 + j, v) for r, d in zip(hien, khoi) for j, v in enumerate(d)])
        if len(khoi) > len(hien):
            QMessageBox.information(self, "Dán", f"Chỉ dán được {len(hien)}/{len(khoi)} dòng - hết dòng trong bảng.")

    def chep_xuong(self):
        dau = {}
        o = self._o_chon()
        for r, c in o:
            dau.setdefault(c, self.tbl.item(r, c).text())
        self.dat_o([(r, c, dau[c]) for r, c in o])

    def xoa_o(self):
        self.dat_o([(r, c, "") for r, c in self._o_chon()])

    def hoan_tac(self):
        if not self._undo:
            return
        cu = self._undo.pop()
        vt = {self._src(t): t for t in range(self.tbl.rowCount())}
        self.dat_o([(vt[s], c, v) for s, c, v in cu if s in vt], hoan_tac=True)

    def toi_o_trong(self):
        """Tới ô còn thiếu kế tiếp (tính từ ô đang đứng, hết thì vòng lại đầu)."""
        t, n = self.tbl, self.tbl.rowCount()
        hr, hc = t.currentRow(), t.currentColumn()
        cots = sorted(self.EDIT)
        for k in range(n + 1):
            r = (max(hr, 0) + k) % n if n else 0
            d = self._dong(r) if n else None
            if d is None or t.isRowHidden(r) or d.get("xoa"):
                continue
            for c in cots:
                if k == 0 and hr >= 0 and c <= hc:
                    continue
                if not d["final"][self.EDIT[c]] and d["muc"][self.EDIT[c]] == lg.MUC_THIEU:
                    t.setCurrentCell(r, c)
                    t.setFocus()
                    return
        QMessageBox.information(self, "Ô trống", "Không còn ô nào cần điền trong các dòng đang hiện.")

    # ---------------- tóm tắt / ghi ----------------
    def dong_doi(self):
        return [r for r in self._rows if r["final"] != r["orig"] or r.get("xoa")]

    def co_sua_tay(self):
        return self._sua_tay and bool(self.dong_doi())

    def _tom_tat(self):
        dem = dict.fromkeys(lg.RANK, 0)
        for r in self._rows:
            dem[r["row_muc"]] += 1
        parts = [f"{len(self._rows)} dòng: {dem[lg.MUC_OK]} đúng"]
        for m, ten in ((lg.MUC_TU_DIEN, "có ô app vừa điền"), (lg.MUC_THIEU, "còn thiếu"),
                       (lg.MUC_CANH_BAO, "cần xem lại"), (lg.MUC_LOI, "sai")):
            if dem[m]:
                parts.append(f"{dem[m]} {ten}")
        txt = ", ".join(parts) + "." + self._tom_tat_them()
        doi = len(self.dong_doi())
        if doi:
            txt += f"  <span style='color:#1d4ed8'>{doi} dòng thay đổi chưa ghi vào file.</span>"
        self.lbl_tom_tat.setText(txt)
        self.da_sua.emit()

    def hoi(self, title, text):
        nut = QMessageBox.StandardButton
        return QMessageBox.question(self, title, text, nut.Yes | nut.No) == nut.Yes

    def _file_da_doi(self):
        """File bị sửa ở nơi khác (Excel, máy khác) từ lúc đọc: số dòng có thể
        đã xê dịch, ghi theo số dòng cũ là ghi nhầm - đọc lại và đặt lại phần
        đang sửa. -> True nếu phải dừng để người dùng xem lại."""
        dung = self._file_dung()
        if dung != self._path:  # file đã điền vừa có thêm/bị xóa (máy khác gửi về)
            self._path, self._chu_ky = dung, None
        try:
            if so.chu_ky(self._path) == self._chu_ky:
                return False
        except OSError as e:
            QMessageBox.warning(self, "Không ghi được", str(e))
            return True
        mat = self.nap(giu_lai=self.dong_doi())
        QMessageBox.warning(
            self, "File vừa bị sửa ở nơi khác",
            "File sổ đã thay đổi từ lúc app đọc (sửa trong Excel hoặc máy khác gửi về).\n"
            "App đã đọc lại file và giữ các ô bạn đang điền"
            + (f", trừ {mat} dòng không còn tìm thấy trong file" if mat else "")
            + ".\n\nChưa ghi gì - xem lại rồi bấm Ghi lần nữa.")
        return True

    def ghi(self):
        if self._path is None or self._file_da_doi():
            return
        doi = self.dong_doi()
        if not doi and not self._ghi_khi_khong_doi():
            QMessageBox.information(self, "Không có gì để ghi", "Chưa có ô nào thay đổi.")
            return
        sai = sum(1 for r in doi if r["row_muc"] == lg.MUC_LOI)
        if not self.hoi("Ghi vào file", f"Ghi {len(doi)} dòng thay đổi vào sheet {self.TIEU_DE}?"
                        + (f"\n⚠ Trong đó {sai} dòng còn ô SAI (đỏ)." if sai else "")
                        + self.cau_ghi_vao()):
            return
        try:
            cau, bak = self._ghi_file(doi)
        except (so.SoCapXangError, OSError) as e:
            QMessageBox.warning(self, "Không ghi được", str(e))
            return
        self.xong(cau, bak)

    def cau_ghi_vao(self):
        return f"\n\nLưu vào file:\n{so.dich_ghi(self._path).name}\n\nFile gốc giữ nguyên, không bị sửa."

    def _ghi_khi_khong_doi(self):
        return False

    def xong(self, cau, bak):
        self._sua_tay = False
        self._path = so.dich_ghi(self._path)
        self.nap()
        self.da_ghi.emit()
        excel_export.show_export_done(self, f"{cau}\n\nĐã lưu vào file:\n{self._path}"
                                      + (f"\n\nBản trước đó đã sao lưu ở:\n{bak}" if bak else ""), str(self._path),
                                      title="Đã ghi file")
