"""Tab QUÁ TRÌNH CẤP XĂNG - theo dõi từng giáo viên:
- Bên trái: danh sách giáo viên (có ô tìm, gõ không dấu được).
- Bên phải: các khóa/xe của giáo viên đó, mới nhất trước - mỗi khóa/xe 1
  bảng theo NGÀY: lần cấp phiếu (phiếu cấp xăng trong app) và lần đổ thật
  tại cây xăng (hóa đơn sheet PETROLIMEX), kèm lũy kế và số còn lại so với
  định mức. Mặc định 3 khóa gần nhất, nút "Hiển thị thêm" nạp thêm khóa cũ.

Số liệu ghép phiếu/hóa đơn vào khóa/xe dùng CHUNG logic với tab TỔNG HỢP
PETROLIMEX (tong_hop_petrolimex.build) nên hai tab luôn khớp nhau."""
from datetime import date

from PySide6.QtCore import Qt
from PySide6.QtGui import QColor, QFont
from PySide6.QtWidgets import (
    QAbstractItemView,
    QFrame,
    QGroupBox,
    QHBoxLayout,
    QHeaderView,
    QLabel,
    QLineEdit,
    QListWidget,
    QListWidgetItem,
    QPushButton,
    QScrollArea,
    QSplitter,
    QTableWidget,
    QTableWidgetItem,
    QVBoxLayout,
    QWidget,
)

import attach_files
import timeline_views
import tong_hop_petrolimex as th

SO_KHOA_MOI_LAN = 3

COLUMNS = [
    "Ngày", "Loại", "Số phiếu / Số HĐ", "Xe", "GV ghi trên phiếu/HĐ", "Nhiên liệu",
    "Cấp (lít)", "Đổ tại cây (lít)", "Tiền (đ)", "Lũy kế cấp", "Lũy kế đổ",
    "Còn lại (ĐM - đổ)", "Ghi chú",
]
_C_CAP, _C_DO, _C_CON_LAI = 6, 7, 11

_BG_CAP = QColor("#e8f0fe")   # lần cấp phiếu - xanh dương nhạt
_BG_DO = QColor("#e6f4ea")    # lần đổ tại cây xăng - xanh lá nhạt
_RED = QColor("#b3261e")

_ROLE_NAME = Qt.ItemDataRole.UserRole
_ROLE_FOLD = Qt.ItemDataRole.UserRole + 1


def _so(v):
    if v is None:
        return ""
    return f"{v:,.0f}".replace(",", ".") if abs(v) >= 1000 else f"{v:g}"


def _tien(v):
    return f"{v:,.0f}".replace(",", ".") if v else ""


def _ngay(d):
    return d.strftime("%d/%m/%Y") if d else "(không rõ ngày)"


def _khoa_units(rows, teacher):
    """Các dòng tổng hợp (khóa, xe, GV) của giáo viên, gom theo KHÓA, mới
    nhất trước -> [(course_info, [row, ...])]. Dòng "HỌC SỐ TĐ" (xe số tự
    động dùng chung cả khóa) được kèm nếu giáo viên có phiếu/hóa đơn ở đó."""
    key = th._name_key(teacher)
    units = {}
    for r in rows:
        if r["so_tu_dong"]:
            mine = any(th._name_key(e["gv"]) == key for e in r["events"])
        else:
            mine = th._name_key(r["giao_vien"]) == key
        if mine:
            units.setdefault(r["ma_khoa"], []).append(r)
    return units


class QuaTrinhCapXangTab(QWidget):
    def __init__(self, model, parent=None):
        super().__init__(parent)
        self.model = model
        self._rows = []          # kết quả th.build()["rows"]
        self._file_loi = ""
        self._teacher = None
        self._units = []         # [(ma_khoa, [rows])] của giáo viên đang chọn
        self._shown = 0
        self._build_ui()

    # ---------------- UI ----------------
    def _build_ui(self):
        outer = QVBoxLayout(self)
        self.lbl_nguon = QLabel("")
        self.lbl_nguon.setWordWrap(True)
        self.lbl_nguon.setStyleSheet("color: gray;")
        outer.addWidget(self.lbl_nguon)

        splitter = QSplitter(Qt.Horizontal)
        outer.addWidget(splitter, 1)

        left = QGroupBox("Giáo viên")
        lv = QVBoxLayout(left)
        self.txt_tim = QLineEdit()
        self.txt_tim.setPlaceholderText("Tìm giáo viên (gõ không dấu được)...")
        self.txt_tim.setClearButtonEnabled(True)
        self.txt_tim.textChanged.connect(self._loc_giao_vien)
        lv.addWidget(self.txt_tim)
        self.lst_gv = QListWidget()
        self.lst_gv.setHorizontalScrollBarPolicy(Qt.ScrollBarAlwaysOff)
        self.lst_gv.setMinimumWidth(280)
        self.lst_gv.currentItemChanged.connect(self._on_teacher_changed)
        lv.addWidget(self.lst_gv, 1)
        splitter.addWidget(left)

        right = QWidget()
        rv = QVBoxLayout(right)
        rv.setContentsMargins(0, 0, 0, 0)
        self.lbl_gv = QLabel("Chọn 1 giáo viên ở bên trái.")
        f = self.lbl_gv.font()
        f.setPointSize(f.pointSize() + 2)
        f.setBold(True)
        self.lbl_gv.setFont(f)
        rv.addWidget(self.lbl_gv)
        self.lbl_chu_thich = QLabel(
            "<span style='background:#e8f0fe'>&nbsp;Cấp phiếu&nbsp;</span> = phiếu cấp xăng trong app &nbsp; "
            "<span style='background:#e6f4ea'>&nbsp;Đổ tại cây&nbsp;</span> = hóa đơn đổ thật ở cây xăng "
            "(sheet PETROLIMEX) &nbsp; - &nbsp; Còn lại = Định mức - Lũy kế đổ tại cây."
        )
        rv.addWidget(self.lbl_chu_thich)

        self.scroll = QScrollArea()
        self.scroll.setWidgetResizable(True)
        self.scroll.setFrameShape(QFrame.NoFrame)
        self.content = QWidget()
        self.content_layout = QVBoxLayout(self.content)
        self.content_layout.setContentsMargins(0, 0, 6, 0)
        self.content_layout.addStretch(1)
        self.scroll.setWidget(self.content)
        rv.addWidget(self.scroll, 1)

        self.btn_them = QPushButton()
        self.btn_them.clicked.connect(self._hien_them)
        self.btn_them.setVisible(False)
        rv.addWidget(self.btn_them)
        splitter.addWidget(right)
        splitter.setStretchFactor(0, 0)
        splitter.setStretchFactor(1, 1)
        splitter.setSizes([320, 1200])

    # ---------------- dữ liệu ----------------
    def refresh(self):
        """Gọi sau đồng bộ/đổi phiếu - tính lại ngay nếu tab đang hiện,
        không thì lúc mở tab (showEvent)."""
        if self.isVisible():
            self._reload()

    def showEvent(self, event):
        super().showEvent(event)
        self._reload()

    def _reload(self):
        hoa_don, self._file_loi = [], ""
        path = None
        try:
            path = th.find_petrolimex_file()
            hoa_don = th.load_petrolimex(path) if path else []
        except Exception as e:  # file đang mở dở/hỏng - vẫn hiện phần phiếu
            self._file_loi = str(e)
        self._rows = th.build(self.model, hoa_don)["rows"]
        if self._file_loi:
            self.lbl_nguon.setText(f"<span style='color:#b3261e'>Không đọc được file PETROLIMEX: {self._file_loi}</span>"
                                   " - chỉ hiện phiếu cấp xăng.")
        elif path:
            self.lbl_nguon.setText(f"Đổ tại cây xăng lấy từ: {path.name} ({len(hoa_don)} hóa đơn) - "
                                   "cùng cách ghép với tab TỔNG HỢP PETROLIMEX.")
        else:
            self.lbl_nguon.setText("Chưa có file sổ PETROLIMEX trong DuLieuGTCC - chỉ hiện phiếu cấp xăng.")
        self._fill_teachers()

    def _fill_teachers(self):
        """Giáo viên có phân công khóa/xe (sắp theo tên), giữ người đang chọn."""
        names = {}
        for r in self._rows:
            if not r["so_tu_dong"] and r["giao_vien"]:
                names.setdefault(r["giao_vien"], set()).add(r["ma_khoa"])
        current = self._teacher
        self.lst_gv.blockSignals(True)
        self.lst_gv.clear()
        for name in sorted(names, key=attach_files.given_name_sort_key):
            it = QListWidgetItem(f"{name}  ({len(names[name])} khóa)")
            it.setData(_ROLE_NAME, name)
            it.setData(_ROLE_FOLD, th._name_key(name))
            self.lst_gv.addItem(it)
        self.lst_gv.blockSignals(False)
        self._loc_giao_vien(self.txt_tim.text())
        for i in range(self.lst_gv.count()):
            if self.lst_gv.item(i).data(_ROLE_NAME) == current:
                self.lst_gv.setCurrentRow(i)  # vẽ lại phần bên phải
                return
        self._teacher = None
        self._render_teacher()

    def _loc_giao_vien(self, text):
        needle = th._name_key(text)
        for i in range(self.lst_gv.count()):
            it = self.lst_gv.item(i)
            it.setHidden(bool(needle) and needle not in it.data(_ROLE_FOLD))

    def _on_teacher_changed(self, cur, _prev=None):
        self._teacher = cur.data(_ROLE_NAME) if cur else None
        self._render_teacher()

    # ---------------- bên phải ----------------
    def _clear_content(self):
        lay = self.content_layout
        while lay.count() > 1:  # giữ stretch cuối
            w = lay.takeAt(0).widget()
            if w is not None:
                w.deleteLater()

    def _render_teacher(self):
        self._clear_content()
        self._shown = 0
        if not self._teacher:
            self._units = []
            self.lbl_gv.setText("Chọn 1 giáo viên ở bên trái.")
            self.btn_them.setVisible(False)
            return
        units = _khoa_units(self._rows, self._teacher)
        courses = {c["ma_khoa"]: c for c in self.model.courses}

        def tu_ngay(ma_khoa):
            return th._to_date(courses.get(ma_khoa, {}).get("tu_ngay")) or date.min

        self._units = sorted(units.items(), key=lambda kv: tu_ngay(kv[0]), reverse=True)
        self._courses = courses
        cap = sum(e["lit"] for _, rs in self._units for r in rs for e in r["events"] if e["loai"] == "cap")
        do = sum(e["lit"] for _, rs in self._units for r in rs for e in r["events"] if e["loai"] == "do")
        self.lbl_gv.setText(f"{self._teacher} - {len(self._units)} khóa - đã cấp {_so(cap)} lít, "
                            f"đổ tại cây {_so(do)} lít")
        self._hien_them()
        self.scroll.verticalScrollBar().setValue(0)

    def _hien_them(self):
        """Nạp thêm SO_KHOA_MOI_LAN khóa (cũ hơn các khóa đang hiện)."""
        end = min(len(self._units), self._shown + SO_KHOA_MOI_LAN)
        for i, (ma_khoa, rows) in enumerate(self._units[self._shown:end], start=self._shown):
            box = self._khoa_box(ma_khoa, rows, so_do=(i == 0))
            self.content_layout.insertWidget(self.content_layout.count() - 1, box)
        self._shown = end
        con = len(self._units) - self._shown
        self.btn_them.setVisible(con > 0)
        self.btn_them.setText(f"Hiển thị thêm {min(con, SO_KHOA_MOI_LAN)} khóa cũ hơn (còn {con} khóa)")

    def _khoa_box(self, ma_khoa, rows, so_do=False):
        c = self._courses.get(ma_khoa, {})
        ma = ", ".join(ma_khoa.split())  # khóa gộp: nhiều mã cách nhau xuống dòng
        box = QGroupBox(f"{c.get('lop', '')}  -  {ma}  -  {c.get('tu_ngay', '')} → {c.get('den_ngay', '')}"
                        f"  -  {rows[0]['trang_thai']}")
        f = box.font()
        f.setBold(True)
        box.setFont(f)
        v = QVBoxLayout(box)
        for r in sorted(rows, key=lambda r: (r["so_tu_dong"], r["xe"])):
            v.addWidget(self._xe_summary(r))
            if so_do:
                # Tạm thời: khóa đầu tiên hiện đủ 5 kiểu sơ đồ để người dùng chọn.
                tu, den = th._to_date(c.get("tu_ngay")), th._to_date(c.get("den_ngay"))
                for ten, mo_ta, cls in timeline_views.STYLES:
                    sub = QGroupBox(ten)
                    sv = QVBoxLayout(sub)
                    note = QLabel(mo_ta)
                    note.setStyleSheet("color: gray; font-weight: normal;")
                    sv.addWidget(note)
                    sv.addWidget(cls(r["events"], r["tong"], tu, den))
                    v.addWidget(sub)
            else:
                v.addWidget(self._xe_table(r))
        return box

    def _xe_summary(self, r):
        cap = sum(e["lit"] for e in r["events"] if e["loai"] == "cap")
        do = sum(e["lit"] for e in r["events"] if e["loai"] == "do")
        tien = sum(e["tien"] for e in r["events"] if e["loai"] == "do")
        ten = f"Xe {r['xe']}" + (f" ({th.HANG_SO_TU_DONG} - dùng chung cả khóa)" if r["so_tu_dong"] else "")
        dm = ", ".join(f"{x:g}" for x in r["dinh_muc"]) if r["dinh_muc"] else "?"
        con_lai = "" if r["tong"] is None else _so(r["tong"] - do)
        mau = "#b3261e" if r["tong"] is not None and r["tong"] - do < 0 else "#1a73e8"
        lbl = QLabel(
            f"<b>{ten}</b> &nbsp;|&nbsp; {r['so_hoc_vien']} HV x {dm} lít/HV = định mức <b>{_so(r['tong']) or '(chưa có)'}</b> lít"
            f" &nbsp;|&nbsp; Đã cấp <b>{_so(cap)}</b> lít ({r['so_phieu']} phiếu)"
            f" &nbsp;|&nbsp; Đổ tại cây <b>{_so(do)}</b> lít ({r['so_hd']} HĐ, {_tien(tien) or 0} đ)"
            f" &nbsp;|&nbsp; Cấp - đổ: <b>{_so(cap - do)}</b>"
            + (f" &nbsp;|&nbsp; Còn lại: <b style='color:{mau}'>{con_lai}</b> lít" if con_lai else "")
        )
        lbl.setFont(QFont(self.font()))
        lbl.setWordWrap(True)
        return lbl

    def _xe_table(self, r):
        events = sorted(r["events"], key=lambda e: (e["ngay"] is None or e["ngay_sai"], e["ngay"] or date.min,
                                                     e["loai"] != "cap"))
        tbl = QTableWidget(max(1, len(events)), len(COLUMNS))
        tbl.setHorizontalHeaderLabels(COLUMNS)
        tbl.setEditTriggers(QAbstractItemView.NoEditTriggers)
        tbl.setSelectionBehavior(QAbstractItemView.SelectRows)
        tbl.verticalHeader().setVisible(False)
        tbl.setVerticalScrollBarPolicy(Qt.ScrollBarAlwaysOff)
        tbl.setFont(QFont(self.font()))
        if not events:
            it = QTableWidgetItem("Chưa có lần cấp phiếu / đổ xăng nào.")
            it.setForeground(QColor("gray"))
            tbl.setItem(0, 0, it)
            tbl.setSpan(0, 0, 1, len(COLUMNS))
        luy_cap = luy_do = 0.0
        for i, e in enumerate(events):
            cap = e["lit"] if e["loai"] == "cap" else None
            do = e["lit"] if e["loai"] == "do" else None
            luy_cap += cap or 0
            luy_do += do or 0
            con_lai = None if r["tong"] is None else r["tong"] - luy_do
            ngay = _ngay(e["ngay"]) + (" (ngày ghi sai)" if e["ngay_sai"] else "")
            values = [
                ngay, "Cấp phiếu" if cap is not None else "Đổ tại cây", e["so"], e["xe"], e["gv"],
                e["mat_hang"], _so(cap), _so(do), _tien(e["tien"]), _so(luy_cap), _so(luy_do),
                _so(con_lai), e["ghi_chu"],
            ]
            bg = _BG_CAP if cap is not None else _BG_DO
            for col, val in enumerate(values):
                it = QTableWidgetItem(val)
                it.setBackground(bg)
                if col in (_C_CAP, _C_DO, 8, 9, 10, _C_CON_LAI):
                    it.setTextAlignment(Qt.AlignRight | Qt.AlignVCenter)
                if col == _C_CON_LAI and con_lai is not None and con_lai < 0:
                    it.setForeground(_RED)
                if col == len(COLUMNS) - 1 and val:
                    it.setToolTip(val)
                tbl.setItem(i, col, it)
        tbl.resizeColumnsToContents()
        hdr = tbl.horizontalHeader()
        hdr.setSectionResizeMode(len(COLUMNS) - 1, QHeaderView.Stretch)
        for col in range(len(COLUMNS) - 1):
            if tbl.columnWidth(col) > 260:
                tbl.setColumnWidth(col, 260)
        # Cao vừa đủ mọi dòng - cuộn bằng thanh cuộn chung của khung bên phải.
        h = hdr.sizeHint().height() + sum(tbl.rowHeight(i) for i in range(tbl.rowCount())) + 2 * tbl.frameWidth() + 18
        tbl.setFixedHeight(h)
        return tbl
