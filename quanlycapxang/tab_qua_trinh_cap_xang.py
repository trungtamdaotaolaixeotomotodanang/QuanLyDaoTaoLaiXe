"""Tab QUÁ TRÌNH CẤP XĂNG - theo dõi từng giáo viên:
- Bên trái: danh sách giáo viên (có ô tìm, gõ không dấu được).
- Bên phải: các khóa/xe của giáo viên đó, mới nhất trước - mỗi khóa/xe 1
  sơ đồ DÒNG THỜI GIAN (timeline_views.TrucNgang): lần cấp phiếu (phiếu cấp
  xăng trong app) phía trên trục, lần đổ thật tại cây xăng (hóa đơn sheet
  PETROLIMEX) phía dưới, kèm ngày + số lít; dòng tóm tắt có định mức / đã
  cấp / đã đổ / còn lại. Mặc định 3 khóa gần nhất, nút "Hiển thị thêm" nạp
  thêm khóa cũ.

Số liệu ghép phiếu/hóa đơn vào khóa/xe dùng CHUNG logic với tab TỔNG HỢP
PETROLIMEX (tong_hop_petrolimex.build) nên hai tab luôn khớp nhau.

Xe riêng (xe_rieng.py) nằm đầu danh sách: chỉ có phiếu cấp ở tab NGOẠI LỆ +
lịch sử đổ tại cây, không có khóa/định mức."""
from datetime import date

from PySide6.QtCore import Qt
from PySide6.QtGui import QFont
from PySide6.QtWidgets import (
    QFrame,
    QGroupBox,
    QLabel,
    QLineEdit,
    QListWidget,
    QListWidgetItem,
    QPushButton,
    QScrollArea,
    QSplitter,
    QVBoxLayout,
    QWidget,
)

import attach_files
import cap_xang_store
import so_cap_xang as so
import timeline_views
import tong_hop_petrolimex as th
import xe_rieng

SO_KHOA_MOI_LAN = 3

_ROLE_NAME = Qt.ItemDataRole.UserRole
_ROLE_FOLD = Qt.ItemDataRole.UserRole + 1
_RIENG = "xe riêng: "  # đầu khóa của dòng xe riêng, để không lẫn với tên giáo viên


def _so(v):
    if v is None:
        return ""
    return f"{v:,.0f}".replace(",", ".") if abs(v) >= 1000 else f"{v:g}"


def _tien(v):
    return f"{v:,.0f}".replace(",", ".") if v else ""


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
        self._rieng = {}         # id xe riêng -> hóa đơn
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
            "<span style='color:#1a73e8'><b>● Cấp phiếu</b></span> (phía trên trục) = phiếu cấp xăng trong app &nbsp; "
            "<span style='color:#188038'><b>● Đổ tại cây</b></span> (phía dưới trục) = hóa đơn đổ thật ở cây xăng "
            "(sheet PETROLIMEX) &nbsp; - &nbsp; chấm to nhỏ theo số lít, rê chuột vào chấm để xem chi tiết. "
            "Còn lại = Định mức - Đã đổ tại cây."
        )
        self.lbl_chu_thich.setWordWrap(True)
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
        self._rieng = {m["id"]: [] for m in xe_rieng.cac_xe_rieng()}
        for h in hoa_don:
            m = xe_rieng.tim(h["bsx"])
            if m and m["id"] in self._rieng:
                self._rieng[m["id"]].append(h)
        if self._file_loi:
            self.lbl_nguon.setText(f"<span style='color:#b3261e'>Không đọc được file PETROLIMEX: {self._file_loi}</span>"
                                   " - chỉ hiện phiếu cấp xăng.")
        elif path:
            self.lbl_nguon.setText(f"Đổ tại cây xăng lấy từ: {path.name} ({len(hoa_don)} hóa đơn) - "
                                   "cùng cách ghép với tab ĐIỀN FILE - TONGHOP.")
        else:
            self.lbl_nguon.setText("Chưa có file sổ (xem tab ĐIỀN FILE) - chỉ hiện phiếu cấp xăng.")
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
        for m in xe_rieng.cac_xe_rieng():
            it = QListWidgetItem(f"{m['ten']}  (xe riêng)")
            it.setData(_ROLE_NAME, _RIENG + m["id"])
            it.setData(_ROLE_FOLD, th._name_key(m["ten"]))
            self.lst_gv.addItem(it)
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
        if self._teacher.startswith(_RIENG):
            self._render_rieng(self._teacher[len(_RIENG):])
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

    def _render_rieng(self, ma):
        m = xe_rieng.theo_id(ma)
        ten, hd = m["ten"], self._rieng.get(ma, [])
        phieu = xe_rieng.phieu_cua(m, cap_xang_store.load()["records"])
        cap = sum(p.get("so_luong") or 0 for p in phieu)
        self._units = []
        self.btn_them.setVisible(False)
        lit, tien = sum(h["so_luong"] for h in hd), sum(h["tong_tien"] for h in hd)
        self.lbl_gv.setText(f"{ten} (xe riêng) - đã cấp {_so(cap)} lít, đổ tại cây {_so(lit)} lít")
        box = QGroupBox("Không thuộc khóa nào")
        v = QVBoxLayout(box)
        xe = so.format_plate(xe_rieng.bien_so_cua(m))
        lbl = QLabel((f"<b>Xe {xe}</b> &nbsp;|&nbsp; " if xe else "")
                     + f"Đã cấp <b>{_so(cap)}</b> lít ({len(phieu)} phiếu) &nbsp;|&nbsp; "
                     + f"Đổ tại cây <b>{_so(lit)}</b> lít ({len(hd)} HĐ, {_tien(tien) or 0} đ)")
        lbl.setWordWrap(True)
        v.addWidget(lbl)
        v.addWidget(timeline_views.TrucNgang([{
            "loai": "do", "ngay": h["ngay"], "ngay_sai": h.get("ngay_sai", False),
            "so": h["so_hd"] + (f" (phiếu {h['so_phieu']})" if h.get("so_phieu") else ""),
            "xe": h["bsx"], "gv": h["gv"], "mat_hang": h["mat_hang"], "lit": h["so_luong"],
            "tien": h["tong_tien"], "ghi_chu": "",
        } for h in hd] + [{
            "loai": "cap", "ngay": th._to_date(p.get("ngay_cap")), "ngay_sai": False, "so": p.get("so_phieu") or "",
            "xe": "", "gv": p.get("giao_vien", ""), "mat_hang": p.get("mat_hang") or "", "lit": p.get("so_luong") or 0,
            "tien": 0, "ghi_chu": p.get("ghi_chu") or "",
        } for p in phieu], None, None, None))
        self.content_layout.insertWidget(0, box)
        self.scroll.verticalScrollBar().setValue(0)

    def _hien_them(self):
        """Nạp thêm SO_KHOA_MOI_LAN khóa (cũ hơn các khóa đang hiện)."""
        end = min(len(self._units), self._shown + SO_KHOA_MOI_LAN)
        for ma_khoa, rows in self._units[self._shown:end]:
            box = self._khoa_box(ma_khoa, rows)
            self.content_layout.insertWidget(self.content_layout.count() - 1, box)
        self._shown = end
        con = len(self._units) - self._shown
        self.btn_them.setVisible(con > 0)
        self.btn_them.setText(f"Hiển thị thêm {min(con, SO_KHOA_MOI_LAN)} khóa cũ hơn (còn {con} khóa)")

    def _khoa_box(self, ma_khoa, rows):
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
            chart = timeline_views.TrucNgang(
                r["events"], r["tong"], th._to_date(c.get("tu_ngay")), th._to_date(c.get("den_ngay")),
            )
            v.addWidget(chart)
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
