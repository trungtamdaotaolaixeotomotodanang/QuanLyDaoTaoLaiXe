"""Hộp thoại của khóa thêm tay (tab KHÓA HỌC, main.py):
- KhoaTayDialog: thêm/sửa 1 khóa để cấp xăng trước khi app quản lý giáo viên có.
- ThongBaoGhiDe: báo khóa thêm tay vừa được thông tin chính thức ghi đè; cũng
  dùng để xem lại nhật ký."""
import html
from datetime import datetime

from PySide6.QtCore import QDate, Qt
from PySide6.QtWidgets import (
    QAbstractItemView,
    QComboBox,
    QCompleter,
    QDateEdit,
    QDialog,
    QGridLayout,
    QHBoxLayout,
    QHeaderView,
    QLabel,
    QLineEdit,
    QMessageBox,
    QPushButton,
    QTableWidget,
    QTextBrowser,
    QVBoxLayout,
)

import attach_files
import cap_xang_store
import dinh_muc_override_store
import khoa_hoc_store
import khoa_tay
import phan_cong

_COT = ["Giáo viên", "Biển số xe", "Ca", "Số HV", "Định mức (lít/HV)"]
_GV, _XE, _CA, _HV, _DM = range(5)


def _gio(text):
    """'2026-12-29T16:53:46' -> '16:53 29/12/2026'."""
    try:
        return f"{datetime.fromisoformat(text):%H:%M %d/%m/%Y}"
    except (TypeError, ValueError):
        return text or "?"


def _so(text):
    return float(text.strip().replace(",", "."))


def combo_go_tim(muc, text=""):
    """Combobox gõ để tìm (chứa chữ đang gõ), nhận cả giá trị mới."""
    cb = QComboBox()
    cb.setEditable(True)
    cb.setInsertPolicy(QComboBox.InsertPolicy.NoInsert)
    cb.addItems(muc)
    cb.completer().setFilterMode(Qt.MatchFlag.MatchContains)
    cb.completer().setCompletionMode(QCompleter.CompletionMode.PopupCompletion)
    cb.lineEdit().setPlaceholderText("Gõ hoặc chọn...")
    cb.setCurrentIndex(cb.findText(text) if text else -1)
    cb.setEditText(text)
    return cb


def xe_moi_nhat_cua_gv(model):
    """{tên GV chuẩn hóa: xe của khóa mới nhất} - để điền sẵn."""
    return {attach_files.normalize_name(a["giao_vien"]): a["xe"] for a in sorted(
        model.all_assignments(), key=lambda a: QDate.fromString(a["tu_ngay"], "dd/MM/yyyy").toJulianDay())}


def hoi(parent, title, text):
    nut = QMessageBox.StandardButton
    return QMessageBox.question(parent, title, text, nut.Yes | nut.No, nut.No) == nut.Yes


def nguoi_la(model, groups):
    """Giáo viên/biển số app chưa từng có (có thể gõ nhầm)."""
    return ([g["giao_vien"] for g in groups if not model.is_known_teacher(g["giao_vien"])]
            + [f"xe {g['xe']}" for g in groups if not model.is_known_plate(g["xe"])])


class KhoaTayDialog(QDialog):
    def __init__(self, model, course=None, parent=None):
        super().__init__(parent)
        self.model, self.cu = model, course
        self.ma_khoa = None  # mã khóa vừa lưu
        self._xe_cua_gv = xe_moi_nhat_cua_gv(model)
        self._ds_gv = model.all_teachers()
        self._ds_xe = sorted({a["xe"] for a in model.all_assignments() if a["xe"]})

        self.setWindowTitle("Sửa khóa thêm tay" if course else "Thêm khóa học")
        self.resize(880, 480)
        root = QVBoxLayout(self)
        hd = QLabel("Dùng khi cần cấp xăng mà app quản lý giáo viên chưa có khóa này. Khi bên đó thêm khóa (trùng "
                    "<b>lớp</b> hoặc <b>mã khóa</b>), app tự lấy thông tin chính thức ghi đè lên, phiếu đã cấp được "
                    "giữ nguyên và chuyển sang khóa chính thức. Nhớ gõ đúng tên lớp. Giáo viên dạy cả lớp thì gõ <b>cả lớp</b> ở ô Số HV.")
        hd.setWordWrap(True)
        root.addWidget(hd)

        grid = QGridLayout()
        self.txt_lop = QLineEdit()
        self.txt_lop.setPlaceholderText("vd BK1126")
        self.txt_ma = QLineEdit()
        self.txt_ma.setPlaceholderText("Chưa có thì để trống")
        self.d_tu, self.d_den = QDateEdit(), QDateEdit()
        for d in (self.d_tu, self.d_den):
            d.setCalendarPopup(True)
            d.setDisplayFormat("dd/MM/yyyy")
        for i, (nhan, w) in enumerate((("Lớp (bắt buộc):", self.txt_lop), ("Mã khóa:", self.txt_ma),
                                       ("Từ ngày:", self.d_tu), ("Đến ngày:", self.d_den))):
            grid.addWidget(QLabel(nhan), i // 2, i % 2 * 2)
            grid.addWidget(w, i // 2, i % 2 * 2 + 1)
        grid.setColumnStretch(1, 1)
        grid.setColumnStretch(3, 1)
        root.addLayout(grid)

        self.tbl = QTableWidget(0, len(_COT))
        self.tbl.setHorizontalHeaderLabels(_COT)
        self.tbl.verticalHeader().setVisible(False)
        self.tbl.verticalHeader().setDefaultSectionSize(38)
        self.tbl.setSelectionBehavior(QAbstractItemView.SelectionBehavior.SelectRows)
        h = self.tbl.horizontalHeader()
        h.setSectionResizeMode(QHeaderView.ResizeMode.Interactive)
        h.setSectionResizeMode(_GV, QHeaderView.ResizeMode.Stretch)
        for c, r in ((_XE, 170), (_CA, 100), (_HV, 80), (_DM, 160)):
            self.tbl.setColumnWidth(c, r)
        root.addWidget(self.tbl, 1)

        row = QHBoxLayout()
        b = QPushButton("+ Thêm giáo viên/xe")
        b.clicked.connect(lambda: self._them_dong(focus=True))
        row.addWidget(b)
        b = QPushButton("Xóa dòng")
        b.clicked.connect(self._xoa_dong)
        row.addWidget(b)
        row.addStretch(1)
        b = QPushButton("Hủy")
        b.clicked.connect(self.reject)
        row.addWidget(b)
        self.btn_luu = QPushButton("Lưu khóa")
        self.btn_luu.setObjectName("primary")
        self.btn_luu.clicked.connect(self._luu)
        row.addWidget(self.btn_luu)
        root.addLayout(row)
        for w in self.findChildren(QPushButton):
            w.setAutoDefault(False)  # Enter trong ô nhập không tự lưu/đóng

        if course:
            self.txt_lop.setText(course.get("lop", ""))
            self.txt_ma.setText("" if course["ma_khoa"].startswith(khoa_tay.MA_TAM) else course["ma_khoa"])
            self.d_tu.setDate(QDate.fromString(course["tu_ngay"], "dd/MM/yyyy"))
            self.d_den.setDate(QDate.fromString(course["den_ngay"], "dd/MM/yyyy"))
            for g in course["groups"]:
                self._them_dong(g)
        else:
            self.d_tu.setDate(QDate.currentDate())
            self.d_den.setDate(QDate.currentDate().addMonths(3))
            self._them_dong()

    # ---------------- bảng giáo viên/xe ----------------
    def _them_dong(self, g=None, focus=False):
        r = self.tbl.rowCount()
        self.tbl.insertRow(r)
        g = g or {}
        gv, xe = combo_go_tim(self._ds_gv, g.get("giao_vien", "")), combo_go_tim(self._ds_xe, g.get("xe", ""))
        ca = combo_go_tim(["", "Ca 1", "Ca 2"], g.get("ca", ""))
        ca.lineEdit().setPlaceholderText("")
        hv, dm = QLineEdit(("Cả lớp" if g.get("day_ca_lop") else str(g["so_hoc_vien"])) if g else ""), QLineEdit()
        if g:
            gia_tri, goc, ov = self.model.group_dinh_muc(self.cu, g)
            dm.setText(f"{gia_tri:g}" if ov and ov.get("dinh_muc") is not None else "")
            dm.setProperty("cu", dm.text())
            gv.setProperty("goc", (g.get("xe", ""), g.get("giao_vien", ""), g.get("ca", "")))
        for c, w in ((_GV, gv), (_XE, xe), (_CA, ca), (_HV, hv), (_DM, dm)):
            self.tbl.setCellWidget(r, c, w)
        gv.currentTextChanged.connect(lambda t: self._doi_gv(t, xe))
        for w in (gv, xe):
            w.currentTextChanged.connect(lambda *_: self._goi_y_dm(gv, xe, dm))
        self._goi_y_dm(gv, xe, dm)
        if focus:
            gv.setFocus()

    def _doi_gv(self, ten, cb_xe):
        xe = self._xe_cua_gv.get(attach_files.normalize_name(ten))
        if xe:
            cb_xe.setCurrentText(xe)

    def _goi_y_dm(self, gv, xe, dm):
        goc, _ = self.model.lookup_dinh_muc(xe.currentText(), gv.currentText())
        dm.setPlaceholderText(f"{goc:g} (có sẵn)" if goc is not None else "chưa có, nhập vào")

    def _xoa_dong(self):
        rows = sorted({i.row() for i in self.tbl.selectedIndexes()} or
                      {r for r in range(self.tbl.rowCount()) for c in range(len(_COT))
                       if self.tbl.cellWidget(r, c).hasFocus() or self.tbl.cellWidget(r, c) is self.tbl.focusWidget()},
                      reverse=True) or [self.tbl.rowCount() - 1]
        for r in rows:
            if r >= 0:
                self.tbl.removeRow(r)

    def _doc_bang(self):
        """-> [(group, định mức|None, định mức có đổi?, gốc)]; ValueError nếu sai."""
        out, co = [], set()
        for r in range(self.tbl.rowCount()):
            w = [self.tbl.cellWidget(r, c) for c in range(len(_COT))]
            gv = " ".join(w[_GV].currentText().split())
            xe = w[_XE].currentText().strip()
            ca, hv, dm = w[_CA].currentText().strip(), w[_HV].text().strip(), w[_DM].text().strip()
            if not gv and not xe and not hv:
                continue
            nhan = f"Dòng {r + 1}"
            if not gv or not xe:
                raise ValueError(f"{nhan}: thiếu giáo viên hoặc biển số xe.")
            # Ghi đúng như tên/biển số đã có trong hệ thống.
            gv = next((t for t in self._ds_gv if attach_files.normalize_name(t) == attach_files.normalize_name(gv)), gv)
            xe = next((x for x in self._ds_xe if attach_files.normalize_plate(x) == attach_files.normalize_plate(xe)),
                      attach_files.normalize_plate(xe))
            ca_lop = "".join(attach_files.normalize_name(hv).split()) in ("CẢLỚP", "CALOP")
            if not ca_lop and not hv.isdigit():
                raise ValueError(f"{nhan}: Số HV phải là số nguyên (tổng định mức = định mức x số HV), hoặc gõ \"cả lớp\".")
            try:
                so_dm = _so(dm) if dm else None
                if so_dm is not None and so_dm < 0:
                    raise ValueError
            except ValueError:
                raise ValueError(f"{nhan}: Định mức \"{dm}\" không phải số lít hợp lệ (vd 105 hoặc 106.5).") from None
            k = (attach_files.normalize_name(gv), attach_files.normalize_plate(xe), ca.upper())
            if k in co:
                raise ValueError(f"{nhan}: {gv} - {xe} {ca} bị nhập 2 lần.")
            co.add(k)
            g = {"giao_vien": gv, "xe": xe, "ca": ca, "so_hoc_vien": 0 if ca_lop else int(hv)}
            if ca_lop:
                g["day_ca_lop"] = True
            out.append((g, so_dm,
                        dm != (w[_DM].property("cu") or ""), w[_GV].property("goc")))
        if not out:
            raise ValueError("Nhập ít nhất 1 giáo viên và xe.")
        for g, *_ in out:
            if g.get("day_ca_lop"):
                g["so_hoc_vien"] = phan_cong.so_hv_lop([d[0] for d in out])
        return out

    # ---------------- lưu ----------------
    def _hoi(self, title, text):
        return hoi(self, title, text)

    def _luu(self):
        lop = "".join(self.txt_lop.text().split()).upper()
        ma = " ".join(self.txt_ma.text().split()).upper()
        try:
            if not lop:
                raise ValueError("Nhập tên lớp (vd BK1126).")
            if self.d_den.date() < self.d_tu.date():
                raise ValueError("Đến ngày phải sau Từ ngày.")
            dong = self._doc_bang()
        except ValueError as e:
            QMessageBox.warning(self, "Chưa lưu được", str(e))
            return
        ma_cu = self.cu["ma_khoa"] if self.cu else None
        if not ma:
            ma = ma_cu if ma_cu and ma_cu.startswith(khoa_tay.MA_TAM) else khoa_tay.MA_TAM + khoa_tay.lop_key(lop)
        course = {"ma_khoa": ma, "lop": lop, "tu_ngay": self.d_tu.date().toString("dd/MM/yyyy"),
                  "den_ngay": self.d_den.date().toString("dd/MM/yyyy"), "groups": [d[0] for d in dong]}

        trung = khoa_tay.khoa_trung(course, [c for c in self.model.courses if c["ma_khoa"] != ma_cu])
        if trung is not None:
            ten = f"{trung.get('lop', '')} ({trung['ma_khoa']})"
            if not self.cu or trung.get("them_tay"):
                QMessageBox.warning(self, "Khóa đã có", f"Khóa {ten} đã có trong danh sách, không cần thêm nữa.")
                return
            if not self._hoi("Khóa đã có bên quản lý giáo viên",
                             f"App quản lý giáo viên đã có khóa {ten}.\n\nLưu thì khóa thêm tay này được thay bằng "
                             "thông tin chính thức, phiếu đã cấp chuyển sang khóa đó. Tiếp tục?"):
                return
        if not self._nhac_nguoi_la(dong) or not self._nhac_bo_gv(dong):
            return

        if ma_cu:
            cap_xang_store.doi_khoa(ma_cu, ma, lop)
            # Số đã sửa tay đi theo dòng của nó (kể cả khi đổi GV/xe/ca).
            theo = [(d[3], d[0]) for d in dong if d[3]]

            def dich(muc, xe, gv, ca):
                if muc == "so_hoc_vien":
                    return None  # số HV nằm ngay trong khóa
                for goc, g in theo:
                    if (attach_files.normalize_plate(goc[0]), attach_files.normalize_name(goc[1])) == (
                            attach_files.normalize_plate(xe), attach_files.normalize_name(gv)) and (
                            not ca or ca.upper() == goc[2].upper()):
                        return g["xe"], g["giao_vien"], g["ca"] if ca else ""
                return None

            dinh_muc_override_store.chuyen(ma_cu, ma, dich)
        khoa_hoc_store.save_course(course, ma_cu)
        for g, dm, doi, _goc in dong:
            if not doi:
                continue
            khoa = (ma, g["xe"], g["giao_vien"])
            goc, _ = self.model.lookup_dinh_muc(g["xe"], g["giao_vien"])
            if dm is None or dm == goc:
                dinh_muc_override_store.clear_override(*khoa, g["ca"])
            else:
                dinh_muc_override_store.set_dinh_muc_hv(*khoa, dm, "nhập lúc thêm khóa tay", g["ca"])
        self.ma_khoa = ma
        self.accept()

    def _nhac_nguoi_la(self, dong):
        la = nguoi_la(self.model, [d[0] for d in dong])
        return not la or self._hoi("Tên/biển số mới", "Chưa có trong danh sách của app:\n\n- " + "\n- ".join(la)
                                   + "\n\nBạn gõ đúng rồi chứ?")

    def _nhac_bo_gv(self, dong):
        if not self.cu:
            return True
        con = {attach_files.normalize_name(g["giao_vien"]) for g, *_ in dong}
        bo = {}
        for p in khoa_tay.phieu_cua(self.cu["ma_khoa"]):
            if attach_files.normalize_name(p.get("giao_vien", "")) not in con:
                bo[p["giao_vien"]] = bo.get(p["giao_vien"], 0) + 1
        return not bo or self._hoi(
            "Giáo viên đã có phiếu", "Đã cấp xăng trong khóa này cho giáo viên không còn trong bảng:\n\n- "
            + "\n- ".join(f"{gv}: {n} phiếu" for gv, n in bo.items())
            + "\n\nCác phiếu đó sẽ không khớp phân công nữa. Vẫn lưu?")


class ThongBaoGhiDe(QDialog):
    def __init__(self, muc, lich_su=False, parent=None):
        super().__init__(parent)
        self.setWindowTitle("Các khóa thêm tay đã được ghi đè" if lich_su else "Khóa thêm tay vừa được ghi đè")
        self.resize(680, 440)
        v = QVBoxLayout(self)
        dau = QLabel("App quản lý giáo viên đã có các khóa dưới đây, app đã thay khóa thêm tay bằng thông tin chính thức.")
        dau.setWordWrap(True)
        v.addWidget(dau)
        self.txt = QTextBrowser()
        self.txt.setHtml("<hr>".join(self._html(m) for m in muc) or "Chưa có khóa thêm tay nào được ghi đè.")
        v.addWidget(self.txt, 1)
        row = QHBoxLayout()
        row.addStretch(1)
        b = QPushButton("Đóng" if lich_su else "Đã hiểu")
        b.setObjectName("primary")
        b.clicked.connect(self.accept)
        row.addWidget(b)
        v.addLayout(row)

    @staticmethod
    def _html(m):
        e = html.escape
        def ds(dong):
            return "<ul>" + "".join(f"<li>{e(d)}</li>" for d in dong) + "</ul>"
        out = f"<p><b>Khóa {e(m['lop'])}</b> - mã {e(m['ma_moi'])} (dữ liệu quản lý giáo viên lúc {e(_gio(m['luc']))})</p>"
        out += "<p>Thông tin đã đổi:</p>" + ds(m["khac"]) if m["khac"] else "<p>Thông tin nhập tay giống hệt bản chính thức.</p>"
        out += (f"<p>Đã chuyển {m['so_phieu']} phiếu ({m['so_lit']:g} lít) sang khóa chính thức. Định mức và điều chỉnh "
                "lít đã sửa tay được giữ, số học viên lấy theo bản chính thức.</p>" if m["so_phieu"]
                else "<p>Khóa này chưa cấp phiếu nào.</p>")
        if m["phieu_lech"]:
            out += ("<p style='color:#b3261e'><b>Cần xem lại:</b> đã cấp cho giáo viên không có trong phân công chính thức:</p>"
                    + ds(m["phieu_lech"]))
        return out
