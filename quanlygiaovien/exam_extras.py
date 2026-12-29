"""Kết quả thi tốt nghiệp (các lần trượt/vắng + lần đạt) và kết quả sát hạch
(mọi lần thi) của học viên - DÙNG CHUNG cho tab TRA CỨU và PHÂN XE:

- load_exam_extras / exam_extra_values: đọc + tóm tắt cho bảng/báo cáo.
- ExamExtrasProvider: nạp 1 lần ở thread riêng (file kết quả thi tốt nghiệp
  to, lần đầu mất hơn chục giây) rồi báo cho mọi tab qua tín hiệu `loaded` -
  2 tab không phải mỗi tab tự đọc lại.
- StudentExamDetail: khung chi tiết các lần thi tốt nghiệp + các lần sát
  hạch của 1 học viên.
- KyTotNghiepPanel: mọi học viên đạt/trượt/vắng của 1 KỲ thi tốt nghiệp
  (kỳ = "Ngày TN" ở sheet TỔNGHỢP, = "Ghi chú" ở sheet TRƯỢT/VẮNG).

CHỈ dùng trong app - file kết quả có thông tin cá nhân học viên, KHÔNG đưa
lên web."""
from datetime import datetime

from PySide6.QtCore import QObject, Qt, QThread, Signal
from PySide6.QtGui import QBrush, QColor
from PySide6.QtWidgets import (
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
import ket_qua_sat_hach
import ket_qua_tot_nghiep
import publish_data
from excel_filter import SORT_ROLE, SortItem, TableFilter
from table_expand import add_expand_button

_MAU_DAT = QColor("#1a7f37")
_MAU_ROT = QColor("#b3261e")
_MAU_VANG = QColor("#9a6700")


EMPTY_EXTRAS = ({}, {}, {}, [])


def load_exam_extras(model):
    """-> (kqsh_by_student, truot_vang, tn_by_student, tn_records):
    kết quả sát hạch (mọi lần thi), các lần trượt/vắng thi tốt nghiệp, mọi
    lần thi tốt nghiệp (đạt/trượt/vắng, có kỳ) theo (họ tên, ngày sinh), và
    danh sách phẳng các lần thi tốt nghiệp (để chọn theo kỳ)."""
    sources = publish_data.load_data_sources()
    kqsh_records, _ = ket_qua_sat_hach.load_all(
        sources.get("ket_qua_sat_hach_files", []), model.courses
    )
    tn_records, _ = ket_qua_tot_nghiep.load_ket_qua_ky(sources.get("ket_qua_thi_files", []))
    # Ngày sinh trong file kết quả tốt nghiệp gõ lệch biên chế -> vẫn ghép.
    ket_qua_sat_hach.gan_key_bien_che(
        tn_records, ket_qua_sat_hach.build_student_index(model.courses).keys()
    )
    return (
        ket_qua_sat_hach.group_by_student(kqsh_records),
        ket_qua_tot_nghiep.truot_vang_of(tn_records),
        ket_qua_tot_nghiep.by_student(tn_records),
        tn_records,
    )


def student_key(hv):
    return ket_qua_sat_hach.student_key(hv.get("ho_ten", ""), hv.get("ngay_sinh", ""))


def ngay_sinh_lech(hv, extras):
    """Ngày sinh ghi trong file kết quả thi (sát hạch/tốt nghiệp) KHÁC biên
    chế nhưng vẫn được ghép (xem ket_qua_sat_hach.ghep_lech_ngay_sinh) ->
    danh sách các ngày sinh đó (rỗng nếu khớp đúng)."""
    if not extras:
        return []
    key = student_key(hv)
    recs = list(extras[0].get(key, [])) + list(extras[2].get(key, []))
    return sorted({r["ngay_sinh"] for r in recs if r.get("ngay_sinh_bien_che")})


def canh_bao_ngay_sinh(hv, extras):
    lech = ngay_sinh_lech(hv, extras)
    if not lech:
        return ""
    return (f"⚠ Ngày sinh trong file kết quả thi là {', '.join(lech)} - biên chế ghi "
            f"{hv.get('ngay_sinh', '')}: kiểm tra và sửa lại cho đúng.")


def exam_extra_values(hv, extras):
    """-> [ghi chú trượt/vắng TN (ghi rõ ngày từng đợt), kết quả sát hạch,
    ghi chú các lần rớt sát hạch] của 1 học viên (rỗng nếu không có).
    Ngày sinh lệch file kết quả -> thêm cảnh báo vào cột kết quả sát hạch."""
    kqsh_by_student, truot_vang = extras[0], extras[1]
    key = student_key(hv)
    _so_truot, _so_vang, ghi_chu_tn = ket_qua_tot_nghiep.summarize(truot_vang.get(key, []))
    ket_qua_sh, ghi_chu_rot = ket_qua_sat_hach.summarize_attempts(kqsh_by_student.get(key, []))
    canh_bao = canh_bao_ngay_sinh(hv, extras)
    if canh_bao:
        ket_qua_sh = f"{ket_qua_sh} {canh_bao}".strip()
    return [ghi_chu_tn, ket_qua_sh, ghi_chu_rot]


def tot_nghiep_attempts(hv, extras):
    """Các lần thi tốt nghiệp của học viên, theo kỳ: mọi lần Đạt/Trượt/Vắng
    trong file kết quả thi (kỳ = Ngày TN / Ghi chú); file không có lần Đạt
    mà biên chế có ngày tốt nghiệp thì thêm lần Đạt đó.
    -> list {loai, ngay (= kỳ), noi_dung, khoa, hang}."""
    lans = [
        {"loai": l["loai"], "ngay": l["ky"], "noi_dung": l["noi_dung"],
         "khoa": l["khoa"], "hang": l["hang"]}
        for l in extras[2].get(student_key(hv), [])
    ]
    has_dat = any(l["loai"] == ket_qua_tot_nghiep.LOAI_DAT for l in lans)
    if not has_dat and ((hv.get("ket_qua_thi") or "").strip() or hv.get("ngay_tot_nghiep")):
        lans.append({
            "loai": hv.get("ket_qua_thi") or ket_qua_tot_nghiep.LOAI_DAT,
            "ngay": ket_qua_tot_nghiep.normalize_ky(hv.get("ngay_tot_nghiep", "")),
            "noi_dung": "", "khoa": "(biên chế)", "hang": "",
        })
    lans.sort(key=lambda l: ket_qua_sat_hach._date_key(l["ngay"]))
    return lans


def sat_hach_attempts(hv, extras):
    return list(extras[0].get(student_key(hv), []))


class _Worker(QThread):
    finished_result = Signal(object)

    def __init__(self, model, parent=None):
        super().__init__(parent)
        self.model = model

    def run(self):
        try:
            self.finished_result.emit(load_exam_extras(self.model))
        except Exception:  # thiếu/hỏng file - bảng vẫn hiện, chỉ không có kết quả
            self.finished_result.emit(None)


class ExamExtrasProvider(QObject):
    """Nạp kết quả thi ở nền, dùng chung mọi tab - lấy bằng provider(model)."""

    loaded = Signal()

    def __init__(self, model):
        super().__init__()
        self.model = model
        self.extras = None  # None = đang nạp
        self._worker = None
        self._pending = False

    def reload(self):
        if self._worker is not None and self._worker.isRunning():
            self._pending = True
            return
        self._worker = _Worker(self.model, self)
        self._worker.finished_result.connect(self._on_done)
        self._worker.start()

    def _on_done(self, extras):
        self.extras = extras or EMPTY_EXTRAS
        if self._pending:
            self._pending = False
            self.reload()
        self.loaded.emit()


_providers = {}


def provider(model):
    """ExamExtrasProvider dùng chung cho `model` (tạo + bắt đầu nạp lần đầu)."""
    p = _providers.get(id(model))
    if p is None:
        p = _providers[id(model)] = ExamExtrasProvider(model)
        p.reload()
    return p


def _color_for(text):
    f = ket_qua_sat_hach._fold(text)
    if f.startswith("DAT"):
        return _MAU_DAT
    if "VANG" in f:
        return _MAU_VANG
    if f:
        return _MAU_ROT
    return None


def _mon(diem, kq):
    kq = ket_qua_sat_hach.mon_status(kq)
    if not kq:
        return ""
    # Chỉ ghi điểm khi là số ("x"/"X" trong file = không chấm điểm).
    diem = (diem or "").strip()
    return f"{kq} ({diem})" if diem and any(ch.isdigit() for ch in diem) else kq


TN_COLUMNS = ["Lần", "Kỳ (ngày thi)", "Kết quả", "Nội dung trượt/vắng", "Khóa (file kết quả)", "Hạng"]
SH_COLUMNS = ["Lần", "Kỳ SH (ngày sát hạch)", "Mã kỳ SH", "Hạng", "Nội dung SH",
              "Lý thuyết", "Hình", "Đường", "Kết quả sát hạch"]


class StudentExamDetail(QWidget):
    """Chi tiết các lần thi tốt nghiệp + các lần sát hạch của 1 học viên."""

    def __init__(self, parent=None):
        super().__init__(parent)
        v = QVBoxLayout(self)
        v.setContentsMargins(0, 0, 0, 0)
        self.lbl = QLabel("Chọn 1 học viên để xem các lần thi tốt nghiệp và sát hạch.")
        self.lbl.setWordWrap(True)
        self.lbl.setTextInteractionFlags(Qt.TextSelectableByMouse)
        v.addWidget(self.lbl)
        split = QSplitter(Qt.Vertical)
        self.tbl_tn = self._table(TN_COLUMNS)
        self.tbl_sh = self._table(SH_COLUMNS)
        for title, tbl in (("Các lần thi tốt nghiệp:", self.tbl_tn), ("Các lần sát hạch:", self.tbl_sh)):
            w = QWidget()
            wl = QVBoxLayout(w)
            wl.setContentsMargins(0, 4, 0, 0)
            lb = QLabel(title)
            lb.setStyleSheet("font-weight: 600;")
            wl.addWidget(lb)
            wl.addWidget(tbl)
            split.addWidget(w)
        v.addWidget(split, 1)

    @staticmethod
    def _table(columns):
        t = QTableWidget(0, len(columns))
        t.setHorizontalHeaderLabels(columns)
        t.setEditTriggers(QTableWidget.NoEditTriggers)
        t.setAlternatingRowColors(True)
        t.verticalHeader().setVisible(False)
        t.horizontalHeader().setStretchLastSection(True)
        t.horizontalHeader().setSectionResizeMode(QHeaderView.ResizeToContents)
        return t

    @staticmethod
    def _fill(tbl, rows, result_col):
        tbl.setRowCount(len(rows))
        for r, values in enumerate(rows):
            for c, val in enumerate(values):
                item = QTableWidgetItem(str(val))
                if c in result_col:
                    color = _color_for(val)
                    if color is not None:
                        item.setForeground(QBrush(color))
                tbl.setItem(r, c, item)

    def clear(self, text="Chọn 1 học viên để xem các lần thi tốt nghiệp và sát hạch."):
        self.lbl.setText(text)
        self.tbl_tn.setRowCount(0)
        self.tbl_sh.setRowCount(0)

    def set_student(self, hv, extras, khoa_text=""):
        if hv is None:
            self.clear()
            return
        head = f"<b>{hv.get('ho_ten', '')}</b> - ngày sinh {hv.get('ngay_sinh', '') or '?'}"
        if khoa_text:
            head += f" - {khoa_text}"
        if hv.get("ghi_chu"):
            head += f" - ghi chú: {hv['ghi_chu']}"
        if extras is None:
            self.lbl.setText(head + "<br><i>Đang tải kết quả thi...</i>")
            self.tbl_tn.setRowCount(0)
            self.tbl_sh.setRowCount(0)
            return
        tn = tot_nghiep_attempts(hv, extras)
        sh = sat_hach_attempts(hv, extras)
        self._fill(self.tbl_tn, [
            [i, l["ngay"], l["loai"], l["noi_dung"], l["khoa"], l.get("hang", "")]
            for i, l in enumerate(tn, start=1)
        ], result_col={2})
        self._fill(self.tbl_sh, [
            [r.get("lan_thi", i), r.get("ngay_sh", ""), r.get("ma_ky", ""), r.get("hang", ""),
             r.get("noi_dung", ""), _mon(r.get("lt_diem"), r.get("lt_kq")),
             _mon(r.get("h_diem"), r.get("h_kq")), _mon(r.get("d_diem"), r.get("d_kq")),
             r.get("ket_qua", "")]
            for i, r in enumerate(sh, start=1)
        ], result_col={5, 6, 7, 8})
        notes = []
        if not tn:
            notes.append("chưa có kết quả thi tốt nghiệp")
        if not sh:
            notes.append("chưa có kết quả sát hạch")
        self.lbl.setText(head + (f"<br><i>({'; '.join(notes)})</i>" if notes else ""))


# ---------------- kết quả theo KỲ thi tốt nghiệp ----------------
TAT_CA = "(Tất cả)"
KET_QUA_CHOICES = [TAT_CA, "Đạt", "Trượt", "Vắng", "Trượt + Vắng"]


def ky_choices(extras):
    """[(nhãn, kỳ)] cho ô chọn kỳ - kỳ mới nhất lên đầu, nhãn kèm số đạt/
    trượt/vắng, vd "18/12/2026 - 73 đạt, 12 trượt, 5 vắng"."""
    if not extras:
        return []
    out = []
    for ky, dat, truot, vang in ket_qua_tot_nghiep.ky_list(extras[3]):
        parts = [f"{dat} đạt"]
        if truot:
            parts.append(f"{truot} trượt")
        if vang:
            parts.append(f"{vang} vắng")
        out.append((f"{ky or '(không rõ kỳ)'} - {', '.join(parts)}", ky))
    return out


def keys_of_ky(extras, ky, loai=TAT_CA):
    """Tập key học viên có lần thi tốt nghiệp ở kỳ `ky` (lọc theo kết quả)."""
    return {r["key"] for r in records_of_ky(extras, ky, loai)}


def records_of_ky(extras, ky, loai=TAT_CA):
    if not extras:
        return []
    out = []
    for r in extras[3]:
        if r["ky"] != ky:
            continue
        if loai == "Trượt + Vắng":
            if r["loai"] == ket_qua_tot_nghiep.LOAI_DAT:
                continue
        elif loai not in ("", TAT_CA) and r["loai"] != loai:
            continue
        out.append(r)
    return out


def app_student_index(model):
    """key học viên -> [(khóa, nhóm GV/xe, hv)] trong biên chế (data.json)."""
    idx = {}
    for c in model.courses:
        for g in c.get("groups", []):
            for hv in g.get("hoc_vien", []):
                idx.setdefault(student_key(hv), []).append((c, g, hv))
    return idx


KY_COLUMNS = [
    "Stt", "Họ và tên", "Ngày sinh", "Kết quả TN", "Nội dung trượt/vắng",
    "Khóa (file TN)", "Hạng", "Khóa/lớp (biên chế)", "Giáo viên", "Xe",
    "Kết quả sát hạch", "Các lần thi rớt sát hạch", "Ghi chú (biên chế)",
]
_KY_RESULT_COL = 3


def _date_sort(text):
    return ket_qua_sat_hach._date_key(text).strftime("%Y%m%d")


class KyTotNghiepPanel(QWidget):
    """Bảng mọi học viên đạt/trượt/vắng của 1 kỳ thi tốt nghiệp, kèm GV/xe
    (ghép với biên chế) + kết quả sát hạch; chọn 1 dòng hiện các lần thi
    của học viên đó ở khung dưới. Gọi show_ky(...) để đổ dữ liệu."""

    def __init__(self, model, parent=None):
        super().__init__(parent)
        self.model = model
        self._rows = []  # [(record TN, hv biên chế hoặc None, nhãn khóa)]
        self._extras = None
        self._ky = None
        self._loai = TAT_CA
        v = QVBoxLayout(self)
        v.setContentsMargins(0, 0, 0, 0)
        top = QHBoxLayout()
        self.lbl = QLabel("Chọn kỳ tốt nghiệp ở ô \"Kỳ tốt nghiệp\" phía trên.")
        self.lbl.setWordWrap(True)
        top.addWidget(self.lbl, 1)
        self.btn_clear_filter = QPushButton("Xóa lọc cột")
        self.btn_clear_filter.setEnabled(False)
        self.btn_clear_filter.clicked.connect(lambda: self.col_filter.clear_all())
        top.addWidget(self.btn_clear_filter)
        self.btn_export = QPushButton("Xuất Excel...")
        self.btn_export.setToolTip("Xuất các dòng đang hiện (sau lọc cột ▼) ra file Excel.")
        self.btn_export.clicked.connect(self._on_export)
        top.addWidget(self.btn_export)
        v.addLayout(top)

        # Bảng bên trái, chi tiết các lần thi bên phải (màn hình rộng, khung
        # dưới của tab thường thấp - xếp dọc thì bảng chỉ còn vài dòng).
        split = QSplitter(Qt.Horizontal)
        box = QWidget()
        bl = QVBoxLayout(box)
        bl.setContentsMargins(0, 0, 0, 0)
        self.table = QTableWidget(0, len(KY_COLUMNS))
        self.col_filter = TableFilter(self.table)  # TRƯỚC khi chỉnh header
        self.col_filter.changed.connect(self._on_filter_changed)
        self.table.setHorizontalHeaderLabels(KY_COLUMNS)
        self.table.setEditTriggers(QTableWidget.NoEditTriggers)
        self.table.setSelectionBehavior(QTableWidget.SelectRows)
        self.table.setSelectionMode(QTableWidget.SingleSelection)
        self.table.setAlternatingRowColors(True)
        self.table.verticalHeader().setVisible(False)
        self.table.horizontalHeader().setSectionResizeMode(QHeaderView.Interactive)
        self.table.horizontalHeader().setSortIndicator(1, Qt.AscendingOrder)
        self.table.setSortingEnabled(True)
        self.table.itemSelectionChanged.connect(self._on_selected)
        bl.addWidget(self.table, 1)
        split.addWidget(box)
        add_expand_button(
            self.table, "Kết quả kỳ tốt nghiệp",
            actions=[("Xóa lọc cột", lambda: self.col_filter.clear_all()),
                     ("Xuất Excel...", self._on_export)],
        )
        self.detail = StudentExamDetail()
        split.addWidget(self.detail)
        split.setStretchFactor(0, 3)
        split.setStretchFactor(1, 2)
        v.addWidget(split, 1)

    def show_ky(self, ky, loai, extras):
        self._ky, self._loai, self._extras = ky, loai, extras
        self.detail.clear("Chọn 1 học viên ở bảng trên để xem các lần thi tốt nghiệp và sát hạch.")
        if extras is None:
            self.lbl.setText("<i>Đang tải kết quả thi...</i>")
            self.table.setRowCount(0)
            return
        if ky is None:
            self._rows = []
            self.lbl.setText("Chọn kỳ tốt nghiệp ở ô \"Kỳ tốt nghiệp\" phía trên.")
            self.table.setRowCount(0)
            return
        idx = app_student_index(self.model)
        self._rows = []
        for r in records_of_ky(extras, ky, loai):
            matches = idx.get(r["key"], [])
            # Học viên có ở nhiều khóa (bảo lưu): ưu tiên khóa trùng mã trong
            # file TN, không thì khóa mới nhất (cuối danh sách).
            pick = None
            for c, g, hv in matches:
                if c.get("ma_khoa") and c["ma_khoa"] in r["khoa"]:
                    pick = (c, g, hv)
            if pick is None and matches:
                pick = matches[-1]
            self._rows.append((r, pick))
        self._render()

    def _row_values(self, r, pick):
        if pick is not None:
            c, g, hv = pick
            khoa = f"{c.get('ma_khoa', '')} - {c.get('lop', '')}".strip(" -")
            gv, xe, ghi_chu = g.get("giao_vien", ""), g.get("xe", ""), hv.get("ghi_chu", "")
        else:
            khoa, gv, xe, ghi_chu = "(không có trong biên chế)", "", "", ""
        ket_qua_sh, ghi_chu_rot = ket_qua_sat_hach.summarize_attempts(
            self._extras[0].get(r["key"], [])
        )
        return [r["ho_ten"], r["ngay_sinh"], r["loai"], r["noi_dung"], r["khoa"], r["hang"],
                khoa, gv, xe, ket_qua_sh, ghi_chu_rot, ghi_chu]

    def _render(self):
        t = self.table
        t.setSortingEnabled(False)
        t.setRowCount(len(self._rows))
        for i, (r, pick) in enumerate(self._rows):
            vals = [str(i + 1)] + self._row_values(r, pick)
            for col, val in enumerate(vals):
                item = SortItem(str(val))
                if col == 0:
                    item.setData(SORT_ROLE, i + 1)
                    item.setData(Qt.UserRole, i)
                elif col == 1:  # theo TÊN (từ cuối), rồi họ - như mọi danh sách tên
                    item.setData(SORT_ROLE, "\x00".join(
                        ket_qua_sat_hach._fold(x) for x in attach_files.given_name_sort_key(val)))
                elif col == 2:
                    item.setData(SORT_ROLE, _date_sort(val))
                if col in (_KY_RESULT_COL, 10):
                    color = _color_for(val)
                    if color is not None:
                        item.setForeground(QBrush(color))
                if pick is None and col == 7:
                    item.setForeground(QBrush(QColor("#888")))
                t.setItem(i, col, item)
        t.setSortingEnabled(True)
        t.resizeColumnsToContents()
        for col in range(t.columnCount()):
            if t.columnWidth(col) > 320:
                t.setColumnWidth(col, 320)
        self.col_filter.apply()

    def _visible(self):
        out = []
        for row in range(self.table.rowCount()):
            if self.table.isRowHidden(row):
                continue
            item = self.table.item(row, 0)
            i = item.data(Qt.UserRole) if item else None
            if i is not None and 0 <= i < len(self._rows):
                out.append(self._rows[i])
        return out

    def _on_filter_changed(self):
        rows = self._visible()
        self.btn_clear_filter.setEnabled(self.col_filter.is_active())
        if self._extras is None or not self._rows and self._ky is None:
            return
        dat = sum(1 for r, _ in rows if r["loai"] == ket_qua_tot_nghiep.LOAI_DAT)
        truot = sum(1 for r, _ in rows if r["loai"] == "Trượt")
        vang = sum(1 for r, _ in rows if r["loai"] == "Vắng")
        ngoai = sum(1 for _, pick in rows if pick is None)
        sh_dat = sum(
            1 for r, _ in rows
            if (self._extras[0].get(r["key"]) or [{}])[-1].get("trang_thai") == "Đạt"
        )
        text = (
            f"Kỳ tốt nghiệp <b>{self._ky or '(không rõ kỳ)'}</b>"
            + (f" ({self._loai})" if self._loai != TAT_CA else "")
            + f": <b>{len(rows)}</b> học viên — "
            f"<span style='color:#1a7f37'>Đạt {dat}</span> — "
            f"<span style='color:#b3261e'>Trượt {truot}</span> — "
            f"<span style='color:#9a6700'>Vắng {vang}</span>"
            f" — đã đạt sát hạch: {sh_dat}"
        )
        if ngoai:
            text += f" — {ngoai} không có trong biên chế xe (không ghép được GV/xe)"
        self.lbl.setText(text)

    def _on_selected(self):
        items = self.table.selectedItems()
        if not items:
            return
        item0 = self.table.item(items[0].row(), 0)
        i = item0.data(Qt.UserRole) if item0 else None
        if i is None or not (0 <= i < len(self._rows)):
            return
        r, pick = self._rows[i]
        if pick is not None:
            c, g, hv = pick
            khoa_text = f"khóa {c.get('ma_khoa', '')}, GV {g.get('giao_vien', '')}, xe {g.get('xe', '')}"
        else:
            hv = {"ho_ten": r["ho_ten"], "ngay_sinh": r["ngay_sinh"]}
            khoa_text = f"khóa {r['khoa']} (không có trong biên chế xe)"
        self.detail.set_student(hv, self._extras, khoa_text)

    def _on_export(self):
        rows = self._visible()
        if not rows:
            QMessageBox.information(self.window(), "Không có dữ liệu", "Không có dòng nào đang hiển thị để xuất.")
            return
        from openpyxl import Workbook
        from tab_tra_cuu import _add_filter_table

        ky_file = (self._ky or "khong_ro").replace("/", "-")
        default = f"KetQuaTotNghiep_Ky_{ky_file}_{datetime.now():%Y%m%d_%H%M}.xlsx"
        path, _ = QFileDialog.getSaveFileName(self.window(), "Xuất kết quả kỳ tốt nghiệp", default,
                                              "Excel Files (*.xlsx)")
        if not path:
            return
        try:
            wb = Workbook()
            ws = wb.active
            ws.title = f"Kỳ {ky_file}"[:31]
            ws.append(KY_COLUMNS)
            for n, (r, pick) in enumerate(rows, start=1):
                ws.append([n] + self._row_values(r, pick))
            _add_filter_table(ws, "TblKyTN", 1)
            wb.save(path)
        except Exception as exc:
            QMessageBox.warning(self.window(), "Không xuất được", str(exc))
            return
        from export_done import show_export_done

        show_export_done(self.window(), f"Đã xuất {len(rows)} học viên:\n{path}", path)
