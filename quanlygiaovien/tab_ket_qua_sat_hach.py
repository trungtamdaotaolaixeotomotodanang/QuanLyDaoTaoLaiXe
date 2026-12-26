"""Tab KẾT QUẢ SÁT HẠCH: xem kết quả các kỳ sát hạch của học viên trường
(đọc từ các file trong DuLieuGTCC/KẾT QUẢ SÁT HẠCH - xem ket_qua_sat_hach.py),
ghép với biên chế xe để biết khóa/lớp, giáo viên, xe. Hiện ĐỦ các lần thi
của từng học viên. Chỉ xem trong app - không đưa lên web."""
from datetime import datetime
from pathlib import Path

from openpyxl import Workbook
from PySide6.QtCore import Qt
from PySide6.QtGui import QColor
from PySide6.QtWidgets import (
    QCheckBox,
    QComboBox,
    QFileDialog,
    QGroupBox,
    QHBoxLayout,
    QHeaderView,
    QLabel,
    QLineEdit,
    QMessageBox,
    QPushButton,
    QSplitter,
    QTableWidget,
    QTableWidgetItem,
    QTabWidget,
    QVBoxLayout,
    QWidget,
)

import attach_files
import exam_extras
import ket_qua_sat_hach as kqsh
import publish_data
from excel_filter import TableFilter
from tab_tra_cuu import _add_filter_table
from table_expand import add_expand_button

_ROW_ROLE = Qt.ItemDataRole.UserRole + 2  # vị trí lượt thi trong self._rows

TAT_CA = "(Tất cả)"
CHUA_GHEP = "(Chưa ghép được với biên chế xe)"

MAIN_COLUMNS = [
    "Ngày SH", "Kỳ SH", "SBD", "Họ và tên", "Ngày sinh", "Hạng", "Nội dung SH",
    "Lý thuyết", "Hình", "Đường", "Kết quả", "Lần thi", "Lớp", "Giáo viên", "Xe",
]
HISTORY_COLUMNS = [
    "Lần thi", "Ngày SH", "Kỳ SH", "SBD", "Hạng", "Nội dung SH",
    "Lý thuyết", "Hình", "Đường", "Kết quả", "File",
]
SUMMARY_COLUMNS = ["Lượt thi", "Học viên", "Đạt", "Rớt", "Vắng", "Tỷ lệ đạt"]

_COLORS = {"Đạt": QColor("#1e7e34"), "Rớt": QColor("#c82333"), "Vắng": QColor("#d97706")}
_BG_CHUA_GHEP = QColor("#fff3b0")


def _date_sort(text):
    try:
        return datetime.strptime(text, "%d/%m/%Y").strftime("%Y%m%d")
    except ValueError:
        return text


class _Item(QTableWidgetItem):
    """Ô bảng sort theo khóa riêng (ngày dd/mm/yyyy, số) thay vì theo chữ."""

    def __init__(self, text, sort_key=None):
        super().__init__(text)
        # Chữ: sắp theo dạng bỏ dấu (Đ cạnh D, không xếp sau Z như mã Unicode).
        self._key = sort_key if sort_key is not None else kqsh._fold(text)

    def __lt__(self, other):
        if isinstance(other, _Item):
            try:
                return self._key < other._key
            except TypeError:
                return str(self._key) < str(other._key)
        # KHÔNG gọi super().__lt__ (PySide gọi ngược lại __lt__ -> đệ quy vô hạn).
        return self.text() < other.text()


def _mon_text(status, diem):
    if not status:
        return "—"
    if status == "Đạt" and diem and diem.strip().upper() != "X":
        return f"Đạt ({diem})"
    return status


def _status_item(text, status):
    item = _Item(text)
    if status in _COLORS:
        item.setForeground(_COLORS[status])
    return item


class KetQuaSatHachTab(QWidget):
    def __init__(self, model, parent=None):
        super().__init__(parent)
        self.model = model
        self.records = []
        self.warnings = []
        self._rows = []  # các lượt thi đang hiển thị (sau lọc)
        self._ky_tn_keys = None  # học viên của kỳ tốt nghiệp đang chọn (None = mọi kỳ)
        # Kết quả thi tốt nghiệp (có kỳ) - nạp nền, dùng chung với TRA CỨU.
        self._provider = exam_extras.provider(model)
        self._provider.loaded.connect(self._fill_ky_tn)
        self._build_ui()
        self.refresh()
        self._fill_ky_tn()

    # ---------------- giao diện ----------------
    def _build_ui(self):
        outer = QVBoxLayout(self)

        box = QGroupBox("Lọc kết quả sát hạch (chỉ học viên Trường GTCC)")
        box_layout = QVBoxLayout(box)
        row1 = QHBoxLayout()
        row2 = QHBoxLayout()
        box_layout.addLayout(row1)
        box_layout.addLayout(row2)

        def combo(label, row, stretch=1):
            row.addWidget(QLabel(label))
            cbo = QComboBox()
            cbo.currentIndexChanged.connect(self._apply_filter)
            row.addWidget(cbo, stretch)
            return cbo

        self.cbo_ky = combo("Kỳ sát hạch:", row1, 2)
        self.cbo_ky_tn = combo("Kỳ tốt nghiệp:", row1, 2)
        self.cbo_ky_tn.setToolTip(
            "Chỉ hiện kết quả sát hạch của học viên thi tốt nghiệp ở kỳ này (kỳ = \"Ngày TN\" "
            "trong file kết quả thi tốt nghiệp) - xem học viên kỳ đó đạt/rớt sát hạch ra sao."
        )
        self.cbo_ky_tn.currentIndexChanged.disconnect(self._apply_filter)
        self.cbo_ky_tn.currentIndexChanged.connect(self._on_ky_tn_changed)
        self.cbo_hang = combo("Hạng:", row1)
        self.cbo_ket_qua = combo("Kết quả:", row1)
        self.cbo_noi_dung = combo("Nội dung:", row1)

        self.cbo_gv = combo("Giáo viên:", row2, 2)
        self.cbo_gv.setEditable(True)
        self.cbo_gv.setInsertPolicy(QComboBox.NoInsert)
        # Ô gõ được - lọc theo cả chữ đang gõ, không chỉ khi chọn trong danh sách.
        self.cbo_gv.currentIndexChanged.disconnect(self._apply_filter)
        self.cbo_gv.currentTextChanged.connect(self._apply_filter)
        row2.addWidget(QLabel("Tìm tên học viên:"))
        self.txt_search = QLineEdit()
        self.txt_search.setPlaceholderText("Nhập họ tên...")
        self.txt_search.setClearButtonEnabled(True)
        self.txt_search.textChanged.connect(self._apply_filter)
        row2.addWidget(self.txt_search, 2)
        self.chk_latest = QCheckBox("Chỉ lần thi mới nhất")
        self.chk_latest.setToolTip(
            "Bỏ chọn để xem đủ mọi lần thi (mặc định). Chọn để mỗi học viên chỉ "
            "còn 1 dòng - lần thi gần nhất."
        )
        self.chk_latest.toggled.connect(self._apply_filter)
        row2.addWidget(self.chk_latest)
        self.btn_clear_col_filter = QPushButton("Xóa lọc cột")
        self.btn_clear_col_filter.setToolTip("Bỏ mọi lọc đã chọn bằng nút ▼ trên tiêu đề cột của bảng.")
        self.btn_clear_col_filter.setEnabled(False)
        self.btn_clear_col_filter.clicked.connect(lambda: self.col_filter.clear_all())
        row2.addWidget(self.btn_clear_col_filter)
        self.btn_export = QPushButton("Xuất Excel...")
        self.btn_export.setToolTip(
            "Xuất các dòng đang hiển thị (theo bộ lọc ở trên và lọc cột ▼, đúng thứ "
            "tự đang sắp xếp) ra file Excel."
        )
        self.btn_export.clicked.connect(self._on_export)
        row2.addWidget(self.btn_export)
        outer.addWidget(box)

        self.lbl_summary = QLabel()
        self.lbl_summary.setWordWrap(True)
        outer.addWidget(self.lbl_summary)

        splitter = QSplitter(Qt.Vertical)
        # Mặc định: kỳ sát hạch mới nhất lên đầu. Mỗi tiêu đề cột có nút ▼
        # lọc/sắp xếp kiểu Excel (excel_filter.TableFilter).
        self.table = self._make_table(MAIN_COLUMNS, 0, Qt.DescendingOrder, with_filter=True)
        self.col_filter = self.table.col_filter
        self.col_filter.changed.connect(self._on_visible_rows_changed)
        self.table.itemSelectionChanged.connect(self._on_row_selected)
        # Bọc trong 1 widget có layout - nút "⛶ Mở to" cần layout để gắn vào
        # và để trả bảng về đúng chỗ khi thu nhỏ lại.
        main_box = QWidget()
        main_layout = QVBoxLayout(main_box)
        main_layout.setContentsMargins(0, 0, 0, 0)
        main_layout.addWidget(self.table, 1)
        splitter.addWidget(main_box)
        add_expand_button(
            self.table, "Kết quả sát hạch",
            actions=[("Xóa lọc cột", lambda: self.col_filter.clear_all()),
                     ("Xuất Excel...", self._on_export)],
        )

        bottom = QTabWidget()
        history_widget = QWidget()
        hl = QVBoxLayout(history_widget)
        hl.setContentsMargins(4, 4, 4, 4)
        self.lbl_history = QLabel("Chọn 1 dòng ở bảng trên để xem mọi lần thi của học viên đó.")
        hl.addWidget(self.lbl_history)
        self.tbl_history = self._make_table(HISTORY_COLUMNS, 0, Qt.AscendingOrder)
        hl.addWidget(self.tbl_history)
        bottom.addTab(history_widget, "Các lần thi của học viên đang chọn")
        self.tbl_hang = self._make_table(["Hạng"] + SUMMARY_COLUMNS, 0, Qt.AscendingOrder)
        bottom.addTab(self.tbl_hang, "Tổng hợp theo hạng")
        # Tỷ lệ đạt cao nhất lên đầu.
        self.tbl_gv = self._make_table(["Giáo viên"] + SUMMARY_COLUMNS, 6, Qt.DescendingOrder)
        bottom.addTab(self.tbl_gv, "Tổng hợp theo giáo viên")
        splitter.addWidget(bottom)
        splitter.setStretchFactor(0, 3)
        splitter.setStretchFactor(1, 2)
        outer.addWidget(splitter, 1)

        self.lbl_sources = QLabel()
        self.lbl_sources.setWordWrap(True)
        self.lbl_sources.setStyleSheet("color: #666;")
        outer.addWidget(self.lbl_sources)

    @staticmethod
    def _make_table(columns, sort_col, sort_order, with_filter=False):
        t = QTableWidget(0, len(columns))
        if with_filter:
            # Phải gắn TRƯỚC khi chỉnh header (TableFilter thay header mới).
            t.col_filter = TableFilter(t)
        t.setHorizontalHeaderLabels(columns)
        t.setEditTriggers(QTableWidget.NoEditTriggers)
        t.setSelectionBehavior(QTableWidget.SelectRows)
        t.setSelectionMode(QTableWidget.SingleSelection)
        t.verticalHeader().setVisible(False)
        t.horizontalHeader().setSectionResizeMode(QHeaderView.ResizeMode.Interactive)
        # Đặt rõ cột/chiều sắp xếp mặc định - không thì Qt tự sắp theo cột
        # đầu, giảm dần, mỗi lần bật lại sorting sau khi đổ dữ liệu.
        t.horizontalHeader().setSortIndicator(sort_col, sort_order)
        t.setSortingEnabled(True)
        return t

    # ---------------- dữ liệu ----------------
    def refresh(self):
        """Đọc lại file kết quả sát hạch + ghép lại với biên chế xe - gọi lúc
        mở app, sau khi đồng bộ dữ liệu chung / đăng web (MainWindow)."""
        paths = publish_data.load_data_sources().get("ket_qua_sat_hach_files", [])
        self.records, self.warnings = kqsh.load_all(paths, self.model.courses)
        self._fill_filters()
        self._apply_filter()
        names = ", ".join(Path(p).name for p in paths) or "(chưa có file nào)"
        text = f"Nguồn: {names}."
        if self.warnings:
            text += "  ⚠ " + " | ".join(self.warnings)
        self.lbl_sources.setText(text)

    def _fill_filters(self):
        def refill(cbo, values):
            current = cbo.currentText()
            cbo.blockSignals(True)
            cbo.clear()
            cbo.addItems([TAT_CA] + values)
            idx = cbo.findText(current)
            cbo.setCurrentIndex(idx if idx >= 0 else 0)
            cbo.blockSignals(False)

        kys = {}
        for r in self.records:
            kys.setdefault(self._ky_label(r), _date_sort(r["ngay_sh"]))
        refill(self.cbo_ky, sorted(kys, key=lambda k: kys[k], reverse=True))
        refill(self.cbo_hang, sorted({r["hang"] for r in self.records if r["hang"]}))
        refill(self.cbo_ket_qua, ["Đạt", "Rớt", "Vắng"])
        refill(self.cbo_noi_dung, ["SH lần đầu", "SH lại"])
        gvs = {kqsh.join_khoa(r, "giao_vien") for r in self.records if r["khoa"]}
        gv_names = sorted(
            {g.strip() for s in gvs for g in s.split(";") if g.strip()},
            key=attach_files.given_name_sort_key,
        )
        refill(self.cbo_gv, [CHUA_GHEP] + gv_names)

    def _fill_ky_tn(self):
        extras = self._provider.extras
        current = self.cbo_ky_tn.currentData()
        self.cbo_ky_tn.blockSignals(True)
        self.cbo_ky_tn.clear()
        if extras is None:
            self.cbo_ky_tn.addItem("(đang tải...)", None)
        else:
            self.cbo_ky_tn.addItem(TAT_CA, None)
            for label, ky in exam_extras.ky_choices(extras):
                self.cbo_ky_tn.addItem(label, ky)
            idx = self.cbo_ky_tn.findData(current) if current is not None else -1
            self.cbo_ky_tn.setCurrentIndex(idx if idx >= 0 else 0)
        self.cbo_ky_tn.blockSignals(False)
        self._on_ky_tn_changed()

    def _on_ky_tn_changed(self, *_):
        ky = self.cbo_ky_tn.currentData()
        extras = self._provider.extras
        self._ky_tn_keys = (
            exam_extras.keys_of_ky(extras, ky) if ky is not None and extras is not None else None
        )
        self._apply_filter()

    @staticmethod
    def _ky_label(r):
        return f"{r['ngay_sh']} (mã kỳ {r['ma_ky']})" if r["ma_ky"] else r["ngay_sh"]

    def _filtered(self):
        ky = self.cbo_ky.currentText()
        hang = self.cbo_hang.currentText()
        ket_qua = self.cbo_ket_qua.currentText()
        noi_dung = self.cbo_noi_dung.currentText()
        gv = self.cbo_gv.currentText().strip()
        search = attach_files.normalize_name(self.txt_search.text())
        latest_only = self.chk_latest.isChecked()
        rows = []
        for r in self.records:
            if ky not in ("", TAT_CA) and self._ky_label(r) != ky:
                continue
            if self._ky_tn_keys is not None and tuple(r["key"]) not in self._ky_tn_keys:
                continue
            if hang not in ("", TAT_CA) and r["hang"] != hang:
                continue
            if ket_qua not in ("", TAT_CA) and r["trang_thai"] != ket_qua:
                continue
            if noi_dung not in ("", TAT_CA):
                lan_dau = "LAN DAU" in kqsh._fold(r["noi_dung"])
                if (noi_dung == "SH lần đầu") != lan_dau:
                    continue
            if gv == CHUA_GHEP:
                if r["khoa"]:
                    continue
            elif gv not in ("", TAT_CA):
                if not any(gv.lower() in k["giao_vien"].lower() for k in r["khoa"]):
                    continue
            if search and search not in attach_files.normalize_name(r["ho_ten"]):
                continue
            if latest_only and not r["moi_nhat"]:
                continue
            rows.append(r)
        return rows

    def _apply_filter(self, *_):
        self._rows = self._filtered()
        self._render_main(self._rows)
        # Áp lại lọc cột ▼ lên dữ liệu mới -> phát changed ->
        # _on_visible_rows_changed tính lại tổng hợp theo các dòng đang hiện.
        self.col_filter.apply()

    def _visible_records(self):
        """Các lượt thi đang hiện trên bảng (sau cả lọc cột ▼), đúng thứ tự
        đang sắp xếp."""
        out = []
        for row in range(self.table.rowCount()):
            if self.table.isRowHidden(row):
                continue
            item = self.table.item(row, 0)
            idx = item.data(_ROW_ROLE) if item else None
            if idx is not None and 0 <= idx < len(self._rows):
                out.append(self._rows[idx])
        return out

    def _on_visible_rows_changed(self):
        rows = self._visible_records()
        self._render_summary_tables(rows)
        self._render_summary_label(rows)
        self.btn_clear_col_filter.setEnabled(self.col_filter.is_active())
        if not rows:
            self.tbl_history.setRowCount(0)

    # ---------------- vẽ bảng ----------------
    def _main_values(self, r):
        lop = kqsh.join_khoa(r, "lop") if r["khoa"] else "(chưa ghép được)"
        return [
            (r["ngay_sh"], _date_sort(r["ngay_sh"]), None),
            (r["ma_ky"], None, None),
            (r["sbd"], int(r["sbd"]) if r["sbd"].isdigit() else r["sbd"], None),
            (r["ho_ten"], None, None),
            (r["ngay_sinh"], _date_sort(r["ngay_sinh"]), None),
            (r["hang"], None, None),
            (r["noi_dung"], None, None),
            (_mon_text(r["lt"], r["lt_diem"]), None, r["lt"]),
            (_mon_text(r["h"], r["h_diem"]), None, r["h"]),
            (_mon_text(r["d"], r["d_diem"]), None, r["d"]),
            (r["ket_qua"], None, r["trang_thai"]),
            (f"{r['lan_thi']}/{r['so_lan_thi']}", (r["lan_thi"], r["so_lan_thi"]), None),
            (lop, None, None),
            (kqsh.join_khoa(r, "giao_vien"), None, None),
            (kqsh.join_khoa(r, "xe"), None, None),
        ]

    def _render_main(self, rows):
        t = self.table
        t.setSortingEnabled(False)
        t.setRowCount(len(rows))
        for i, r in enumerate(rows):
            for col, (text, key, status) in enumerate(self._main_values(r)):
                item = _Item(text, key)
                if status in _COLORS:
                    item.setForeground(_COLORS[status])
                if not r["khoa"]:
                    item.setBackground(_BG_CHUA_GHEP)
                if col == 0:
                    item.setData(Qt.ItemDataRole.UserRole, r["key"])
                    item.setData(_ROW_ROLE, i)
                if r["so_lan_thi"] > 1:
                    item.setToolTip(f"Học viên này có {r['so_lan_thi']} lần thi - xem bảng bên dưới.")
                t.setItem(i, col, item)
        t.setSortingEnabled(True)
        t.resizeColumnsToContents()

    def _render_summary_label(self, rows):
        hv = {r["key"] for r in rows}
        dat = sum(1 for r in rows if r["trang_thai"] == "Đạt")
        vang = sum(1 for r in rows if r["trang_thai"] == "Vắng")
        rot = len(rows) - dat - vang
        rot_lt = sum(1 for r in rows if r["lt"] == "Rớt")
        rot_h = sum(1 for r in rows if r["h"] == "Rớt")
        rot_d = sum(1 for r in rows if r["d"] == "Rớt")
        chua_ghep = sum(1 for r in rows if not r["khoa"])
        ty_le = f"{dat * 100 / len(rows):.1f}%" if rows else "-"
        text = (
            f"<b>{len(rows)}</b> lượt thi của <b>{len(hv)}</b> học viên — "
            f"<span style='color:#1e7e34'>Đạt {dat} ({ty_le})</span> — "
            f"<span style='color:#c82333'>Rớt {rot}</span> "
            f"(rớt lý thuyết {rot_lt}, hình {rot_h}, đường {rot_d}) — "
            f"<span style='color:#d97706'>Vắng {vang}</span>"
        )
        if chua_ghep:
            text += (f" — <span style='background:#fff3b0'>{chua_ghep} lượt chưa ghép được "
                     "với biên chế xe</span> (khóa cũ/không có trong biên chế, hoặc lệch tên/ngày sinh)")
        self.lbl_summary.setText(text)

    def _render_summary_tables(self, rows):
        def summarize(key_fn):
            groups = {}
            for r in rows:
                for k in key_fn(r):
                    groups.setdefault(k, []).append(r)
            out = []
            for k, rs in groups.items():
                dat = sum(1 for r in rs if r["trang_thai"] == "Đạt")
                vang = sum(1 for r in rs if r["trang_thai"] == "Vắng")
                out.append((k, len(rs), len({r["key"] for r in rs}), dat, len(rs) - dat - vang,
                            vang, dat * 100 / len(rs)))
            return out

        def fill(table, data):
            table.setSortingEnabled(False)
            table.setRowCount(len(data))
            for i, (k, luot, hv, dat, rot, vang, ty_le) in enumerate(data):
                vals = [(k, k), (str(luot), luot), (str(hv), hv), (str(dat), dat),
                        (str(rot), rot), (str(vang), vang), (f"{ty_le:.1f}%", ty_le)]
                for col, (text, key) in enumerate(vals):
                    item = _Item(text, key)
                    if col:
                        item.setTextAlignment(Qt.AlignCenter)
                    table.setItem(i, col, item)
            table.setSortingEnabled(True)
            table.resizeColumnsToContents()

        fill(self.tbl_hang, sorted(summarize(lambda r: [r["hang"] or "?"])))
        gv_data = summarize(
            lambda r: list(dict.fromkeys(k["giao_vien"] for k in r["khoa"] if k["giao_vien"]))
            or [CHUA_GHEP]
        )
        fill(self.tbl_gv, sorted(gv_data, key=lambda x: (x[0] == CHUA_GHEP, -x[6], x[0])))

    def _on_row_selected(self):
        items = self.table.selectedItems()
        if not items:
            return
        item0 = self.table.item(items[0].row(), 0)
        key = item0.data(Qt.ItemDataRole.UserRole) if item0 else None
        if key is None:
            return
        attempts = kqsh.attempts_of(self.records, tuple(key))
        if not attempts:
            return
        first = attempts[0]
        lop = kqsh.join_khoa(first, "lop") or "chưa ghép được với biên chế xe"
        gv = kqsh.join_khoa(first, "giao_vien")
        self.lbl_history.setText(
            f"<b>{first['ho_ten']}</b> - sinh {first['ngay_sinh']} - lớp {lop}"
            + (f" - GV {gv}" if gv else "") + f" - <b>{len(attempts)}</b> lần thi"
        )
        t = self.tbl_history
        t.setSortingEnabled(False)
        t.setRowCount(len(attempts))
        for i, r in enumerate(attempts):
            vals = [
                _Item(str(r["lan_thi"]), r["lan_thi"]),
                _Item(r["ngay_sh"], _date_sort(r["ngay_sh"])),
                _Item(r["ma_ky"]), _Item(r["sbd"]), _Item(r["hang"]), _Item(r["noi_dung"]),
                _status_item(_mon_text(r["lt"], r["lt_diem"]), r["lt"]),
                _status_item(_mon_text(r["h"], r["h_diem"]), r["h"]),
                _status_item(_mon_text(r["d"], r["d_diem"]), r["d"]),
                _status_item(r["ket_qua"], r["trang_thai"]),
                _Item(r["source_file"]),
            ]
            for col, item in enumerate(vals):
                t.setItem(i, col, item)
        t.setSortingEnabled(True)
        t.resizeColumnsToContents()

    # ---------------- xuất Excel ----------------
    def _on_export(self):
        rows = self._visible_records()
        if not rows:
            QMessageBox.information(self.table.window(), "Không có dữ liệu", "Không có dòng nào đang hiển thị để xuất.")
            return
        default_name = f"KetQuaSatHach_{datetime.now():%Y%m%d_%H%M}.xlsx"
        path, _ = QFileDialog.getSaveFileName(self.table.window(), "Xuất kết quả sát hạch", default_name,
                                              "Excel Files (*.xlsx)")
        if not path:
            return
        try:
            wb = Workbook()
            ws = wb.active
            ws.title = "Kết quả sát hạch"
            ws.append(MAIN_COLUMNS)
            for r in rows:
                ws.append([text for text, _, _ in self._main_values(r)])
            _add_filter_table(ws, "TblKQSH", 1)
            wb.save(path)
        except Exception as exc:
            QMessageBox.warning(self.table.window(), "Không xuất được", str(exc))
            return
        QMessageBox.information(self.table.window(), "Hoàn tất", f"Đã xuất {len(rows)} dòng:\n{path}")
