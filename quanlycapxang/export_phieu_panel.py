"""Cửa sổ "Nhập phiếu từ Excel vào app" mở từ tab ĐIỀN FILE - NLDACAP (tên cũ: "Nhập phiếu từ sổ tay") - kế thừa ValidateSheetPanel (chọn file/sheet,
bảng xem trước, "Xác thực" đối chiếu, bảng lỗi - xem validate_panel.py) và
THÊM: 4 cột chỉ cần chép nguyên (Mặt hàng/Số lượng/Ghi chú/Phân loại sổ,
không cần đối chiếu) + nút "Nhập vào hệ thống" để ghi THẲNG các dòng KHÔNG có
lỗi vào cap_xang_store (xem export_phieu_logic.py/_on_import_to_system) -
cùng model/store với tab CẤP XĂNG, vì quanlycapxang và XacThucCapXang (tên cũ
của panel này) giờ đã gộp chung 1 app/1 process/1 CapXangModel (trước đây là
2 app riêng, panel này xuất ra 1 file JSON để người dùng tự bấm nút "⬇ Nhập
phiếu từ JSON..." ở quanlycapxang - nút đó + phieu_import.py xử lý nó đã bị
xóa từ lúc sync/push tự động hóa, nên bước xuất file/nhập tay đó chỉ còn là
trung gian thừa).

Kế thừa (không sửa ValidateSheetPanel gốc) để tab "Xác thực dữ liệu" (sheet
PETROLIMEX) không bị ảnh hưởng gì - 2 tab dùng chung logic đối chiếu nhưng
mục đích cuối khác nhau (báo cáo Excel vs nhập vào hệ thống)."""
from PySide6.QtCore import Signal
from PySide6.QtWidgets import (
    QComboBox,
    QGroupBox,
    QHBoxLayout,
    QLabel,
    QMessageBox,
    QPushButton,
    QStyle,
)

import cap_xang_store
import export_phieu_logic
from style import icon as _icon
from validate_panel import ValidateSheetPanel, _NO_MAPPING

_EXTRA_MAP_KEYS = ("mat_hang", "so_luong", "ghi_chu", "phan_loai_so")
_EXTRA_MAP_LABELS = {
    "mat_hang": "Cột Mặt hàng:",
    "so_luong": "Cột Số lượng:",
    "ghi_chu": "Cột Ghi chú:",
    "phan_loai_so": "Cột Phân loại sổ:",
}


def _dedup_key(record):
    """Chống nhập trùng (vd xác thực + nhập cùng 1 sổ nhiều lần, hoặc phiếu đã
    từng được nhập tay 1 lần trước ở tab CẤP XĂNG) bằng khóa tự nhiên (xe,
    ngày cấp, số phiếu) - KHÔNG gồm ma_khoa: số phiếu đánh theo 1 sổ/quyển DUY
    NHẤT của cả trung tâm (không theo từng khóa), nên (biển số, ngày cấp, số
    phiếu) đã xác định đúng 1 lần cấp xăng thực tế - xem phieu_import.py (đã
    xóa) ở lịch sử git cho lý do đầy đủ, logic giữ nguyên y hệt."""
    return (record.get("xe", ""), record.get("ngay_cap", ""), record.get("so_phieu", ""))


class ExportPhieuPanel(ValidateSheetPanel):
    # main.py nghe tín hiệu này để refresh các tab khác + tự đẩy lên GitHub
    # ngay, giống CapXangTab/TongHopCapXangTab (xem _on_import_to_system).
    du_lieu_da_doi = Signal()

    def _build_ui(self):
        super()._build_ui()

        extra_box = QGroupBox("Các cột chỉ cần chép nguyên (không đối chiếu)")
        extra_layout = QHBoxLayout(extra_box)
        self._extra_map_combos = {}
        for key in _EXTRA_MAP_KEYS:
            extra_layout.addWidget(QLabel(_EXTRA_MAP_LABELS[key]))
            combo = QComboBox()
            combo.setMinimumWidth(140)
            extra_layout.addWidget(combo, 1)
            self._extra_map_combos[key] = combo
        self.layout().addWidget(extra_box)

        export_row = QHBoxLayout()
        self.btn_import_to_system = QPushButton(
            _icon(self, QStyle.StandardPixmap.SP_DialogApplyButton), "Nhập vào hệ thống"
        )
        self.btn_import_to_system.setObjectName("primary")
        self.btn_import_to_system.setEnabled(False)
        self.btn_import_to_system.clicked.connect(self._on_import_to_system)
        export_row.addWidget(self.btn_import_to_system)
        export_row.addStretch(1)
        self.layout().addLayout(export_row)

    # ---------------- mở rộng vòng đời chọn file/sheet/xác thực ----------------
    def _fill_mapping_combos(self):
        super()._fill_mapping_combos()
        guesses = export_phieu_logic.detect_extra_columns(self._headers)
        for key in _EXTRA_MAP_KEYS:
            combo = self._extra_map_combos[key]
            combo.blockSignals(True)
            combo.clear()
            combo.addItem(_NO_MAPPING)
            combo.addItems(self._headers)
            guess_idx = guesses.get(key)
            combo.setCurrentIndex((guess_idx + 1) if guess_idx is not None else 0)
            combo.blockSignals(False)

    def _reload_preview(self):
        super()._reload_preview()
        self.btn_import_to_system.setEnabled(False)

    def _clear_preview(self):
        super()._clear_preview()
        self.btn_import_to_system.setEnabled(False)

    def _on_validate(self):
        super()._on_validate()
        self.btn_import_to_system.setEnabled(bool(self._validated_rows))

    def _current_extra_mapping(self):
        mapping = {}
        for key, combo in self._extra_map_combos.items():
            idx = combo.currentIndex()
            mapping[key] = (idx - 1) if idx > 0 else None
        return mapping

    # ---------------- nhập vào hệ thống ----------------
    def _on_import_to_system(self):
        if not self._validated_rows:
            return
        mapping = self._current_mapping()
        extra_mapping = self._current_extra_mapping()
        records, skipped = export_phieu_logic.build_records(
            self._headers, self._validated_rows, self._validated_row_numbers,
            self.model, mapping, extra_mapping, self._current_issues,
        )
        if not records:
            QMessageBox.warning(
                self, "Không có phiếu hợp lệ",
                "Không có dòng nào nhập được - xem lý do bị bỏ qua sau khi bấm lại \"Xác thực\"."
            )
            return

        existing_keys = {_dedup_key(r) for r in cap_xang_store.load()["records"]}
        added = 0
        skipped_trung = 0
        for record in records:
            key = _dedup_key(record)
            if key in existing_keys:
                skipped_trung += 1
                continue
            cap_xang_store.add_record(record)
            existing_keys.add(key)
            added += 1

        if added:
            # KHÔNG gọi self.model.reload() - đó là đọc lại docs/cap_xang_data.json
            # + cache định mức (dữ liệu khóa/giáo viên/xe), không liên quan phiếu
            # cấp xăng: cap_xang_store.load() luôn đọc thẳng từ đĩa mỗi lần gọi
            # (xem tab_cap_xang.py _on_submit - cũng không reload() sau khi
            # add_record), các tab khác tự thấy phiếu mới khi refresh()/render().
            self.du_lieu_da_doi.emit()

        msg = f"Đã thêm {added} phiếu mới, bỏ qua {skipped_trung} phiếu đã có (trùng xe + ngày cấp + số phiếu)."
        if skipped:
            msg += f"\n\nĐã bỏ qua {len(skipped)} dòng còn lỗi:\n"
            msg += "\n".join(f"- Dòng {s['row']}: {s['reason']}" for s in skipped[:20])
            if len(skipped) > 20:
                msg += f"\n... và {len(skipped) - 20} dòng khác."
        QMessageBox.information(self, "Hoàn tất", msg)
