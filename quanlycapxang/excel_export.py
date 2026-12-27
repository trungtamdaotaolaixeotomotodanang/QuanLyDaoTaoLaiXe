"""Tiện ích xuất Excel dùng chung cho các tab (openpyxl): mỗi sheet là 1 Excel
Table (có nút lọc/sort sẵn trên từng cột khi mở trong Excel), tự giãn cột.

Các điểm BẮT BUỘC để Excel mở không báo lỗi "Repair" (đã vấp từng cái một ở
quanlygiaovien/tab_tra_cuu.py):
- id của Table phải duy nhất trong cả workbook (Table() mặc định id=1).
- Phải tự tạo tableColumns, tên khớp đúng text dòng tiêu đề (openpyxl không
  tự điền khi gọi ws.add_table).
- totalsRowShown phải đặt False rõ ràng (chuẩn OOXML mặc định là true ->
  Excel coi dòng dữ liệu cuối là dòng tổng -> lệch cấu trúc).
- KHÔNG ghi chuỗi rỗng "" vào ô: openpyxl ghi ô đó thành <c t="inlineStr">
  nhưng KHÔNG kèm thẻ <is> bên trong (chuỗi rỗng = không ghi nội dung gì) -
  khai type là chuỗi nhưng lại không có chuỗi, sai cấu trúc OOXML -> Excel
  báo "cần sửa chữa" (dù mở lại bằng openpyxl thì không báo lỗi gì - chính
  openpyxl đọc/ghi dễ tính hơn Excel kiểm nghiêm ngặt hơn). Ghi None cho ô
  rỗng (openpyxl bỏ qua hẳn ô đó, hợp lệ) - xem add_sheet() bên dưới.
- displayName của Table KHÔNG được trông giống 1 Ô THẬT (chữ+số, vd "Tbl1"
  = cột "TBL" + dòng 1 - cột TBL vẫn nằm trong phạm vi cột hợp lệ A..XFD
  của Excel nên bị coi là tên trùng địa chỉ ô, KHÔNG hợp lệ) - Excel tự đổi
  thành "Tbl1_" lúc mở, kích hoạt "Repair" (xác nhận bằng cách so sánh file
  gốc với bản Excel tự sửa - chỉ khác đúng chỗ này). Đặt tên bắt đầu bằng
  >= 4 chữ cái (cột tối đa 3 chữ cái, tới XFD) để chắc chắn không bao giờ
  trùng dạng địa chỉ ô - xem "BangN" trong add_sheet()."""
import re
from datetime import date
from itertools import repeat
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.worksheet.filters import AutoFilter
from openpyxl.worksheet.table import Table, TableColumn, TableStyleInfo

_SHEET_NAME_INVALID_RE = re.compile(r"[\\/*?:\[\]]")
DATE_FORMAT = "dd/mm/yyyy"
# Dòng "cần xem lại" (phiếu không khớp phân công / đã cấp vượt định mức) - tô
# đỏ nhạt cả dòng + chữ đỏ đậm. Định dạng ô trực tiếp đè lên kiểu sọc của
# Table nên vẫn nổi bật khi mở trong Excel.
_FILL_CAN_XEM = PatternFill(fill_type="solid", start_color="FFFDE7E7", end_color="FFFDE7E7")
_FONT_CAN_XEM = Font(color="FFB3261E", bold=True)
GHI_CHU_TO_DO = "Dòng tô đỏ trong file = cần xem lại (phiếu không khớp phân công hoặc đã cấp vượt định mức)."


class ReportWorkbook:
    def __init__(self):
        self.wb = Workbook()
        self.wb.remove(self.wb.active)
        self._used_names = set()
        self._table_count = 0

    def _safe_sheet_name(self, name):
        name = _SHEET_NAME_INVALID_RE.sub("_", name or "").strip() or "Sheet"
        name = name[:31]
        base, i = name, 2
        while name in self._used_names:
            suffix = f" ({i})"
            name = base[: 31 - len(suffix)] + suffix
            i += 1
        self._used_names.add(name)
        return name

    def add_sheet(self, title, header, rows, highlight=None, sort_note=None, cell_fills=None):
        """Thêm 1 sheet: dòng tiêu đề + các dòng dữ liệu (list/tuple cùng độ
        dài với header). Ô kiểu date được ghi là ngày thật (lọc/sort theo
        ngày được trong Excel), số được ghi là số (cộng được), chuỗi rỗng ""
        ghi thành None (xem lý do ở docstring đầu file - tránh lỗi "Repair").
        `highlight`: list bool cùng độ dài rows - True = tô đỏ cả dòng (cần
        xem lại). `sort_note`: 1 dòng chữ chèn NGAY TRÊN dòng tiêu đề, ngoài
        vùng Table - cho người dùng biết file đang sắp xếp theo cột nào mà
        không cần hỏi lại app. `cell_fills`: {(chỉ số dòng trong rows, chỉ
        số cột): "RRGGBB"} - tô nền RIÊNG từng ô (vd ô app tự điền)."""
        ws = self.wb.create_sheet(self._safe_sheet_name(title))
        header_row = 1
        if sort_note:
            ws.append([sort_note])
            ws.cell(row=1, column=1).font = Font(italic=True, color="FF666666")
            if len(header) > 1:
                ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(header))
            header_row = 2
        ws.append(list(header))
        for i, (r, can_xem) in enumerate(zip(rows, highlight if highlight is not None else repeat(False))):
            ws.append([None if v == "" else v for v in r])
            for c, cell in enumerate(ws[ws.max_row]):
                if isinstance(cell.value, date):
                    cell.number_format = DATE_FORMAT
                if can_xem:
                    cell.fill = _FILL_CAN_XEM
                    cell.font = _FONT_CAN_XEM
                mau = cell_fills.get((i, c)) if cell_fills else None
                if mau:
                    cell.fill = PatternFill("solid", fgColor="FF" + mau)
        ws.freeze_panes = ws.cell(row=header_row + 1, column=1).coordinate
        self._table_count += 1
        # "BangN" (KHÔNG phải "TblN"): "Tbl1" trông giống 1 Ô THẬT ("cột TBL,
        # dòng 1" - cột TBL vẫn nằm trong phạm vi cột hợp lệ A..XFD của Excel)
        # - tên bảng/vùng đặt tên trùng dạng địa chỉ ô là KHÔNG hợp lệ, Excel
        # phải tự đổi thành "Tbl1_" lúc mở -> đúng nguyên nhân gây "Repair"
        # (xác nhận bằng cách so sánh file gốc với bản Excel tự sửa). "Bang"
        # dài 4 chữ cái nên KHÔNG BAO GIỜ trùng ký hiệu cột (cột tối đa 3 chữ
        # cái, tới XFD) - an toàn tuyệt đối, không cần kiểm tra thêm.
        _add_filter_table(ws, f"Bang{self._table_count}", self._table_count, header_row)
        _autofit_columns(ws, start_row=header_row)
        return ws

    def save(self, path):
        if not self.wb.sheetnames:
            raise ValueError("Không có dữ liệu nào để xuất.")
        self.wb.save(path)


def _add_filter_table(ws, table_name, table_id, header_row=1):
    if ws.max_row < header_row + 1:
        return  # Table cần ít nhất 1 dòng dữ liệu, chỉ có tiêu đề thì bỏ qua
    last_col_idx = ws.max_column
    last_col = ws.cell(row=header_row, column=last_col_idx).column_letter
    ref = f"A{header_row}:{last_col}{ws.max_row}"
    table = Table(id=table_id, displayName=table_name, ref=ref, totalsRowShown=False)
    table.tableColumns = [
        TableColumn(id=col, name=str(ws.cell(row=header_row, column=col).value))
        for col in range(1, last_col_idx + 1)
    ]
    table.autoFilter = AutoFilter(ref=ref)
    table.tableStyleInfo = TableStyleInfo(name="TableStyleMedium2", showRowStripes=True)
    ws.add_table(table)


def _autofit_columns(ws, min_width=8, max_width=45, start_row=1):
    # start_row bỏ qua dòng sort_note (nếu có) khi tính độ rộng - 1 dòng chú
    # thích dài không nên làm cột đầu bị giãn quá khổ so với dữ liệu thật.
    for col_idx in range(1, ws.max_column + 1):
        letter = ws.cell(row=start_row, column=col_idx).column_letter
        width = 0
        for row in range(start_row, ws.max_row + 1):
            c = ws.cell(row=row, column=col_idx)
            if c.value is None:
                continue
            text = c.value.strftime("%d/%m/%Y") if isinstance(c.value, date) else str(c.value)
            width = max(width, len(text))
        # +3 cho nút lọc của Table ở dòng tiêu đề khỏi đè lên chữ
        ws.column_dimensions[letter].width = min(max(width + 3, min_width), max_width)


def ask_new_output_path(parent, title, input_paths, file_name):
    """Hộp thoại "Lưu thành" cho file Excel XUẤT RA - luôn là file MỚI, KHÔNG
    bao giờ ghi đè file input (file nguồn người dùng đang mở để đọc):
    - Gợi ý sẵn thư mục của file input đầu tiên + file_name; trùng tên file
      đã có thì tự thêm _2, _3... để mặc định không đè file nào.
    - Người dùng tự chọn trúng 1 file input thì báo và hỏi lại tên khác.
    Trả về đường dẫn (str) hoặc None nếu bấm Hủy."""
    from PySide6.QtWidgets import QFileDialog, QMessageBox

    inputs = [Path(p).resolve() for p in input_paths if p]
    folder = inputs[0].parent if inputs else Path.cwd()
    suggest = folder / file_name
    n = 2
    while suggest.exists():
        suggest = folder / f"{Path(file_name).stem}_{n}{Path(file_name).suffix}"
        n += 1
    while True:
        path, _ = QFileDialog.getSaveFileName(parent, title, str(suggest), "Excel Files (*.xlsx)")
        if not path:
            return None
        if Path(path).resolve() not in inputs:
            return path
        QMessageBox.warning(
            parent, "Trùng file nguồn",
            f"Không được lưu đè lên file nguồn đang đọc:\n{path}\n\nHãy đặt tên file khác (file mới).",
        )


_LAST_DIR_KEY = "export/last_dir"


def new_report_path(file_name, folder=None):
    """Đường dẫn file báo cáo MỚI (không hỏi): trong `folder` nếu có, không
    thì thư mục lần xuất trước (lần đầu: Documents); trùng tên thì thêm
    _2, _3... - không bao giờ ghi đè."""
    from PySide6.QtCore import QSettings, QStandardPaths

    if folder is not None:
        folder = Path(folder)
        folder.mkdir(parents=True, exist_ok=True)
    else:
        settings = QSettings("QuanLyCapXang", "QuanLyCapXang")
        folder = Path(settings.value(_LAST_DIR_KEY, "") or
                      QStandardPaths.writableLocation(QStandardPaths.DocumentsLocation) or Path.home())
    if not folder.is_dir():
        folder = Path.home()
    path = folder / file_name
    n = 2
    while path.exists():
        path = folder / f"{Path(file_name).stem}_{n}{Path(file_name).suffix}"
        n += 1
    return str(path)


def ask_report_path(parent, title, file_name):
    """Hộp thoại "Lưu thành" cho báo cáo Excel KHÔNG có file nguồn (tab CẤP
    XĂNG/ĐỊNH MỨC XĂNG/TỔNG HỢP) - gợi ý thư mục lần xuất trước (lần đầu:
    Documents), tên trùng file đã có thì tự thêm _2, _3... để mặc định luôn
    là file MỚI. Trả về đường dẫn (str) hoặc None nếu bấm Hủy."""
    from PySide6.QtCore import QSettings, QStandardPaths
    from PySide6.QtWidgets import QFileDialog

    settings = QSettings("QuanLyCapXang", "QuanLyCapXang")
    folder = Path(settings.value(_LAST_DIR_KEY, "") or
                  QStandardPaths.writableLocation(QStandardPaths.DocumentsLocation) or Path.home())
    if not folder.is_dir():
        folder = Path.home()
    suggest = folder / file_name
    n = 2
    while suggest.exists():
        suggest = folder / f"{Path(file_name).stem}_{n}{Path(file_name).suffix}"
        n += 1
    path, _ = QFileDialog.getSaveFileName(parent, title, str(suggest), "Excel Files (*.xlsx)")
    if not path:
        return None
    settings.setValue(_LAST_DIR_KEY, str(Path(path).parent))
    return path


# ---------------- báo xuất xong: Mở file / Mở thư mục / OK ----------------
# (quanlygiaovien/export_done.py có bản tương tự - sửa ở đây thì cân nhắc sửa
# cả bản bên kia.)
def open_file(path):
    import os
    import sys

    if sys.platform == "win32":
        os.startfile(os.path.normpath(path))
    else:
        from PySide6.QtCore import QUrl
        from PySide6.QtGui import QDesktopServices

        QDesktopServices.openUrl(QUrl.fromLocalFile(path))


def open_folder(path):
    """Mở thư mục chứa `path` và chọn sẵn file đó (Windows)."""
    import os
    import subprocess
    import sys

    if sys.platform == "win32":
        subprocess.Popen(["explorer", "/select,", os.path.normpath(path)])
    else:
        from PySide6.QtCore import QUrl
        from PySide6.QtGui import QDesktopServices

        QDesktopServices.openUrl(QUrl.fromLocalFile(os.path.dirname(path)))


def show_export_done(parent, text, path, title="Hoàn tất"):
    """Báo xuất xong + 3 nút Mở file / Mở thư mục / OK - dùng cho MỌI chức
    năng xuất/lưu file Excel của app."""
    from PySide6.QtWidgets import QMessageBox

    box = QMessageBox(QMessageBox.Information, title, text, parent=parent)
    btn_file = box.addButton("Mở file", QMessageBox.AcceptRole)
    btn_dir = box.addButton("Mở thư mục", QMessageBox.ActionRole)
    btn_ok = box.addButton("OK", QMessageBox.RejectRole)
    box.setDefaultButton(btn_ok)
    box.setEscapeButton(btn_ok)
    box.exec()
    clicked = box.clickedButton()
    try:
        if clicked is btn_file:
            open_file(path)
        elif clicked is btn_dir:
            open_folder(path)
    except OSError as exc:
        QMessageBox.warning(parent, "Không mở được", f"{exc}\n{path}")
