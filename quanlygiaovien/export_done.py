"""Hộp báo "Đã xuất" dùng chung cho MỌI chức năng xuất file (Excel/PDF): có
nút "Mở file", "Mở thư mục" (mở Explorer, chọn sẵn file vừa xuất) và "OK".

(quanlycapxang/excel_export.py có bản tương tự - 2 app build riêng nên mỗi
app giữ 1 bản; sửa ở đây thì cân nhắc sửa cả bản bên kia.)"""
import os
import subprocess
import sys

from PySide6.QtCore import QUrl
from PySide6.QtGui import QDesktopServices
from PySide6.QtWidgets import QMessageBox


def open_file(path):
    if sys.platform == "win32":
        os.startfile(os.path.normpath(path))
    else:
        QDesktopServices.openUrl(QUrl.fromLocalFile(path))


def open_folder(path):
    """Mở thư mục chứa `path` và chọn sẵn file đó (Windows)."""
    if sys.platform == "win32":
        subprocess.Popen(["explorer", "/select,", os.path.normpath(path)])
    else:
        QDesktopServices.openUrl(QUrl.fromLocalFile(os.path.dirname(path)))


def show_export_done(parent, text, path, title="Hoàn tất"):
    """Báo xuất xong + 3 nút Mở file / Mở thư mục / OK."""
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
