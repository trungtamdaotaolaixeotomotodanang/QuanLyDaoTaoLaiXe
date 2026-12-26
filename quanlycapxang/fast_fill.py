"""Đổ nhiều dòng vào QTableWidget mà không treo app.

Cột để QHeaderView.ResizeToContents thì MỖI lần setItem Qt lại đo lại cả
cột -> đổ N dòng tốn O(N²): sổ ~1000 dòng làm app "Not Responding" nhiều
phút. Trong `with fast_fill(tbl):` tạm tắt vẽ + tắt tự giãn cột, ra khỏi
khối thì trả lại chế độ cũ (Qt đo lại đúng 1 lần)."""
from contextlib import contextmanager

from PySide6.QtWidgets import QHeaderView


@contextmanager
def fast_fill(tbl):
    hdr = tbl.horizontalHeader()
    modes = [hdr.sectionResizeMode(i) for i in range(hdr.count())]
    # Cả bảng cùng 1 chế độ (thường là setSectionResizeMode(mode) cho mọi cột)
    # -> trả lại kiểu "toàn bảng" để cả cột mới thêm trong khối cũng theo.
    chung = modes[0] if modes and all(m == modes[0] for m in modes) else None
    tbl.setUpdatesEnabled(False)
    hdr.setSectionResizeMode(QHeaderView.Interactive)
    try:
        yield
    finally:
        if chung is not None or not modes:
            hdr.setSectionResizeMode(chung if chung is not None else QHeaderView.Interactive)
        else:
            for i, m in enumerate(modes[:hdr.count()]):
                hdr.setSectionResizeMode(i, m)
        tbl.setUpdatesEnabled(True)
