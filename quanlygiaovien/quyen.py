"""Chế độ KHÁCH (nút "Đăng nhập với tư cách khách" ở login_dialog.py): chỉ xem
và xuất Excel. Các tab tự ẩn nút sửa theo la_khach(); các hàm ghi dữ liệu trong
publish_data/git_publish/data_repo chặn thêm 1 lớp để sót nút cũng không ghi được.

Đây là phân quyền trong app, không phải bảo mật: file dữ liệu vẫn nằm trên máy."""
import functools

_khach = False


def dat_khach(value):
    global _khach
    _khach = bool(value)


def la_khach():
    return _khach


def chan_khach(fn):
    """Decorator cho hàm ghi dữ liệu: khách gọi thì báo lỗi, không ghi gì."""

    @functools.wraps(fn)
    def wrapper(*args, **kwargs):
        if _khach:
            raise PermissionError("Tài khoản khách chỉ được xem và xuất Excel.")
        return fn(*args, **kwargs)

    return wrapper
