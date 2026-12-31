"""Xe riêng: có đổ xăng nhưng KHÔNG phải xe tập lái - không ghép với giáo viên
hay khóa nào, không bắt điền Khóa (sổ cũ cũng để trống); Số phiếu vẫn cần.

Repo này công khai nên không ghi thẳng biển số, chỉ lưu mã băm. Thêm xe: chạy
    python xe_rieng.py <biển số>
rồi chép dòng in ra vào _XE."""
import hashlib
from functools import lru_cache

import attach_files

# mã băm biển số -> tên ghi ở cột GV quản lý
_XE = {
    "a2cafcf48d031c9da2f2e572d272515c472f8366ca14bb2d550a366c9dd28132": "A Thanh",
}


def _bam(xe):
    return hashlib.sha256(f"capxang:{xe}".encode()).hexdigest()


@lru_cache(maxsize=4096)
def ten_cua(bien_so):
    """Tên ghi ở cột GV quản lý nếu là xe riêng, "" nếu là xe thường."""
    xe = attach_files.normalize_plate(str(bien_so or ""))
    return _XE.get(_bam(xe), "") if xe else ""


def cac_ten():
    return list(dict.fromkeys(_XE.values()))


def dung_ten(gv, ten):
    """"A Thanh" / "ANH THANH" là một."""
    def chuan(t):
        chu = attach_files.normalize_name(t).replace(".", " ").split()
        return ["A" if c == "ANH" and i == 0 else c for i, c in enumerate(chu)]
    return chuan(gv) == chuan(ten)


if __name__ == "__main__":
    import sys
    for x in sys.argv[1:]:
        print(f'    "{_bam(attach_files.normalize_plate(x))}": "<tên>",')
