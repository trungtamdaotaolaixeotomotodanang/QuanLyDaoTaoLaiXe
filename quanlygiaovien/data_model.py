"""Nạp data.json (xuất từ Excel) và cung cấp các hàm tra cứu cho app."""
import json
import re
from datetime import datetime
from pathlib import Path

import attach_files


def _parse_date(text):
    text = (text or "").strip()
    for fmt in ("%d/%m/%Y", "%d/%m/%y"):
        try:
            return datetime.strptime(text, fmt)
        except ValueError:
            continue
    return None


_HANG_PREFIX_RE = re.compile(r"^([A-Za-z0-9.]+)K", re.UNICODE)


def parse_hang(lop):
    """Suy ra hạng đào tạo từ mã lớp (cột 'Khóa' trong bảng phân hạng):
    - Có dấu phẩy (khóa nâng hạng, vd 'NHD2K0726,C-D2') -> lấy phần sau dấu
      phẩy ('C-D2').
    - Không có dấu phẩy -> lấy phần trước chữ 'K', bỏ hậu tố sau dấu chấm
      nếu có (vd 'BK0726' -> 'B', 'B.01K0726' -> 'B', 'C1K0726' -> 'C1')."""
    lop = (lop or "").strip()
    if not lop:
        return ""
    if "," in lop:
        return lop.split(",", 1)[1].strip()
    m = _HANG_PREFIX_RE.match(lop)
    if not m:
        return ""
    return m.group(1).split(".")[0]


class DataModel:
    def __init__(self, json_path, dsgv=None):
        """dsgv (tùy chọn): dict ma_gv -> {"ten": ...} từ roster_xml.parse_dsgv -
        dùng để thay tên viết tắt nhập trong Excel "biên chế xe" bằng tên đầy đủ
        chuẩn bên DSGV, và để tra cứu ra toàn bộ giáo viên (không chỉ những
        người đang có khóa trong Excel)."""
        self.json_path = Path(json_path)
        self.reload(dsgv)

    def reload(self, dsgv=None):
        """Đọc lại data.json (+ dsgv nếu có) từ đĩa - dùng sau khi tab CẬP
        NHẬT WEB ghi lại data.json (bấm "Cập nhật && Đăng lên web") để các
        tab khác (TRA CỨU/PHÂN XE/DANH SÁCH XE/LỊCH HỌC) đang dùng chung
        DataModel này thấy ngay dữ liệu mới, không cần khởi động lại app."""
        raw = json.loads(self.json_path.read_text(encoding="utf-8"))
        self.generated_at = raw.get("generated_at", "")
        self.source_files = raw.get("source_files", [])
        self.courses = raw.get("courses", [])
        self.dsgv_names = set()
        # ma_gv -> thông tin GV (DSGV) - giữ lại để tra MÃ SỐ GV (vd xuất DS
        # không đạt sát hạch); reload() không truyền dsgv thì giữ bản cũ.
        self.dsgv = dsgv or getattr(self, "dsgv", {}) or {}
        if dsgv:
            self.dsgv_names = {rec["ten"] for rec in dsgv.values() if rec.get("ten")}
            self._resolve_teacher_names(dsgv)

    def _resolve_teacher_names(self, dsgv):
        """Thay tên giáo viên trong từng khóa (có thể viết tắt trong Excel)
        bằng tên đầy đủ khớp bên DSGV - khớp hệt trước, không được thì thử
        khớp tên viết tắt (vd "Tr. N. Đ. Phương" -> "Trần Ngô Đông Phương"),
        rồi tới override đã xử lý tay (xem publish_data.set_ten_gv_override) -
        CÙNG LOGIC với publish_data.run_pipeline() để app (tab TRA CỨU/PHÂN
        XE...) và dữ liệu đăng lên web luôn khớp nhau. Không khớp được (mơ hồ
        hoặc không tìm thấy) thì giữ nguyên tên gốc."""
        import publish_data  # import trễ - publish_data cũng import DataModel

        name_to_magv = {
            attach_files.normalize_name(rec["ten"]): magv for magv, rec in dsgv.items()
        }
        ten_gv_overrides = publish_data.load_ten_gv_overrides()
        for c in self.courses:
            for g in c.get("groups", []):
                name = g.get("giao_vien")
                if not name:
                    continue
                ma_gv = name_to_magv.get(attach_files.normalize_name(name))
                if not ma_gv:
                    candidates = attach_files.find_teacher_candidates(name, dsgv)
                    if len(candidates) == 1:
                        ma_gv = candidates[0][0]
                if not ma_gv:
                    override = ten_gv_overrides.get(name)
                    if override and override != "ignore" and override in dsgv:
                        ma_gv = override
                if ma_gv:
                    g["giao_vien"] = dsgv[ma_gv]["ten"]

    # ---- truy cập cơ bản ----
    def all_courses(self):
        """Danh sách khóa, đã sắp xếp theo mã khóa (để hiện trong combobox)."""
        return sorted(self.courses, key=lambda c: c.get("ma_khoa", ""))

    def course_codes(self):
        return [c["ma_khoa"] for c in self.courses]

    def find_course(self, ma_khoa):
        for c in self.courses:
            if c["ma_khoa"] == ma_khoa:
                return c
        return None

    def all_teachers(self):
        """Danh sách tên giáo viên duy nhất, đã sắp xếp - dùng ĐÚNG tên bên
        DSGV (nếu có cấu hình file DSGV) để combobox chọn giáo viên không
        bao giờ hiện tên viết tắt/ghi sai từ Excel (_resolve_teacher_names đã
        map các khóa về đúng tên DSGV). Chưa cấu hình DSGV thì mới tạm dùng
        tên trong các khóa (Excel)."""
        if self.dsgv_names:
            return sorted(self.dsgv_names, key=attach_files.given_name_sort_key)
        names = set()
        for c in self.courses:
            for g in c.get("groups", []):
                if g.get("giao_vien"):
                    names.add(g["giao_vien"])
        return sorted(names, key=attach_files.given_name_sort_key)

    def status_of(self, course):
        today = datetime.now()
        start = _parse_date(course.get("tu_ngay", ""))
        end = _parse_date(course.get("den_ngay", ""))
        if end and today > end:
            return "Đã đào tạo"
        if start and today < start:
            return "Chưa đào tạo"
        return "Đang đào tạo"

    # ---- tra cứu ----
    def search_by_teacher(self, name):
        """Trả về list các dòng (mỗi dòng = 1 khóa mà giáo viên này tham gia)."""
        name = (name or "").strip().lower()
        rows = []
        for c in self.courses:
            for g in c.get("groups", []):
                if name and name not in g.get("giao_vien", "").lower():
                    continue
                if not name:
                    continue
                rows.append(
                    {
                        "giao_vien": g["giao_vien"],
                        "ma_khoa": c["ma_khoa"],
                        "lop": c["lop"],
                        "xe": g["xe"],
                        "ca": g.get("ca", ""),
                        "sdt": g.get("sdt", ""),
                        "so_hoc_vien": len(g.get("hoc_vien", [])),
                        "tu_ngay": c.get("tu_ngay", ""),
                        "den_ngay": c.get("den_ngay", ""),
                        "status": self.status_of(c),
                        "course": c,
                        "group": g,
                    }
                )
        return rows

    def summarize_by_hang(self, rows):
        """Gộp các dòng kết quả tra cứu (xem search_by_teacher/search_by_course)
        theo (năm khai giảng, hạng) - năm suy từ năm của tu_ngay, không đọc
        được thì "?"; hạng suy từ mã lớp (xem parse_hang). Trả về
        (summary, total): summary là list [(nam, hang, so_hoc_vien)] sắp
        theo năm rồi theo hạng, total là tổng số học viên của mọi rows."""
        totals = {}
        total = 0
        for r in rows:
            start = _parse_date(r.get("tu_ngay", ""))
            nam = str(start.year) if start else "?"
            hang = parse_hang(r.get("lop", "")) or "?"
            so_hv = r.get("so_hoc_vien", 0)
            totals[(nam, hang)] = totals.get((nam, hang), 0) + so_hv
            total += so_hv
        summary = [(nam, hang, so_hv) for (nam, hang), so_hv in sorted(totals.items())]
        return summary, total

    def search_by_course(self, ma_khoa):
        """Trả về list các dòng (mỗi dòng = 1 giáo viên/xe trong khóa đó)."""
        c = self.find_course(ma_khoa)
        if not c:
            return []
        rows = []
        for g in c.get("groups", []):
            rows.append(
                {
                    "giao_vien": g["giao_vien"],
                    "ma_khoa": c["ma_khoa"],
                    "lop": c["lop"],
                    "xe": g["xe"],
                    "ca": g.get("ca", ""),
                    "sdt": g.get("sdt", ""),
                    "so_hoc_vien": len(g.get("hoc_vien", [])),
                    "tu_ngay": c.get("tu_ngay", ""),
                    "den_ngay": c.get("den_ngay", ""),
                    "status": self.status_of(c),
                    "course": c,
                    "group": g,
                }
            )
        return rows

    # ---- học viên bảo lưu: tìm khóa CŨ ----
    _LOP_CODE_RE = re.compile(r"[A-Z0-9.]*K\d{4,}", re.UNICODE)

    @staticmethod
    def _fold(text):
        import unicodedata

        text = unicodedata.normalize("NFD", text or "")
        text = "".join(c for c in text if unicodedata.category(c) != "Mn")
        return text.replace("đ", "d").replace("Đ", "D").upper()

    @staticmethod
    def _student_key(hv):
        import ket_qua_sat_hach

        return ket_qua_sat_hach.student_key(hv.get("ho_ten", ""), hv.get("ngay_sinh", ""))

    def _student_courses(self):
        """(họ tên, ngày sinh) -> các khóa có học viên này - tính 1 lần cho
        mỗi lần nạp dữ liệu (đổi courses thì tính lại)."""
        cache = getattr(self, "_student_courses_cache", None)
        if cache is not None and cache[0] is self.courses:
            return cache[1]
        index = {}
        for c in self.courses:
            for g in c.get("groups", []):
                for hv in g.get("hoc_vien", []):
                    key = self._student_key(hv)
                    if key[0] and c not in index.setdefault(key, []):
                        index[key].append(c)
        self._student_courses_cache = (self.courses, index)
        return index

    def find_old_course(self, hv, course):
        """Học viên bảo lưu (học tiếp ở `course` sau khi bảo lưu từ khóa cũ):
        trả về (mã khóa cũ, lớp cũ), không phải bảo lưu/không tìm được thì
        None. Chỉ xét học viên có ghi chú là mã lớp (vd "BK0126",
        "B.01K0126", kể cả gõ sai như "BK04226") hoặc có chữ "Bảo lưu":
        1. Cùng học viên (họ tên + ngày sinh) có trong 1 khóa KHÁC bắt đầu
           sớm hơn -> khóa đó (chắc chắn nhất, không phụ thuộc ghi chú gõ đúng).
        2. Không thấy -> lấy khóa có mã lớp đúng như ghi chú (vd ghi "BK0126"
           mà có 2 lớp "BK0126-L1"/"BK0126-L2" -> ghi cả 2 mã khóa). Khóa cũ
           không có trong biên chế (vd khóa năm trước) -> chỉ biết lớp, để
           trống mã khóa."""
        ghi_chu = self._fold((hv.get("ghi_chu") or "").strip())
        codes = self._LOP_CODE_RE.findall(ghi_chu)
        if not codes and "BAO LUU" not in ghi_chu:
            return None

        start = _parse_date(course.get("tu_ngay", "")) or datetime.max
        others = [
            c for c in self._student_courses().get(self._student_key(hv), [])
            if c is not course and c.get("ma_khoa") != course.get("ma_khoa")
            and (_parse_date(c.get("tu_ngay", "")) or datetime.min) < start
        ]
        if others:
            old = max(others, key=lambda c: _parse_date(c.get("tu_ngay", "")) or datetime.min)
            return old.get("ma_khoa", ""), old.get("lop", "")

        # Ghi chú chỉ có "K0126" (thiếu hạng) -> ghép phần đầu mã lớp hiện
        # tại (vd lớp "B.01K0226" -> "B.01K0126").
        prefix = re.match(r"^(.*?)K\d{4}", self._fold(course.get("lop", "")))
        codes = [
            (prefix.group(1) + c) if c.startswith("K") and prefix else c for c in codes
        ]
        for code in codes:
            matches = [
                c for c in self.courses
                if c is not course and (
                    (lop := self._fold(c.get("lop", "")).split(",")[0].strip()) == code
                    or lop.startswith(code + "-")
                )
            ]
            if matches:
                matches.sort(key=lambda c: c.get("lop", ""))
                return (" / ".join(c.get("ma_khoa", "") for c in matches),
                        " / ".join(c.get("lop", "") for c in matches))
            return "", code
        return None
