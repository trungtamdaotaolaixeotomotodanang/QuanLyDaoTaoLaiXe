"""Đọc file kết quả sát hạch (vd "DS KQSH OTO NGAY 07-12-2026.xls" - danh
sách Sở GTVT gửi về sau mỗi kỳ sát hạch, mỗi file 1 kỳ) và ghép với học
viên trong biên chế xe (data.json) để biết học viên đó học khóa/lớp nào,
giáo viên/xe nào. Dùng cho tab KẾT QUẢ SÁT HẠCH.

CHỈ dùng trong app - file có số CCCD, địa chỉ học viên nên KHÔNG đưa lên web.

- Chỉ giữ học viên của trường (cột "Cơ sở đào tạo" có chữ "GTCC") - file
  có cả học viên cơ sở khác thi chung kỳ.
- Tìm cột theo TÊN TIÊU ĐỀ (không theo vị trí) để file các kỳ sau có đổi
  thứ tự/thêm bớt cột vẫn đọc được.
- Ghép học viên theo (họ tên chuẩn hóa, ngày sinh) - cùng cách với kết quả
  thi tốt nghiệp (biên chế xe không có số CCCD).
- 1 học viên có thể thi nhiều lần (nhiều kỳ/nhiều file) - giữ ĐỦ các lần.
"""
import re
import unicodedata
from datetime import date, datetime
from pathlib import Path

import attach_files
import convert_excel_to_json

CO_SO_TRUONG = "GTCC"

# key -> các cách ghi tiêu đề cột có thể gặp (so sánh sau khi bỏ dấu, viết hoa,
# gộp khoảng trắng).
_COLUMNS = {
    "ma_ky": ["MA KY SH"],
    "co_so": ["CO SO DAO TAO"],
    "sbd": ["SO BAO DANH"],
    "ho_ten": ["HO VA TEN", "HO TEN"],
    "ngay_sinh": ["NGAY SINH"],
    "gioi_tinh": ["GIOI TINH"],
    "noi_cu_tru": ["NOI CU TRU", "DIA CHI", "NOI THUONG TRU"],
    "hang": ["HANG GPLX", "HANG"],
    "noi_dung": ["NOI DUNG SH", "NOI DUNG SAT HACH"],
    "lt_diem": ["SO DIEM DAT LY THUYET"],
    "lt_kq": ["KET QUA MON LY THUYET"],
    "h_diem": ["SO DIEM DAT HINH"],
    "h_kq": ["KET QUA MON HINH"],
    "d_diem": ["SO DIEM DAT DUONG"],
    "d_kq": ["KET QUA MON DUONG"],
    "ket_qua": ["KET QUA SAT HACH"],
    "ngay_sh": ["NGAY SAT HACH"],
}
_REQUIRED = ("ho_ten", "ngay_sinh", "ket_qua")


def _fold(text):
    text = unicodedata.normalize("NFD", str(text or ""))
    text = "".join(c for c in text if unicodedata.category(c) != "Mn")
    text = text.replace("đ", "d").replace("Đ", "D")
    return " ".join(text.split()).upper()


def _cell(value):
    if value is None:
        return ""
    if isinstance(value, (datetime, date)):
        return value.strftime("%d/%m/%Y")
    if isinstance(value, float) and value == int(value):
        value = int(value)
    return convert_excel_to_json.clean_text(value)


def norm_date(text):
    """'5/4/2026' -> '05/04/2026' (để so khớp ngày sinh 2 nguồn). Cả kiểu
    năm-tháng-ngày '1994-03-03' / '1994-03-03 00:00:00' (ô Excel dạng ngày
    trong biên chế) - trước đây không đổi nên không khớp với '03/03/1994'."""
    m = re.match(r"^\s*(\d{4})[/.\-](\d{1,2})[/.\-](\d{1,2})(?:[ T]\d{1,2}:\d{2}(?::\d{2})?)?\s*$", text or "")
    if m:
        y, mo, d = m.groups()
        return f"{int(d):02d}/{int(mo):02d}/{y}"
    m = re.match(r"^\s*(\d{1,2})[/.\-](\d{1,2})[/.\-](\d{4})\s*$", text or "")
    if not m:
        return (text or "").strip()
    d, mo, y = m.groups()
    return f"{int(d):02d}/{int(mo):02d}/{y}"


def _date_key(text):
    try:
        return datetime.strptime(norm_date(text), "%d/%m/%Y")
    except ValueError:
        return datetime.min


def student_key(ho_ten, ngay_sinh):
    return (attach_files.normalize_name(ho_ten), norm_date(ngay_sinh))


def _find_header(rows):
    """(chỉ số dòng tiêu đề, {key: chỉ số cột}) - dòng đầu tiên có đủ các
    cột bắt buộc (file có thể có vài dòng tiêu đề/quốc hiệu phía trên)."""
    for r_idx, row in enumerate(rows[:30]):
        folded = [_fold(v) for v in row]
        cols = {}
        for key, names in _COLUMNS.items():
            for c_idx, h in enumerate(folded):
                if h in names:
                    cols[key] = c_idx
                    break
        if all(k in cols for k in _REQUIRED):
            return r_idx, cols
    return None, None


def mon_status(kq):
    """Chuẩn hóa kết quả 1 môn: 'Đạt' / 'Rớt' / 'Vắng' / '' (không thi - 'x')."""
    f = _fold(kq)
    if not f or f == "X":
        return ""
    if f.startswith("DAT"):
        return "Đạt"
    if f.startswith("ROT") or f.startswith("TRUOT") or "KHONG DAT" in f:
        return "Rớt"
    if f.startswith("VANG"):
        return "Vắng"
    return kq


def ket_qua_status(kq):
    """Kết quả chung: 'Đạt' / 'Vắng' / 'Rớt'."""
    f = _fold(kq)
    if f.startswith("DAT"):
        return "Đạt"
    if "VANG" in f:
        return "Vắng"
    return "Rớt"


def load_file(path):
    """Đọc 1 file. Trả (danh sách lượt thi của học viên GTCC, cảnh báo|None)."""
    wb = convert_excel_to_json._load_workbook(path)
    records = []
    for ws in wb.worksheets:
        rows = list(ws.iter_rows(values_only=True))
        h_idx, cols = _find_header(rows)
        if h_idx is None:
            continue
        for row in rows[h_idx + 1:]:
            get = lambda k: _cell(row[cols[k]]) if k in cols and cols[k] < len(row) else ""
            ho_ten = get("ho_ten")
            if not ho_ten:
                continue
            if CO_SO_TRUONG not in _fold(get("co_so")):
                continue
            rec = {k: get(k) for k in _COLUMNS}
            rec["ngay_sinh"] = norm_date(rec["ngay_sinh"])
            rec["ngay_sh"] = norm_date(rec["ngay_sh"])
            rec["source_file"] = Path(path).name
            records.append(rec)
        return records, None
    return [], f"Không tìm thấy dòng tiêu đề (Họ và tên / Ngày sinh / Kết quả sát hạch) trong file: {Path(path).name}"


def build_student_index(courses):
    """(họ tên, ngày sinh) -> danh sách {ma_khoa, lop, giao_vien, xe} của
    các khóa trong biên chế xe có học viên này (bảo lưu có thể >1 khóa)."""
    index = {}
    for c in courses:
        for g in c.get("groups", []):
            for hv in g.get("hoc_vien", []):
                key = student_key(hv.get("ho_ten", ""), hv.get("ngay_sinh", ""))
                if not key[0]:
                    continue
                index.setdefault(key, []).append({
                    "ma_khoa": c.get("ma_khoa", ""),
                    "lop": c.get("lop", ""),
                    "giao_vien": g.get("giao_vien", ""),
                    "xe": g.get("xe", ""),
                })
    return index


def _ngay_sinh_gan_giong(a, b):
    """2 ngày sinh dd/mm/yyyy chỉ lệch tối đa 2 chữ số (gõ nhầm, vd 20/08 - 28/08)."""
    return len(a) == len(b) == 10 and sum(x != y for x, y in zip(a, b)) <= 2


def ghep_lech_ngay_sinh(exam_keys, roster_keys):
    """Học viên trong file kết quả thi KHÔNG khớp đúng (họ tên, ngày sinh) với
    biên chế -> tìm học viên biên chế CÙNG họ tên, ngày sinh lệch tối đa 2 chữ
    số (gõ nhầm 1 bên). Chỉ ghép khi chắc: đúng 1 người biên chế như vậy, người
    đó chưa tự khớp đúng với lượt thi nào, và không có lượt thi nào khác cũng
    muốn ghép vào người đó. -> {key trong file: key biên chế}."""
    exam_keys = set(exam_keys)
    roster_keys = set(roster_keys)
    by_name = {}
    for k in roster_keys:
        by_name.setdefault(k[0], []).append(k)
    out = {}
    for ek in exam_keys:
        if not ek[0] or ek in roster_keys:
            continue
        cands = [rk for rk in by_name.get(ek[0], []) if rk not in exam_keys and _ngay_sinh_gan_giong(ek[1], rk[1])]
        if len(cands) == 1:
            out[ek] = cands[0]
    dem = {}
    for rk in out.values():
        dem[rk] = dem.get(rk, 0) + 1
    return {ek: rk for ek, rk in out.items() if dem[rk] == 1}


def gan_key_bien_che(records, roster_keys):
    """Đặt r["key"] cho các lượt thi (họ tên + ngày sinh trong file), ghép
    lệch ngày sinh nếu có (ghep_lech_ngay_sinh) - lượt được ghép lệch có thêm
    r["ngay_sinh_bien_che"] (ngày sinh theo biên chế) để báo cho người dùng
    sửa lại. Gọi lại được nhiều lần (luôn tính từ họ tên + ngày sinh gốc)."""
    goc = {id(r): student_key(r["ho_ten"], r["ngay_sinh"]) for r in records}
    alias = ghep_lech_ngay_sinh(goc.values(), roster_keys)
    for r in records:
        k = goc[id(r)]
        r["key"] = alias.get(k, k)
        if k in alias:
            r["ngay_sinh_bien_che"] = alias[k][1]
        else:
            r.pop("ngay_sinh_bien_che", None)


def load_all(paths, courses):
    """Đọc mọi file, bỏ lượt trùng (cùng kỳ + SBD + tên - vd 1 file chép 2
    lần), ghép với biên chế xe, đánh số lần thi của từng học viên.
    Trả (records, warnings). Mỗi record có thêm:
      key, lan_thi (1, 2...), so_lan_thi, moi_nhat (bool),
      trang_thai ('Đạt'/'Rớt'/'Vắng'), lt/h/d ('Đạt'/'Rớt'/'Vắng'/''),
      khoa (list ghép từ biên chế, rỗng nếu không ghép được)."""
    warnings = []
    records = []
    seen = set()
    for p in paths:
        if not Path(p).exists():
            continue
        try:
            recs, warn = load_file(p)
        except Exception as exc:  # file hỏng - bỏ qua file đó, báo rõ
            warnings.append(f"Không đọc được file {Path(p).name}: {exc}")
            continue
        if warn:
            warnings.append(warn)
        for r in recs:
            dup = (r["ma_ky"], r["sbd"], attach_files.normalize_name(r["ho_ten"]), r["ngay_sh"])
            if dup in seen:
                continue
            seen.add(dup)
            records.append(r)

    index = build_student_index(courses)
    gan_key_bien_che(records, index.keys())
    by_student = {}
    for r in records:
        r["trang_thai"] = ket_qua_status(r["ket_qua"])
        r["lt"], r["h"], r["d"] = mon_status(r["lt_kq"]), mon_status(r["h_kq"]), mon_status(r["d_kq"])
        r["khoa"] = index.get(r["key"], [])
        by_student.setdefault(r["key"], []).append(r)
    for attempts in by_student.values():
        attempts.sort(key=lambda r: (_date_key(r["ngay_sh"]), r["ma_ky"]))
        for i, r in enumerate(attempts, start=1):
            r["lan_thi"] = i
            r["so_lan_thi"] = len(attempts)
            r["moi_nhat"] = i == len(attempts)
    records.sort(key=lambda r: (_date_key(r["ngay_sh"]), attach_files.normalize_name(r["ho_ten"])))
    return records, warnings


def attempts_of(records, key):
    return sorted((r for r in records if r["key"] == key), key=lambda r: r["lan_thi"])


def join_khoa(r, field):
    return "; ".join(dict.fromkeys(k[field] for k in r["khoa"] if k[field]))


def group_by_student(records):
    """key học viên -> các lượt thi (theo thứ tự lần thi)."""
    out = {}
    for r in sorted(records, key=lambda r: r["lan_thi"]):
        out.setdefault(r["key"], []).append(r)
    return out


def summarize_attempts(attempts):
    """Tóm tắt các lần thi của 1 học viên cho báo cáo. Trả về
    (kết quả: lần thi MỚI NHẤT, vd "Đạt sát hạch (21/12/2026, lần 2)";
     ghi chú: mọi lần Rớt/Vắng, vd "Lần 1 - 07/12/2026: Rớt sát hạch (Rớt Đ)").
    Chưa thi -> ("", "")."""
    if not attempts:
        return "", ""
    last = attempts[-1]
    detail = last["ngay_sh"] + (f", lần {last['lan_thi']}" if len(attempts) > 1 else "")
    ket_qua = f"{last['ket_qua']} ({detail})" if detail else last["ket_qua"]
    ghi_chu = "; ".join(
        f"Lần {r['lan_thi']} - {r['ngay_sh']}: {r['ket_qua']}"
        for r in attempts if r["trang_thai"] != "Đạt"
    )
    return ket_qua, ghi_chu
