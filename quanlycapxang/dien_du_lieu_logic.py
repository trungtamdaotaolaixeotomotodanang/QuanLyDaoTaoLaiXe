"""Logic điền + kiểm tra cột Giáo viên quản lý/Khóa - dùng ở tab ĐIỀN
FILE (xem so_cap_xang_logic.py). Ban đầu viết để tự động điền 2 cột
Giáo viên quản lý/Khóa cho sổ cái hóa đơn GỐC (vd BKeHDMST.xlsx - chưa ai
gõ tay 3 cột Tự nhập) bằng cách suy luận TRỰC TIẾP từ dữ liệu khóa/giáo viên/
xe trong docs/cap_xang_data.json: khớp BIỂN SỐ của dòng với biển số 1 nhóm
(giáo viên, xe) trong 1 khóa, VÀ ngày hóa đơn phải nằm trong khoảng tu_ngay-
den_ngay của khóa đó.

KHÁC với quanlycapxang/merge_tu_nhap_logic.py (suy luận bằng cách khớp "Mã
tra cứu" với 1 sổ KHÁC đã có người gõ tay sẵn - cần có sổ đó) - ở đây suy
luận THẲNG từ phân công, không cần sổ nào đã gõ sẵn trước.

Thực tế nhiều khóa dùng CHUNG 1 xe với khoảng ngày CHỒNG LẤN nhau (khóa sau
khai giảng trước khi khóa trước bế giảng, học viên dùng xe xen kẽ) - nên 1
(biển số, ngày) có thể khớp NHIỀU (giáo viên, khóa). Coi mỗi cột (giáo viên/
khóa) CHẮC CHẮN RIÊNG: nếu mọi candidate cùng 1 giáo viên thì điền Giáo viên
dù Khóa còn mơ hồ (và ngược lại) - tận dụng được nhiều hơn so với chỉ điền
khi khớp đúng 1 CẶP. Xem autofill_for_row()."""
from datetime import datetime

import attach_files
import xe_rieng

_DATE_FORMATS = ("%d/%m/%Y", "%d/%m/%y")

# Số HĐ gốc/Cột 24 ở cuối BKeHDMST.xlsx đều rỗng, không dùng tới.
DROP_LAST_N_COLUMNS = 2
TEACHER_COL_NAME = "Giáo viên quản lý"
KHOA_COL_NAME = "Khóa"
SO_PHIEU_COL_NAME = "Số phiếu"
NEW_COLUMNS = (TEACHER_COL_NAME, KHOA_COL_NAME, SO_PHIEU_COL_NAME)

# "ngày" generic đứng SAU để không đoán nhầm "Ngày-giờ CTỪ" (có trong
# BKeHDMST.xlsx, đứng TRƯỚC "Ngày HĐ" trong bảng) thành cột ngày hóa đơn.
_NGAY_KEYWORD_GROUPS = [["ngày hđ", "ngày cấp"], ["ngày"]]
_PLATE_KEYWORD_GROUPS = [["bsx", "biển số", "biển kiểm soát", "số xe"]]


def _parse_course_date(text):
    text = (text or "").strip()
    for fmt in _DATE_FORMATS:
        try:
            return datetime.strptime(text, fmt)
        except ValueError:
            continue
    return None


def parse_cell_date(value):
    if isinstance(value, datetime):
        return value
    return _parse_course_date(str(value)) if value not in (None, "") else None


def _find_first(headers, keyword_groups):
    """Dò theo TỪNG NHÓM từ khóa theo thứ tự ưu tiên (nhóm trước cụ thể hơn
    nhóm sau) - quét hết các cột với nhóm cụ thể trước khi rơi xuống nhóm
    chung chung hơn, tránh đoán nhầm (xem _NGAY_KEYWORD_GROUPS)."""
    for keywords in keyword_groups:
        for i, h in enumerate(headers):
            low = (h or "").strip().lower()
            if any(kw in low for kw in keywords):
                return i
    return None


def detect_columns(headers):
    """-> {"ngay": chỉ mục cột ngày hóa đơn, "bien_so": chỉ mục cột biển số}
    (None nếu không đoán được - người dùng tự chọn lại qua combo)."""
    return {
        "ngay": _find_first(headers, _NGAY_KEYWORD_GROUPS),
        "bien_so": _find_first(headers, _PLATE_KEYWORD_GROUPS),
    }


def build_output_headers(source_headers):
    """Bỏ DROP_LAST_N_COLUMNS cột cuối của sổ gốc (rỗng, không dùng) + thêm 3
    cột mới NEW_COLUMNS vào cuối."""
    kept = (
        source_headers[:-DROP_LAST_N_COLUMNS] if len(source_headers) > DROP_LAST_N_COLUMNS
        else list(source_headers)
    )
    return list(kept) + list(NEW_COLUMNS)


def candidates_for_row(model, ngay_value, xe_value):
    """-> list các cặp khớp {"giao_vien", "khoa_lop", "ma_khoa", "tu_ngay",
    "den_ngay"} - MỌI (khóa, giáo viên) có xe khớp `xe_value` VÀ `ngay_value`
    nằm trong khoảng tu_ngay-den_ngay của khóa đó. [] nếu biển số/ngày thiếu/
    không đọc được, hoặc không khớp khóa nào."""
    ngay = parse_cell_date(ngay_value)
    xe_norm = attach_files.normalize_plate(str(xe_value)) if xe_value not in (None, "") else ""
    if not ngay or not xe_norm:
        return []
    out, seen = [], set()
    for c in model.courses:
        tu_ngay = _parse_course_date(c.get("tu_ngay", ""))
        den_ngay = _parse_course_date(c.get("den_ngay", ""))
        if not tu_ngay or not den_ngay or not (tu_ngay <= ngay <= den_ngay):
            continue
        for g in c.get("groups", []):
            if attach_files.normalize_plate(g.get("xe", "")) != xe_norm:
                continue
            key = (attach_files.normalize_name(g.get("giao_vien", "")), c.get("lop", ""))
            if key in seen:
                continue
            seen.add(key)
            out.append({
                "giao_vien": g.get("giao_vien", ""), "khoa_lop": c.get("lop", ""),
                "ma_khoa": c.get("ma_khoa", ""),
                "tu_ngay": c.get("tu_ngay", ""), "den_ngay": c.get("den_ngay", ""),
            })
    return out


def gv_cua_xe(model, xe_value, ngay_value):
    """-> [(giáo viên, khóa, tu_ngay, den_ngay)] MỌI giáo viên được phân công xe
    này ở bất kỳ khóa nào, khóa gần ngày hóa đơn nhất trước (mỗi GV 1 dòng)."""
    xe = attach_files.normalize_plate(str(xe_value or ""))
    ngay = parse_cell_date(ngay_value)
    ds = []
    for c in model.courses if xe else ():
        tu, den = _parse_course_date(c.get("tu_ngay", "")), _parse_course_date(c.get("den_ngay", ""))
        cach = max((tu - ngay).days, (ngay - den).days, 0) if tu and den and ngay else 99999
        for g in c.get("groups", []):
            if g.get("giao_vien") and attach_files.normalize_plate(g.get("xe", "")) == xe:
                ds.append((cach, g["giao_vien"], c.get("lop", ""), c.get("tu_ngay", ""), c.get("den_ngay", "")))
    out = {}
    for _cach, gv, *khoa in sorted(ds, key=lambda x: x[0]):
        out.setdefault(attach_files.normalize_name(gv), (gv, *khoa))
    return list(out.values())


def autofill_for_row(candidates):
    """-> (giao_vien_or_None, khoa_lop_or_None) - điền CHẮC CHẮN RIÊNG từng
    cột: cột nào mọi candidate đều cùng 1 giá trị thì điền cột đó, cột kia
    vẫn có thể None nếu còn mơ hồ giữa các candidate (xem docstring module)."""
    if not candidates:
        return None, None
    gvs = {c["giao_vien"] for c in candidates}
    khoas = {c["khoa_lop"] for c in candidates}
    giao_vien = next(iter(gvs)) if len(gvs) == 1 else None
    khoa_lop = next(iter(khoas)) if len(khoas) == 1 else None
    return giao_vien, khoa_lop


# ---------------------------------------------------------------------------
# Sổ ĐÃ có người nhập tay GV/Khóa/Số phiếu (vd sheet PETROLIMEX: "GV Quản lý*
# (Tự nhập)", "Khóa* (Tự nhập)", "Số phiếu* (Tự nhập)"): KHÔNG thêm cột mới /
# bỏ cột như sổ gốc BKeHDMST - giữ nguyên, ô nào đã nhập thì KIỂM TRA, ô nào
# trống mà đoán chắc được thì app TỰ ĐIỀN (đánh dấu rõ là app điền).
# ---------------------------------------------------------------------------
NOTE_COL_NAME = "Ghi chú (app)"

MUC_OK, MUC_TU_DIEN, MUC_CANH_BAO, MUC_LOI, MUC_THIEU = "ok", "tu_dien", "canh_bao", "loi", "thieu"


def detect_entered_columns(headers):
    """-> {"gv", "khoa", "so_phieu"}: chỉ mục cột người dùng TỰ NHẬP đã có sẵn
    trong sổ (None nếu không có). Có đủ gv + khoa -> chế độ "kiểm tra + điền
    bổ sung" (xem check_row), không thì chế độ sổ gốc (thêm 3 cột mới)."""
    out = {"gv": None, "khoa": None, "so_phieu": None}
    for i, h in enumerate(headers):
        low = (h or "").strip().lower()
        if out["gv"] is None and ("giáo viên" in low or low.startswith("gv")):
            out["gv"] = i
        elif out["khoa"] is None and low.startswith("khóa"):
            out["khoa"] = i
        elif out["so_phieu"] is None and "số phiếu" in low:
            out["so_phieu"] = i
    return out


def _text(v):
    return "" if v is None else str(v).strip()


def check_row(matcher, ngay_value, xe_value, gv_value, khoa_value, candidates):
    """Kiểm tra/điền 1 dòng. `matcher` = tong_hop_petrolimex._Matcher (cùng
    cách đối chiếu với tab TỔNG HỢP PETROLIMEX: hiểu mã khóa ghi tắt/sai, tên
    không dấu, lớp anh em cùng đợt). -> dict:
      gv, khoa: giá trị cuối (giữ nguyên nếu người dùng đã nhập)
      gv_auto, khoa_auto: True nếu app vừa tự điền ô đó
      bad: tập ô bị lỗi/cảnh báo ("gv"/"khoa")
      sua: ô trong `bad` chắc chắn phải sửa (không chỉ cần xem lại)
      muc: MUC_* nặng nhất của dòng; notes: list câu giải thích."""
    import tong_hop_petrolimex as th

    gv_in, khoa_in = _text(gv_value), _text(khoa_value)
    res = {"gv": gv_in, "khoa": khoa_in, "gv_auto": False, "khoa_auto": False,
           "bad": set(), "sua": set(), "muc": MUC_OK, "notes": []}
    rank = {MUC_OK: 0, MUC_TU_DIEN: 1, MUC_THIEU: 2, MUC_CANH_BAO: 3, MUC_LOI: 4}

    def flag(muc, note, cell=None, sua=False):
        if cell and (sua or muc == MUC_LOI):
            res["sua"].add(cell)
        if rank[muc] > rank[res["muc"]]:
            res["muc"] = muc
        res["notes"].append(note)
        if cell:
            res["bad"].add(cell)

    def goi_y():
        if not candidates:
            return ""
        ds = "; ".join(dict.fromkeys(f"{c['giao_vien']} - {c['khoa_lop']}" for c in candidates))
        return f" Theo biển số + ngày HĐ: {ds}."

    ten_rieng = xe_rieng.ten_cua(_text(xe_value))
    if ten_rieng:  # không ghép giáo viên/khóa, khóa để trống là đúng
        if not gv_in:
            res["gv"], res["gv_auto"] = ten_rieng, True
            flag(MUC_TU_DIEN, f"Xe riêng của {ten_rieng} - không thuộc giáo viên/khóa nào.")
        elif not xe_rieng.dung_ten(gv_in, ten_rieng):
            flag(MUC_CANH_BAO, f"Đây là xe riêng của {ten_rieng}, không phải xe của '{gv_in}'.", "gv", True)
        return res

    xe = attach_files.normalize_plate(_text(xe_value))
    ngay = parse_cell_date(ngay_value)
    gvn = th._name_key(gv_in)

    # ---- Khóa trống: điền theo biển số + ngày (lọc theo GV nếu đã nhập GV)
    if not khoa_in and _text(xe_value).upper() == "CAN/PHUY":
        flag(MUC_THIEU, "Biển số ghi 'Can/Phuy' (đổ can) - không tự xác định được khóa, điền tay nếu cần.")
        return res
    if not khoa_in:
        cands = candidates
        if gv_in:
            cands = [c for c in candidates if th._name_key(c["giao_vien"]) == gvn]
            if candidates and not cands:
                flag(MUC_CANH_BAO, f"GV '{gv_in}' không dạy xe {_text(xe_value)} vào ngày này.{goi_y()}", "gv", True)
        khoas = {c["khoa_lop"] for c in cands}
        if len(khoas) == 1:
            res["khoa"], res["khoa_auto"] = next(iter(khoas)), True
        if not gv_in:
            gvs = {c["giao_vien"] for c in cands}
            if len(gvs) == 1:
                res["gv"], res["gv_auto"] = next(iter(gvs)), True
        tu_dien = [n for n, a in (("GV", res["gv_auto"]), ("Khóa", res["khoa_auto"])) if a]
        if tu_dien:
            flag(MUC_TU_DIEN, f"App tự điền {', '.join(tu_dien)} theo biển số + ngày HĐ.")
        if not res["khoa"] and not candidates and xe_rieng.la_noi_bo(_text(xe_value)):
            if not res["gv"]:
                res["gv"], res["gv_auto"] = xe_rieng.tim(_text(xe_value))["ten"], True
                flag(MUC_TU_DIEN, "App tự điền GV theo tab NGOẠI LỆ.")
            res["notes"].append("Xe dạy nội bộ - để trống khóa cũng được.")
            return res
        if not res["khoa"] or not res["gv"]:
            thieu = [n for n, v in (("GV", res["gv"]), ("Khóa", res["khoa"])) if not v]
            flag(MUC_THIEU, f"Chưa xác định được {', '.join(thieu)}"
                 + (" (nhiều khả năng - nhấp đúp ô cam để chọn)." if len(candidates) > 1
                    else " (không khớp xe/ngày nào trong phân công)."))
        return res

    # ---- Khóa đã nhập: kiểm tra
    course, kieu = matcher.course_of_lop(khoa_in, xe, gvn)
    noi_bo = xe_rieng.la_noi_bo(_text(xe_value))
    if course is None and xe_rieng.lop_noi_bo(_text(xe_value), khoa_in):
        if not gv_in:
            res["gv"], res["gv_auto"] = xe_rieng.tim(_text(xe_value))["ten"], True
            flag(MUC_TU_DIEN, "App tự điền GV theo tab NGOẠI LỆ.")
        res["notes"].append("Xe dạy nội bộ - khóa này không có trong app, không tính vào định mức.")
        return res
    if course is None:
        flag(MUC_LOI, f"{kieu}.{goi_y()}", "khoa")
        if not gv_in and len({c['giao_vien'] for c in candidates}) == 1:
            res["gv"], res["gv_auto"] = candidates[0]["giao_vien"], True
            flag(MUC_TU_DIEN, "App tự điền GV theo biển số + ngày HĐ.")
        return res
    lop = course.get("lop", "")
    if kieu == th.GHEP_DOAN:
        flag(MUC_CANH_BAO, f"Khóa ghi '{khoa_in}' - đúng ra là {lop}? (sửa lại cho đúng mã lớp)", "khoa", True)

    key, kieu2 = matcher.row_key(course, xe, gvn) if gv_in else (None, None)
    if not gv_in:
        # GV trống: lấy GV phân công cho xe này trong khóa (nếu chỉ 1 người)
        gvs = {g.get("giao_vien", "") for g in course.get("groups", [])
               if attach_files.normalize_plate(g.get("xe", "")) == xe}
        if len(gvs) == 1:
            res["gv"], res["gv_auto"] = next(iter(gvs)), True
            flag(MUC_TU_DIEN, f"App tự điền GV theo phân công xe {_text(xe_value)} khóa {lop}.")
        else:
            flag(MUC_THIEU, "Chưa xác định được GV" + (" (xe có nhiều GV trong khóa)." if gvs
                                                        else f" - xe {_text(xe_value)} không thuộc khóa {lop}."))
    elif key is None:
        key2, course2 = matcher.sibling_row_key(course, xe, gvn)
        if key2 is not None:
            flag(MUC_CANH_BAO, f"Xe/GV thuộc khóa '{course2.get('lop', '')}', sổ ghi '{khoa_in}' "
                 f"- sửa lại thành {course2.get('lop', '')}.", "khoa", True)
            course = course2
        elif noi_bo:
            res["notes"].append(f"Xe dạy nội bộ - không có trong phân công khóa {lop}, không tính vào định mức.")
        else:
            flag(MUC_LOI, f"{kieu2}.{goi_y()}", "gv")
    elif kieu2 == th.GHEP_DOAN:
        gv_pc = key[2]
        if th._name_key(gv_pc) != gvn:
            flag(MUC_CANH_BAO, f"Tên GV '{gv_in}' khác phân công: xe này của '{gv_pc}'.", "gv", True)
        else:
            flag(MUC_CANH_BAO, f"Xe {_text(xe_value)} không phải xe phân công của '{gv_in}' "
                 f"(xe phân công: {key[1]}) - xe thay thế?", "gv")

    # Ngày HĐ phải trong thời gian khóa
    tu = _parse_course_date(course.get("tu_ngay", ""))
    den = _parse_course_date(course.get("den_ngay", ""))
    if ngay and tu and den and not (tu <= ngay <= den):
        flag(MUC_CANH_BAO, f"Ngày HĐ {ngay:%d/%m/%Y} ngoài thời gian khóa {course.get('lop', '')} "
             f"({course.get('tu_ngay')} - {course.get('den_ngay')}).", "khoa")
    return res
