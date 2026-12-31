"""Gom CẢNH BÁO những chỗ app phải tự suy đoán (tên viết tắt, mã khóa ghi
tắt, xe thay thế...) hoặc dữ liệu chưa chuẩn - dùng cho 2 tab:
- CẢNH BÁO của toàn app (tab_canh_bao.py): cua_app().
- ĐIỀN FILE - CẢNH BÁO (dien_file_canh_bao.py): cua_dong_so() cho từng dòng
  sheet PETROLIMEX/NLDACAP.

1 cảnh báo = dict: muc (khóa so_cap_xang_logic.MUC_*; MUC_TU_DIEN = "Lưu ý"),
loai, nguon, ghi (đang ghi thế nào), hieu (app hiểu/gợi ý), giai_thich (vì
sao + cách sửa), dong (list đối tượng nguồn), o_dau (chữ), lit.
Các dòng giống nhau (cùng nguồn, loại, ghi, hieu) gộp thành 1 cảnh báo."""
import difflib
from collections import defaultdict

import attach_files
import cap_xang_store
import dinh_muc_override_store
import phan_cong
import fuel_norm
import so_cap_xang as so
import so_cap_xang_logic as lg
import tong_hop_petrolimex as th
import xe_rieng

LOI, CANH_BAO, THIEU, LUU_Y = lg.MUC_LOI, lg.MUC_CANH_BAO, lg.MUC_THIEU, lg.MUC_TU_DIEN
TEN_MUC = {LOI: "Sai", CANH_BAO: "Cần xem lại", THIEU: "Còn thiếu", LUU_Y: "Lưu ý"}


def _cb(muc, loai, ghi, hieu, giai_thich, sua=None):
    return {"muc": muc, "loai": loai, "ghi": ghi, "hieu": hieu, "giai_thich": giai_thich, "sua": sua or {}}


def gop(items):
    """items: [(nguồn, cb, đối tượng dòng, nhãn "ở đâu", số lít)] -> list cảnh
    báo đã gộp, nặng trước, nhiều dòng trước."""
    out = {}
    for nguon, cb, dong, nhan, lit in items:
        key = (nguon, cb["loai"], cb["ghi"], cb["hieu"], tuple(sorted(cb["sua"].items())))
        g = out.get(key)
        if g is None:
            g = out[key] = {**cb, "nguon": nguon, "dong": [], "nhan": [], "lit": 0.0}
        g["dong"].append(dong)
        g["nhan"].append(str(nhan))
        g["lit"] += lit or 0
        if lg.RANK[cb["muc"]] > lg.RANK[g["muc"]]:
            g["muc"] = cb["muc"]
    for g in out.values():
        g["o_dau"] = ", ".join(x for x in dict.fromkeys(g["nhan"]) if x)
    return sorted(out.values(), key=lambda g: (-lg.RANK[g["muc"]], g["nguon"], g["loai"], -len(g["dong"])))


# ---------------------------------------------------------------- tên giáo viên
class TenChuan:
    """Danh sách tên giáo viên chuẩn (app quản lý giáo viên) để dò tên ghi tắt."""

    def __init__(self, model):
        self.theo_khoa = defaultdict(set)
        self.chuan = set()
        for t in model.all_teachers():
            self.theo_khoa[th._name_key(t)].add(t)
            self.chuan.add(attach_files.normalize_name(t))

    def dung(self, ten):
        return attach_files.normalize_name(ten) in self.chuan

    def la_gv_khac(self, ten):
        return th._name_key(ten) in self.theo_khoa

    def bo_dau(self, ten):
        """Tên chuẩn chỉ khác dấu/ghi chú trong ngoặc, None nếu không rõ 1 người."""
        ds = self.theo_khoa.get(th._name_key(ten), ())
        return next(iter(ds)) if len(ds) == 1 else None

    @staticmethod
    def giong(a, b):
        """2 tên có thể là 1 người: 'ĐÔNG PHƯƠNG' / 'Ng. Th. Nhân' / gõ sai 1-2 chữ."""
        x, y = th._name_key(a).replace(".", " ").split(), th._name_key(b).split()
        # Tên gọi (chữ cuối) phải trùng hẳn: "Nguyễn Thanh Tùng" và "Nguyễn
        # Thành Trung" rất giống mặt chữ nhưng là 2 người.
        if not x or not y or x[-1] != y[-1]:
            return False
        if difflib.SequenceMatcher(None, " ".join(x), " ".join(y)).ratio() >= 0.85:
            return True
        # Viết tắt: từng chữ của tên ngắn là đầu của 1 chữ trong tên đủ, đúng
        # thứ tự.
        if len(x) > len(y):
            return False
        i = 0
        for chu in x:
            while i < len(y) and not y[i].startswith(chu):
                i += 1
            if i == len(y):
                return False
            i += 1
        return True

    def gan_giong(self, ten):
        return [t for ds in self.theo_khoa.values() for t in ds if self.giong(ten, t)][:5]


# ---------------------------------------------------------------- dòng file sổ
class BoiCanh:
    def __init__(self, model):
        self.model = model
        self.matcher = th._Matcher(model.courses)
        self.ten = TenChuan(model)
        self.xe = {attach_files.normalize_plate(g.get("xe", "")) for c in model.courses
                   for g in c.get("groups", [])} - {""}


def _goi_y(cands):
    return "; ".join(dict.fromkeys(f"{c['giao_vien']} - {c['khoa_lop']}" for c in lg.sort_candidates(cands)))


def cua_dong_so(bc, gv, khoa, xe_ghi, ngay, cands, auto):
    """Cảnh báo về GV/khóa/xe/ngày của 1 dòng sổ. auto: tập {"gv","khoa"} app
    vừa tự điền. "sua" của từng cảnh báo dùng khóa "gv"/"khoa"/"xe"."""
    out = []
    xe = attach_files.normalize_plate(xe_ghi)
    gvn = th._name_key(gv)
    std = xe in th.XE_SO_TU_DONG
    goi_y = _goi_y(cands)
    cb_xe = None  # cảnh báo biển số lạ + các xe gần giống
    gan_xe = []
    if auto:
        ten = [n for k, n in (("gv", f"GV {gv}"), ("khoa", f"khóa {khoa}")) if k in auto]
        out.append(_cb(LUU_Y, "App vừa tự điền", f"(trống) - xe {xe_ghi}", ", ".join(ten),
                       "App điền theo biển số + ngày. Xem lại cho đúng rồi mới ghi vào file."))
    ten_rieng = xe_rieng.ten_cua(xe_ghi)
    if ten_rieng:
        if gv and not xe_rieng.dung_ten(gv, ten_rieng):
            out.append(_cb(CANH_BAO, "GV khác chủ xe", f"{gv} - xe {xe_ghi}", ten_rieng, f"Đây là xe riêng của {ten_rieng}, "
                           "không thuộc giáo viên/khóa nào.", {"gv": ten_rieng}))
        return out
    if xe_ghi.strip().upper() == "CAN/PHUY":
        if not gv or not khoa:
            out.append(_cb(THIEU, "Đổ can/phuy chưa rõ người", xe_ghi, "", "Không có biển số nên app không đoán được "
                           "GV/khóa - điền tay."))
            return out
    noi_bo = xe_rieng.la_noi_bo(xe_ghi)
    if xe and xe not in bc.xe and not std and not noi_bo and xe_ghi.strip().upper() != "CAN/PHUY":
        gan_xe = [so.format_plate(x) for x in sorted(bc.xe) if x[-5:] == xe[-5:] or
               difflib.SequenceMatcher(None, x, xe).ratio() >= 0.87]
        cb_xe = _cb(CANH_BAO, "Biển số không có trong phân công", xe_ghi,
                    "Gần giống: " + ", ".join(gan_xe) if gan_xe else "",
                    "Xe này không thuộc khóa nào trong app - gõ sai biển số hoặc xe mượn ngoài.")
        out.append(cb_xe)

    # ---- tên GV so với danh sách chuẩn
    ten_da_bao = False
    if not gv:
        out.append(_cb(THIEU, "Thiếu GV", f"(trống) - xe {xe_ghi}", goi_y, "Chưa xác định được giáo viên - chọn trong "
                       "gợi ý hoặc gõ tay."))
    elif not bc.ten.dung(gv):
        chuan = bc.ten.bo_dau(gv)
        if chuan:
            ten_da_bao = True
            out.append(_cb(CANH_BAO, "Tên GV thiếu dấu/ghi khác", gv, chuan, "App hiểu là cùng 1 người. Sửa thành tên "
                           "chuẩn để công thức Excel cũng khớp.", {"gv": chuan}))

    # ---- mã khóa
    course = None
    if not khoa and lg.khoa_trong_duoc(xe_ghi, cands):
        pass
    elif not khoa:
        ds = [gt for gt, _n in lg.khoa_choices(cands, gv)]
        out.append(_cb(THIEU, "Thiếu khóa", f"(trống) - {gv or 'chưa rõ GV'}, xe {xe_ghi}", ", ".join(ds),
                       "App không tự chọn khi có nhiều khóa hoặc không có khóa nào khớp xe + ngày."))
    else:
        course, kieu = bc.matcher.course_of_lop(khoa, xe, gvn)
        if course is None and xe_rieng.lop_noi_bo(xe_ghi, khoa):
            pass
        elif course is None:
            ds = list(dict.fromkeys(gt for gt, _n in lg.khoa_choices(cands, gv)))
            # Chỉ gợi ý sửa khi chữ ghi trông giống mã đó ("NHCEK10.26"), không
            # thay những ghi chú như "XE CÔNG VỤ", "Mô tô".
            sua = len(ds) == 1 and difflib.SequenceMatcher(None, th._norm_lop(khoa), th._norm_lop(ds[0])).ratio() >= 0.75
            out.append(_cb(LOI, "Mã khóa không nhận ra", khoa, ("Theo xe + ngày: " + ", ".join(ds)) if ds else "",
                           f"{kieu}. Dòng này KHÔNG được tính vào khóa nào.", {"khoa": ds[0]} if sua else None))
        elif kieu == th.GHEP_DOAN:
            out.append(_cb(CANH_BAO, "Mã khóa ghi tắt/sai", khoa, course.get("lop", ""),
                           "App đoán theo số khóa + xe/GV. Sửa thành đúng mã lớp.", {"khoa": course.get("lop", "")}))

    # ---- GV + xe so với phân công của khóa
    if course is not None and gv:
        lop = course.get("lop", "")
        key, kieu = bc.matcher.row_key(course, xe, gvn)
        if key is None:
            key2, c2 = bc.matcher.sibling_row_key(course, xe, gvn)
            if key2 is not None:
                out.append(_cb(CANH_BAO, "Ghi nhầm lớp cùng đợt", f"{khoa} - {gv}, xe {xe_ghi}", c2.get("lop", ""),
                               f"Xe/GV này thuộc lớp {c2.get('lop', '')}, không thuộc {lop}. App đang tính vào "
                               f"{c2.get('lop', '')}.", {"khoa": c2.get("lop", "")}))
                course, key, kieu = c2, key2, th.GHEP_DOAN
            elif not noi_bo:
                gan = [] if bc.ten.dung(gv) or ten_da_bao else bc.ten.gan_giong(gv)
                out.append(_cb(LOI, "Xe/GV không thuộc khóa", f"{khoa} - {gv}, xe {xe_ghi}",
                               goi_y or ("Tên gần giống: " + ", ".join(gan) if gan else ""),
                               f"Khóa {lop} không phân công cả GV lẫn xe này. Dòng này KHÔNG được tính vào khóa nào.",
                               {"gv": gan[0]} if len(gan) == 1 else None))
                ten_da_bao = True
        if key is not None and key[2]:
            pc = key[2]
            if th._name_key(pc) != gvn:
                if bc.ten.la_gv_khac(gv):
                    out.append(_cb(CANH_BAO, "GV khác phân công", f"{gv} - xe {xe_ghi}, {lop}", pc,
                                   f"Xe này trong khóa {lop} phân công cho {pc}, app đang tính cho {pc}. Hai người khác "
                                   "nhau nên app không tự sửa: xem lại GV, biển số hoặc phân công."))
                else:
                    giong = bc.ten.giong(gv, pc)
                    out.append(_cb(CANH_BAO, "Tên GV viết tắt/gõ sai" if giong else "Tên GV không có trong danh sách",
                                   gv, pc, f"App hiểu là {pc} vì đúng xe phân công." + (
                                       " Sửa thành tên đầy đủ." if giong else " Hai tên khác hẳn nhau - xem lại."),
                                   {"gv": pc} if giong else None))
                ten_da_bao = True
            elif cb_xe is not None and so.format_plate(key[1]) in gan_xe:
                # Gần giống ĐÚNG xe phân công của GV này trong khóa: gõ nhầm biển số.
                dung = so.format_plate(key[1])
                cb_xe.update(loai="Biển số gõ sai", hieu=dung, sua={"xe": dung},
                             giai_thich=f"Không có xe này trong app, chỉ khác 1-2 ký tự so với xe phân công {dung} của "
                                        "GV trong khóa. App đang tính vào xe đó.")
            elif xe and attach_files.normalize_plate(key[1]) != xe:
                out.append(_cb(LUU_Y, "Xe thay thế", f"{gv} - xe {xe_ghi}, {lop}", so.format_plate(key[1]),
                               f"Xe phân công của GV trong khóa này là {so.format_plate(key[1])}. App tính vào xe đó. "
                               "Đúng là xe thay thế thì để nguyên."))
    if noi_bo and xe_rieng.dung_ten(gv, xe_rieng.tim(xe_ghi)["ten"]):
        ten_da_bao = True  # người dùng xe khai ở tab NGOẠI LỆ, có thể không phải GV
    if gv and not ten_da_bao and not bc.ten.dung(gv):
        gan = bc.ten.gan_giong(gv)
        out.append(_cb(CANH_BAO, "Tên GV không có trong danh sách", gv, ", ".join(gan),
                       "Không có tên này trong danh sách giáo viên của app.", {"gv": gan[0]} if len(gan) == 1 else None))

    # ---- ngày so với thời gian khóa
    if course is not None and ngay:
        tu, den = th._to_date(course.get("tu_ngay", "")), th._to_date(course.get("den_ngay", ""))
        if tu and den and not tu <= ngay <= den:
            out.append(_cb(CANH_BAO, "Ngày ngoài thời gian khóa",
                           f"{course.get('lop', '')} ({course.get('tu_ngay')} - {course.get('den_ngay')})", goi_y,
                           ("Ngày trước khai giảng." if ngay < tu else "Ngày sau bế giảng.")
                           + " Có thể ghi nhầm khóa hoặc nhầm ngày."))
    return out


# ---------------------------------------------------------------- toàn app
def cua_app(model, file_so=None):
    """Cảnh báo dữ liệu trong app. "dong" là id phiếu với nguồn "Phiếu trong
    app". file_so: file sổ đang dùng - chỉ tóm tắt số dòng, chi tiết ở tab
    ĐIỀN FILE - CẢNH BÁO."""
    items = []
    bc = BoiCanh(model)
    khoa_theo_ma = {c["ma_khoa"]: c for c in model.courses}
    _cua_phieu(model, bc, khoa_theo_ma, items)
    _cua_dinh_muc(model, bc, khoa_theo_ma, items)
    _cua_danh_sach(model, bc, items)
    if file_so is not None:
        _cua_file(model, file_so, items)
    return gop(items)


def _cua_phieu(model, bc, khoa_theo_ma, items):
    nguon = "Phiếu trong app"
    trung = defaultdict(list)
    phieu = cap_xang_store.load()["records"]

    def them(p, *a):
        nhan = f"{p.get('ngay_cap', '')} {p.get('giao_vien', '')} {p.get('lop', '')} ({p.get('so_luong') or 0:g} lít)"
        items.append((nguon, _cb(*a), p["id"], nhan, p.get("so_luong")))

    for p in phieu:
        gv, xe, lop = p.get("giao_vien", ""), p.get("xe", ""), p.get("lop", "")
        plate = attach_files.normalize_plate(xe)
        vi = model.wallet_key_of(p)
        diag = model.orphan_reason(p)
        course = khoa_theo_ma.get(p.get("ma_khoa", ""))
        if diag and plate in th.XE_SO_TU_DONG and course is not None:
            them(p, LUU_Y, "Xe số tự động dùng chung", f"{gv} - xe {so.format_plate(xe)}, {lop}",
                 f"Dòng {th.HANG_SO_TU_DONG} của {lop}", "Xe số tự động không nằm trong phân công. TONGHOP tính vào dòng "
                 "riêng của khóa, tab ĐỊNH MỨC XĂNG không trừ phiếu này cho giáo viên nào.")
        elif diag:
            hieu = f"App đang tính vào xe {so.format_plate(vi[1])}" if vi else "KHÔNG được tính vào khóa nào"
            them(p, CANH_BAO if vi else LOI, "Phiếu không khớp phân công",
                 f"{gv} - xe {so.format_plate(xe)}, {lop or p.get('ma_khoa', '')}", hieu, model.orphan_text(diag))
        elif vi and attach_files.normalize_plate(vi[1]) != plate:
            them(p, LUU_Y, "Xe thay thế", f"{gv} - xe {so.format_plate(xe)}, {lop}", so.format_plate(vi[1]),
                 f"Xe phân công là {so.format_plate(vi[1])}, app trừ phiếu vào định mức xe đó. Đúng là xe thay thế "
                 "thì để nguyên.")
        if course is not None and lop and th._norm_lop(lop) != th._norm_lop(course.get("lop", "")):
            them(p, CANH_BAO, "Mã lớp khác khóa", f"{lop} (mã khóa {p.get('ma_khoa')})", course.get("lop", ""),
                 "Lớp ghi trên phiếu khác lớp của mã khóa. App tính theo mã khóa.")
        ngay = th._to_date(p.get("ngay_cap"))
        if ngay is None:
            them(p, LOI, "Ngày cấp không đúng", p.get("ngay_cap") or "(trống)", "", "Gõ lại dạng dd/mm/yyyy.")
        else:
            tu = th._to_date(course.get("tu_ngay")) if course else None
            den = th._to_date(course.get("den_ngay")) if course else None
            if tu and den and not tu <= ngay <= den:
                them(p, CANH_BAO, "Ngày ngoài thời gian khóa", f"{course.get('lop')} ({course.get('tu_ngay')} - "
                     f"{course.get('den_ngay')})", "", "Có thể ghi nhầm khóa hoặc nhầm ngày cấp.")
        if not (p.get("so_luong") or 0) > 0:
            them(p, LOI, "Số lít không đúng", str(p.get("so_luong") or "(trống)"), "", "Sửa lại số lượng.")
        for f, ten in (("so_phieu", "số phiếu"), ("mat_hang", "nhiên liệu")):
            if not p.get(f):
                them(p, THIEU, f"Phiếu thiếu {ten}", "(trống)", "", "Phiếu nhập gộp từ sổ Excel thường không có. Số lít "
                     "vẫn tính bình thường, chỉ không dò lại được theo tờ phiếu.")
        trung[(attach_files.normalize_name(gv), p.get("ma_khoa"), plate, ngay, p.get("so_luong"), p.get("so_phieu"))].append(p)
    for ds in trung.values():
        for p in ds if len(ds) > 1 else ():
            them(p, CANH_BAO, "Phiếu có thể nhập 2 lần", f"{p.get('giao_vien')} - xe {so.format_plate(p.get('xe', ''))}, "
                 f"{p.get('ngay_cap')}, {p.get('so_luong') or 0:g} lít", "", "Giống hệt nhau cả GV, khóa, xe, ngày, số lít "
                 "và số phiếu. Nhập nhầm thì xóa bớt ở tab CẤP XĂNG.")


def _cua_dinh_muc(model, bc, khoa_theo_ma, items):
    nguon = "Bảng định mức"
    rows = fuel_norm.load_rows()
    cap = {(attach_files.normalize_plate(r["so_xe"]), attach_files.normalize_name(r["ho_ten"])) for r in rows}
    theo_xe = defaultdict(list)
    for r in rows:
        theo_xe[attach_files.normalize_plate(r["so_xe"])].append(r)
        ten, nhan = r["ho_ten"], f"xe {so.format_plate(r['so_xe'])} ({r['dinh_muc']:g} lít/HV)"
        if ten and not bc.ten.dung(ten):
            gan = [bc.ten.bo_dau(ten)] if bc.ten.bo_dau(ten) else bc.ten.gan_giong(ten)
            items.append((nguon, _cb(CANH_BAO, "Tên GV không khớp danh sách", ten,
                                     "Gần giống: " + ", ".join(gan) if gan else "",
                                     "Dòng định mức này không áp được đúng người, app chỉ dùng nó theo biển số xe. Người "
                                     "đã nghỉ thì để nguyên; nếu là GV đang dạy, sửa ô Định mức/HV của GV đó ở tab ĐỊNH "
                                     "MỨC XĂNG."), None, nhan, 0))
    for c in model.courses:
        for g in c.get("groups", []):
            xe, gv = attach_files.normalize_plate(g.get("xe", "")), g.get("giao_vien", "")
            if (xe, attach_files.normalize_name(gv)) in cap:
                continue
            dm, _k = model.lookup_dinh_muc(g.get("xe", ""), gv)
            ghi = f"{gv} - xe {so.format_plate(g.get('xe', ''))}"
            if dm is None:
                cb = _cb(LOI, "Chưa có định mức", ghi, "", "App không tính được tổng định mức. Nhập định mức ở tab ĐỊNH "
                         "MỨC XĂNG.")
            else:
                cua = theo_xe[xe][-1]["ho_ten"]
                cb = _cb(LUU_Y, "Định mức lấy theo biển số", ghi, f"{dm:g} lít/HV (dòng của {cua or 'xe này'})",
                         "Bảng định mức chưa có dòng cho đúng cặp GV + xe này nên app lấy định mức của xe. Khác thực tế "
                         "thì sửa ở tab ĐỊNH MỨC XĂNG.")
            items.append((nguon, cb, None, c.get("lop", ""), 0))
    store = dinh_muc_override_store.load()
    co = set()
    for c in model.courses:
        for g in c.get("groups", []):
            for ca in ("", g.get("ca", "")):
                co.add(dinh_muc_override_store._key(c["ma_khoa"], g.get("xe", ""), g.get("giao_vien", ""), ca))
    for muc, ten in (("overrides", "định mức"), ("so_hoc_vien", "số học viên"), ("dieu_chinh", "điều chỉnh +/- lít")):
        for k, v in store[muc].items():
            if k not in co:
                lop = khoa_theo_ma.get(v.get("ma_khoa"), {}).get("lop") or v.get("ma_khoa", "")
                items.append((nguon, _cb(CANH_BAO, "Số sửa tay không còn áp dụng",
                                         f"{ten}: {v.get('giao_vien', k)} - xe {so.format_plate(v.get('xe', ''))}, {lop}", "",
                                         "Phân công của khóa đã đổi (GV, xe hoặc ca) nên số đã sửa tay không còn khớp dòng "
                                         "nào. Sửa lại ở tab KHÓA HỌC cho phân công mới."), None, v.get("updated_at", ""), 0))


def _cua_danh_sach(model, bc, items):
    nguon = "Danh sách giáo viên/khóa"
    for ds in bc.ten.theo_khoa.values():
        if len(ds) > 1:
            items.append((nguon, _cb(CANH_BAO, "Tên GV chỉ khác nhau dấu", " / ".join(sorted(ds)), "",
                                     "Sổ gõ thiếu dấu thì app không phân biệt được các tên này. Cùng 1 người thì sửa lại "
                                     "ở app quản lý giáo viên."), None, "", 0))
    ds_gv = {attach_files.normalize_name(t) for t in model.all_teacher_names}
    for c in model.courses:
        lop = c.get("lop", "")
        tu, den = th._to_date(c.get("tu_ngay")), th._to_date(c.get("den_ngay"))
        if not tu or not den or tu > den:
            items.append((nguon, _cb(LOI, "Khóa sai/thiếu ngày", lop, f"{c.get('tu_ngay') or '?'} - {c.get('den_ngay') or '?'}",
                                     "App không đoán được GV/khóa theo ngày cho khóa này. Sửa ở app quản lý giáo viên."),
                          None, lop, 0))
        for m in c.get("phan_cong_muc", []):
            if m["loi"] and m["loai"] != "xoa":
                items.append((nguon, _cb(CANH_BAO, "Dòng thêm/sửa tay không còn áp dụng",
                                         phan_cong.ten_dong(m.get("moi") or m["dong"]), m["loi"][0].upper() + m["loi"][1:],
                                         "Dòng này không được tính định mức. Xem ở tab KHÓA HỌC, nút \"Dòng gốc đã "
                                         "sửa/xóa\", rồi thêm lại nếu còn cần."), None, lop, 0))
        for g in c.get("groups", []):
            gv, xe = g.get("giao_vien", ""), g.get("xe", "")
            if not gv or not xe:
                items.append((nguon, _cb(LOI, "Phân công thiếu GV/xe", f"{gv or '(trống)'} - xe {xe or '(trống)'}", "",
                                         "Bổ sung ở app quản lý giáo viên."), None, lop, 0))
            elif ds_gv and attach_files.normalize_name(gv) not in ds_gv:
                gan = [t for t in bc.ten.gan_giong(gv) if t != gv]
                items.append((nguon, _cb(CANH_BAO, "GV phân công không có trong danh sách", gv, ", ".join(gan),
                                         "Tên trong bảng phân xe chưa khớp danh sách giáo viên. Sửa ở app quản lý giáo "
                                         "viên."), None, lop, 0))


def _cua_file(model, path, items):
    nguon = "File sổ (ĐIỀN FILE)"
    try:
        res = th.build(model, th.load_petrolimex(path))
    except Exception as e:  # đang mở dở/hỏng
        items.append((nguon, _cb(LOI, "Không đọc được file sổ", path.name, "", str(e)), None, "", 0))
        return
    for h in res["chua_ghep"]:
        if h["ly_do"] == xe_rieng.ly_do_khong_ghep(h["bsx"]):
            continue  # không thuộc khóa nào là đúng
        items.append((nguon, _cb(LOI, "Hóa đơn chưa ghép được khóa", "Sheet PETROLIMEX", "KHÔNG được tính vào khóa nào",
                                 "Xem từng dòng và sửa ở tab ĐIỀN FILE - CẢNH BÁO."), None, f"dòng {h['dong']}", h["so_luong"]))
    for h in res["doan"]:
        items.append((nguon, _cb(CANH_BAO, "Hóa đơn ghép theo phỏng đoán", "Sheet PETROLIMEX", "Đã tính vào khóa app đoán",
                                 "Tên GV, mã khóa hoặc xe ghi khác phân công. Xem từng dòng và sửa ở tab ĐIỀN FILE - CẢNH "
                                 "BÁO."), None, f"dòng {h['dong']}", h["so_luong"]))
