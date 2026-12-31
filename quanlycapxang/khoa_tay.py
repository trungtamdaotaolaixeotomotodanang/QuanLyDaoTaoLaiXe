"""Khóa thêm tay gặp khóa chính thức: khi app quản lý giáo viên đã có khóa đó
(cùng mã khóa hoặc cùng lớp) thì thông tin chính thức GHI ĐÈ khóa thêm tay
(ngày, giáo viên, xe, số học viên). Phiếu đã cấp + định mức/điều chỉnh lít đã
sửa tay được chuyển sang mã khóa chính thức, không mất.

ghi_de() chỉ được gọi từ main.py/tab KHÓA HỌC (ở luồng giao diện), KHÔNG tự
chạy trong CapXangModel.reload(). Kết quả chỉ phụ thuộc dữ liệu (không lấy giờ
máy) để 2 máy cùng ghi đè 1 khóa ra nội dung giống nhau, git gộp được."""
import attach_files
import cap_xang_store
import dinh_muc_override_store
import khoa_hoc_store
import phan_cong
import tong_hop_petrolimex as th

MA_TAM = "TAM-"  # chưa biết mã khóa: dùng tạm "TAM-<lớp>"


def lop_key(lop):
    """'NHCEK1526,C-CE' / 'nhcek1526' -> 'NHCEK1526'."""
    return th._norm_lop(lop).split(",")[0]


def _cac_ma(ma_khoa):
    """'48002K262066&K262067' -> {'K262066', 'K262067'}."""
    out = set()
    for m in "".join(str(ma_khoa or "").upper().split()).split("&"):
        out.add(m[5:] if m.startswith("48002") else m)
    return out - {""}


def khoa_trung(course, courses):
    """Khóa trong `courses` là cùng 1 khóa với `course` (trùng mã trước, rồi
    tới trùng lớp) - None nếu không có."""
    ma, lop = _cac_ma(course.get("ma_khoa")), lop_key(course.get("lop", ""))
    return (next((c for c in courses if ma & _cac_ma(c.get("ma_khoa"))), None)
            or next((c for c in courses if lop and lop_key(c.get("lop", "")) == lop), None))


def _theo_gv_xe(course):
    """-> {(gv, xe chuẩn hóa): {"ten", "hv", "ca"}}."""
    out = {}
    for g in course.get("groups", []):
        k = (attach_files.normalize_name(g.get("giao_vien", "")), attach_files.normalize_plate(g.get("xe", "")))
        d = out.setdefault(k, {"ten": f"{g.get('giao_vien', '')} - {g.get('xe', '')}", "hv": 0, "ca": []})
        d["hv"] += g.get("so_hoc_vien", 0) or 0
        d["ca"].append(g.get("ca", "") or "")
    return out


def khac_nhau(cu, moi):
    """-> list câu: khóa chính thức `moi` khác khóa thêm tay `cu` ở đâu."""
    out = []
    if cu["ma_khoa"] != moi["ma_khoa"]:
        out.append(f"Mã khóa: {'chưa có' if cu['ma_khoa'].startswith(MA_TAM) else cu['ma_khoa']} → {moi['ma_khoa']}")
    if cu.get("lop", "") != moi.get("lop", ""):
        out.append(f"Lớp: {cu.get('lop', '')} → {moi.get('lop', '')}")
    for key, ten in (("tu_ngay", "Từ ngày"), ("den_ngay", "Đến ngày")):
        if cu.get(key, "") != moi.get(key, ""):
            out.append(f"{ten}: {cu.get(key) or 'trống'} → {moi.get(key) or 'trống'}")
    a, b = _theo_gv_xe(cu), _theo_gv_xe(moi)
    for k, d in a.items():
        if k not in b:
            out.append(f"Bỏ {d['ten']} ({d['hv']} HV): không có trong phân công chính thức")
        elif d["hv"] != b[k]["hv"]:
            out.append(f"Số HV của {d['ten']}: {d['hv']} → {b[k]['hv']}")
    out += [f"Thêm {d['ten']} ({d['hv']} HV)" for k, d in b.items() if k not in a]
    return out


def doi_ma(ma_cu, moi, giu=()):
    """Chuyển phiếu + định mức/điều chỉnh sửa tay từ mã `ma_cu` sang khóa `moi`.
    Số HV sửa tay thì bỏ (lấy số chính thức), trừ các dòng `giu` (dạy cả lớp)
    được mang sang nguyên. -> các phiếu đã chuyển."""
    nhom = _theo_gv_xe(moi)

    giu = {phan_cong.khoa_dong(g)[:2] for g in giu}

    def dich(muc, xe, gv, ca):
        if phan_cong.khoa_dong({"giao_vien": gv, "xe": xe})[:2] in giu:
            return xe, gv, ca
        if muc == "so_hoc_vien":
            return None
        cac_ca = nhom.get((attach_files.normalize_name(gv), attach_files.normalize_plate(xe)), {}).get("ca", [])
        if not ca or not cac_ca or ca.strip().upper() in [c.strip().upper() for c in cac_ca]:
            return xe, gv, ca
        # Tên ca bên kia ghi khác: định mức/HV dùng chung mọi ca của GV; +/- lít
        # chỉ gắn vào 1 ca (khỏi cộng 2 lần).
        return xe, gv, "" if muc == "overrides" else cac_ca[0]

    phieu = cap_xang_store.doi_khoa(ma_cu, moi["ma_khoa"], moi.get("lop", ""))
    dinh_muc_override_store.chuyen(ma_cu, moi["ma_khoa"], dich)
    return phieu


def ghi_de(model):
    """Ghi đè mọi khóa thêm tay đã có bản chính thức. -> (các mục nhật ký vừa
    ghi, có đổi dữ liệu không). Đổi rồi thì nơi gọi phải model.reload()."""
    chinh_thuc = [c for c in model.courses if not c.get("them_tay")]
    data = khoa_hoc_store.load()
    moi_ghi, con_lai, doi = [], [], False
    for c in data["courses"]:
        off = khoa_trung(c, chinh_thuc)
        if off is None:
            con_lai.append(c)
            continue
        cu = model.voi_so_hv_sua_tay(c)
        # Thầy thêm để dạy cả lớp không có trong phân công chính thức: mang sang.
        ca_lop = [g for g in cu["groups"] if g.get("day_ca_lop")]
        cu["groups"] = [g for g in cu["groups"] if not g.get("day_ca_lop")]
        phieu = doi_ma(c["ma_khoa"], off, ca_lop)
        co_gv = {k[0] for k in _theo_gv_xe(off)} | {phan_cong.khoa_dong(g)[0] for g in ca_lop}
        if ca_lop:
            them = data["phan_cong"].setdefault(off["ma_khoa"], {}).setdefault("them", [])
            co = {phan_cong.khoa_dong(t) for t in them}
            them += [g for g in ca_lop if phan_cong.khoa_dong(g) not in co]
        lech = {}
        for p in phieu:
            if attach_files.normalize_name(p.get("giao_vien", "")) not in co_gv:
                lech.setdefault(p.get("giao_vien", ""), []).append(p.get("so_luong") or 0)
        moi_ghi.append({
            "id": f"{c['ma_khoa']}>{off['ma_khoa']}@{c.get('updated_at', '')}",
            "ma_cu": c["ma_khoa"], "ma_moi": off["ma_khoa"], "lop": off.get("lop", ""),
            "luc": model.generated_at,
            "so_phieu": len(phieu), "so_lit": sum(p.get("so_luong") or 0 for p in phieu),
            "khac": khac_nhau(cu, off) + [f"Giữ {phan_cong.ten_dong(g)}: thêm tay, dạy cả lớp" for g in ca_lop],
            "phieu_lech": [f"{gv}: {len(ls)} phiếu, {sum(ls):g} lít" for gv, ls in sorted(lech.items())],
        })
    if moi_ghi:
        doi = True
        khoa_hoc_store.save({**data, "courses": con_lai, "da_ghi_de": data["da_ghi_de"] + moi_ghi})
    # Phiếu/định mức máy khác nhập theo mã cũ mà gửi về sau lúc đã ghi đè.
    dang_co = {c["ma_khoa"] for c in con_lai} | {c["ma_khoa"] for c in chinh_thuc}
    theo_ma = {c["ma_khoa"]: c for c in chinh_thuc}
    for d in data["da_ghi_de"]:
        if d["ma_cu"] not in dang_co and d["ma_moi"] in theo_ma and co_du_lieu(d["ma_cu"]):
            doi_ma(d["ma_cu"], theo_ma[d["ma_moi"]])
            doi = True
    return moi_ghi, doi


def co_du_lieu(ma_khoa):
    return bool(phieu_cua(ma_khoa)) or dinh_muc_override_store.co_ma(ma_khoa)


def phieu_cua(ma_khoa):
    return [p for p in cap_xang_store.load()["records"] if p.get("ma_khoa") == ma_khoa]


def ma_moi_cua(ma_khoa):
    """Mã chính thức đã thay cho mã khóa thêm tay này (None nếu không có)."""
    return next((d["ma_moi"] for d in reversed(khoa_hoc_store.load()["da_ghi_de"]) if d["ma_cu"] == ma_khoa), None)
