"""Thêm/sửa/xóa dòng giáo viên + xe của 1 khóa ngay trong app cấp xăng (bảng
chi tiết tab KHÓA HỌC) - vd thêm 1 giáo viên + 1 xe dạy CẢ LỚP.

- Khóa từ app quản lý giáo viên: docs/cap_xang_data.json bị ghi đè mỗi lần xuất
  nên KHÔNG sửa file đó; phần sửa lưu ở khoa_hoc_store "phan_cong"[mã khóa] =
  {"them": [nhóm], "sua": [{"goc": dòng, "moi": dòng}], "xoa": [dòng]} (dòng =
  giao_vien, xe, ca), CapXangModel.reload() áp lên bằng ap_dung().
- Khóa thêm tay: sửa thẳng nhóm của khóa đó trong khoa_hoc_store "courses".

Nhóm có "day_ca_lop" = True: số HV tự bằng tổng HV của các dòng thường, và
KHÔNG cộng vào số HV của khóa (vẫn là những học viên đó) - xem so_hv_lop()."""
import attach_files
import dinh_muc_override_store
import khoa_hoc_store

COT = ("giao_vien", "xe", "ca")


def khoa_dong(g):
    return (attach_files.normalize_name(g.get("giao_vien", "")), attach_files.normalize_plate(g.get("xe", "")),
            (g.get("ca") or "").strip().upper())


def dong(g):
    return {c: g.get(c, "") or "" for c in COT}


def ten_dong(g):
    return f"{g.get('giao_vien', '')} - {g.get('xe', '')}" + (f" ({g['ca']})" if g.get("ca") else "")


def so_hv_lop(groups):
    """Số học viên của khóa, không đếm lại ở các dòng dạy cả lớp."""
    return sum(g.get("so_hoc_vien", 0) or 0 for g in groups if not g.get("day_ca_lop"))


def ap_dung(groups, pc):
    """-> (các nhóm sau khi sửa, các mục để xem/bỏ thay đổi). Mục có "loi" là
    thay đổi đang KHÔNG áp dụng được vì phân công gốc đã khác đi."""
    xoa = {khoa_dong(d) for d in pc.get("xoa", [])}
    sua = {khoa_dong(s["goc"]): s for s in pc.get("sua", [])}
    goc = {khoa_dong(g) for g in groups}
    dung = {k for k in goc if k not in xoa and k not in sua}
    out, loi = [], set()
    for g in groups:
        k = khoa_dong(g)
        if k in xoa:
            continue
        s = sua.get(k)
        if s and khoa_dong(s["moi"]) not in dung:
            g = {**g, **dong(s["moi"]), "goc_phan_cong": dong(s["goc"])}
        elif s:
            loi.add(k)
        dung.add(khoa_dong(g))
        out.append(g)
    muc = [{"loai": "xoa", "dong": d, "loi": "" if khoa_dong(d) in goc else "bên quản lý giáo viên cũng không còn dòng này"}
           for d in pc.get("xoa", [])]
    for k, s in sua.items():
        if k not in goc and khoa_dong(s["moi"]) in goc:
            continue  # bên quản lý giáo viên đã sửa giống vậy - xong, không cần báo
        muc.append({"loai": "sua", "dong": s["goc"], "moi": s["moi"],
                    "loi": "bên quản lý giáo viên không còn dòng gốc" if k not in goc
                    else "dòng mới trùng với phân công chính thức" if k in loi else ""})
    for t in pc.get("them", []):
        if khoa_dong(t) in dung:
            muc.append({"loai": "them", "dong": t, "loi": "bên quản lý giáo viên đã có đúng giáo viên + xe + ca này"})
            continue
        dung.add(khoa_dong(t))
        out.append({**t, "them_dong": True})
    return out, muc


def _doi_so_sua_tay(course, g, moi):
    """Định mức/số HV/điều chỉnh đã sửa tay đi theo dòng: chuyển từ dòng `g`
    sang `moi` (None = bỏ luôn)."""
    k = khoa_dong(g)
    if moi is not None and khoa_dong(moi) == k and dong(moi) == dong(g):
        return
    # Mục chung (không ghi ca) còn dùng cho dòng khác cùng GV + xe thì để yên.
    chung = any(o is not g and khoa_dong(o)[:2] == k[:2] for o in course["groups"])

    def dich(_muc, xe, gv, ca):
        kk = khoa_dong({"giao_vien": gv, "xe": xe, "ca": ca})
        if kk[:2] != k[:2] or not (kk[2] == k[2] or (not kk[2] and not chung)):
            return xe, gv, ca
        return (moi["xe"], moi["giao_vien"], moi["ca"] if ca else "") if moi is not None else None

    if dinh_muc_override_store.co_ma(course["ma_khoa"]):
        dinh_muc_override_store.chuyen(course["ma_khoa"], course["ma_khoa"], dich)


def _luu(course, sua_tay, sua_goc):
    """Mở kho, sửa rồi lưu: sua_tay(khóa) cho khóa thêm tay, sua_goc(pc) cho
    khóa từ app quản lý giáo viên."""
    data = khoa_hoc_store.load()
    ma = course["ma_khoa"]
    if course.get("them_tay"):
        sua_tay(next(c for c in data["courses"] if c["ma_khoa"] == ma)["groups"])
    else:
        pc = data["phan_cong"].setdefault(ma, {})
        for muc in ("them", "sua", "xoa"):
            pc.setdefault(muc, [])
        sua_goc(pc)
        if not any(pc.values()):
            del data["phan_cong"][ma]
    khoa_hoc_store.save(data)


def _bo(ds, k, lay=lambda d: d):
    ds[:] = [d for d in ds if khoa_dong(lay(d)) != k]


def _thay(ds, k, moi):
    for i, d in enumerate(ds):
        if khoa_dong(d) == k:
            ds[i] = moi


def them(course, moi):
    _luu(course, lambda gs: gs.append(moi), lambda pc: pc["them"].append(moi))


def sua(course, g, moi):
    """`moi` là nhóm đầy đủ. Dòng gốc của app quản lý giáo viên thì chỉ đổi GV/
    xe/ca ở đây, số HV khác gốc lưu ở dinh_muc_override_store như ô Số HV."""
    k = khoa_dong(g)

    def goc(pc):
        if g.get("them_dong"):
            _thay(pc["them"], k, moi)
            return
        ban_dau = g.get("goc_phan_cong") or dong(g)
        _bo(pc["sua"], khoa_dong(ban_dau), lambda s: s["goc"])
        if dong(moi) != ban_dau:
            pc["sua"].append({"goc": ban_dau, "moi": dong(moi)})

    _doi_so_sua_tay(course, g, moi)
    _luu(course, lambda gs: _thay(gs, k, moi), goc)


def xoa(course, g):
    k = khoa_dong(g)

    def goc(pc):
        if g.get("them_dong"):
            _bo(pc["them"], k)
            return
        ban_dau = g.get("goc_phan_cong") or dong(g)
        _bo(pc["sua"], khoa_dong(ban_dau), lambda s: s["goc"])
        pc["xoa"].append(ban_dau)

    _doi_so_sua_tay(course, g, None)
    _luu(course, lambda gs: _bo(gs, k), goc)


def bo_thay_doi(course, cac_muc):
    """Bỏ các mục (từ ap_dung) - dòng đó quay về đúng phân công gốc (cả
    số HV; định mức/điều chỉnh sửa tay thì giữ)."""
    def goc(pc):
        for m in cac_muc:
            _bo(pc[m["loai"]], khoa_dong(m["dong"]), (lambda s: s["goc"]) if m["loai"] == "sua" else lambda d: d)

    for m in cac_muc:
        if m["loai"] == "sua" and not m["loi"]:
            g = next((x for x in course["groups"] if khoa_dong(x) == khoa_dong(m["moi"])), None)
            if g is not None:
                _doi_so_sua_tay(course, g, m["dong"])
                if g.get("so_hoc_vien_sua_tay"):
                    d = m["dong"]
                    dinh_muc_override_store.clear_so_hoc_vien(course["ma_khoa"], d["xe"], d["giao_vien"], d["ca"])
    _luu(course, lambda gs: None, goc)
