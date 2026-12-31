"""Logic tab ĐIỀN FILE - điền + kiểm tra 3 cột người dùng phải tự tra ở
sheet PETROLIMEX: GV quản lý, Khóa, Số phiếu.

Thứ tự điền (đo trên ~1.900 dòng người dùng đã tự điền của sổ thật):
1. GV quản lý: theo biển số + ngày HĐ (khóa nào đang học, xe đó của GV nào)
   - đoán chắc ~78% dòng, đúng ~98%; còn lại hiện danh sách GV để chọn.
2. Khóa: chỉ tự điền khi biển số + ngày (+ GV) ra đúng 1 khóa - 1 xe hay dạy
   2 khóa chồng thời gian nên phần lớn phải chọn; danh sách gợi ý xếp khóa
   bắt đầu sớm hơn lên trước (xăng cấp cho khóa cũ thường đổ trước).
3. Số phiếu: KHÔNG đoán được (giáo viên không xé phiếu theo thứ tự) - người
   dùng gõ theo tờ phiếu đi kèm hóa đơn; app gợi ý phiếu trong app của xe
   này chưa ghi vào hóa đơn nào, và kiểm tra (xem check_so_phieu_all).
Phần GV/Khóa dùng lại dien_du_lieu_logic.check_row (cùng cách đối chiếu với
tab con TONGHOP)."""
import re
from collections import defaultdict
from datetime import datetime

import attach_files
import dien_du_lieu_logic as dl
import tong_hop_petrolimex as th
import xe_rieng

MUC_OK, MUC_TU_DIEN, MUC_THIEU, MUC_CANH_BAO, MUC_LOI = (
    dl.MUC_OK, dl.MUC_TU_DIEN, dl.MUC_THIEU, dl.MUC_CANH_BAO, dl.MUC_LOI)
RANK = {MUC_OK: 0, MUC_TU_DIEN: 1, MUC_THIEU: 2, MUC_CANH_BAO: 3, MUC_LOI: 4}
TEN_MUC = {MUC_OK: "Đúng", MUC_TU_DIEN: "App điền", MUC_THIEU: "Còn thiếu",
           MUC_CANH_BAO: "Cần xem lại", MUC_LOI: "Sai"}


def worst(*mucs):
    return max(mucs, key=lambda m: RANK[m])


KHOA_SH = "SH"


def la_sh(khoa):
    """Khóa ghi "SH"/"sát hạch": xe sát hạch do bên khác quản lý - không có
    khóa, không kiểm tra, không đưa vào file tổng hợp."""
    return th._norm_lop(khoa) in ("SH", "SÁTHẠCH")


def khoa_trong_duoc(bien_so, cands):
    """Để trống Khóa là đúng: xe riêng, hoặc xe dạy nội bộ không thuộc khóa nào
    vào ngày đó (tab NGOẠI LỆ)."""
    return bool(xe_rieng.ten_cua(bien_so)) or (not cands and xe_rieng.la_noi_bo(bien_so))


def as_datetime(d):
    return datetime.combine(d, datetime.min.time()) if d else None


def tach_so_phieu(text):
    """'21,22, 23' -> ['21', '22', '23']; '' -> []. Giữ nguyên mẩu không
    phải số (để báo sai)."""
    return [t for t in re.split(r"[,;/+&\s]+|(?<=\d)-(?=\d)", str(text or "").strip()) if t]


def mo_rong_so_phieu(text):
    """Ô "Số phiếu" của khung thêm nhanh: '21-25, 30' -> ['21',...,'25','30'].
    ValueError (kèm lý do) nếu gõ sai."""
    out = []
    for mau in re.split(r"[,;\s]+", re.sub(r"\s*-\s*", "-", str(text or "").strip())):
        if not mau:
            continue
        m = re.fullmatch(r"(\d+)(?:-(\d+))?", mau)
        if not m:
            raise ValueError(f"Số phiếu \"{mau}\" không đúng - gõ như 21-25 hoặc 21, 22, 30.")
        tu, den = int(m.group(1)), int(m.group(2) or m.group(1))
        if den < tu or den - tu >= 200:
            raise ValueError(f"Khoảng số phiếu \"{mau}\" không hợp lý.")
        out += [str(n) for n in range(tu, den + 1)]
    return out


def sort_candidates(cands):
    """Gợi ý (GV, khóa) theo biển số + ngày: khóa bắt đầu sớm hơn trước."""
    def key(c):
        try:
            return datetime.strptime(c.get("tu_ngay", ""), "%d/%m/%Y")
        except ValueError:
            return datetime.max
    return sorted(cands, key=key)


def gv_choices(cands):
    """-> [(giá trị, nhãn)] GV có thể của dòng."""
    out = {}
    for c in sort_candidates(cands):
        out.setdefault(c["giao_vien"], []).append(c["khoa_lop"])
    return [(gv, f"{gv}  ({', '.join(dict.fromkeys(ks))})") for gv, ks in out.items()]


def khoa_choices(cands, gv):
    """-> [(giá trị, nhãn)] khóa có thể của dòng (lọc theo GV nếu đã nhập)."""
    gvn = th._name_key(gv)
    loc = [c for c in cands if gvn and th._name_key(c["giao_vien"]) == gvn] or cands
    out = []
    for c in sort_candidates(loc):
        if any(v == c["khoa_lop"] for v, _ in out):
            continue
        out.append((c["khoa_lop"], f"{c['khoa_lop']}  ({c['tu_ngay']} - {c['den_ngay']}) - {c['giao_vien']}"))
    return out


class PhieuIndex:
    """Phiếu trong app có ghi số phiếu, tra theo (xe, số phiếu)."""

    def __init__(self, records):
        self.by_xe = defaultdict(list)
        for p in records:
            for so in tach_so_phieu(p.get("so_phieu")):
                if so.isdigit():
                    xe = attach_files.normalize_plate(xe_rieng.xe_cua_phieu(p))
                    self.by_xe[xe].append((so, p))

    def find(self, xe, so):
        return [p for s, p in self.by_xe.get(xe, []) if s == so]

    def choices(self, xe, ngay, used):
        """-> [(số phiếu, nhãn)] phiếu của xe cấp không sau ngày HĐ, chưa
        dùng ở hóa đơn nào (used: tập số phiếu đã dùng của xe đó)."""
        out = []
        for so, p in sorted(self.by_xe.get(xe, []),
                            key=lambda sp: (th._to_date(sp[1].get("ngay_cap")) or datetime.min.date(),
                                            int(sp[0]))):
            d = th._to_date(p.get("ngay_cap"))
            if so in used or (ngay and d and d > ngay):
                continue
            out.append((so, f"{so}  (cấp {p.get('ngay_cap', '')}, {p.get('lop', '')}, "
                            f"{p.get('so_luong_text') or p.get('so_luong') or ''} lít)"))
        return out


def check_so_phieu_all(rows, phieu_index):
    """rows: list dict {"xe", "ngay", "ngay_sai", "khoa", "so_phieu", "dong"}
    -> list {"muc", "note"} cùng thứ tự.
    - trống: còn thiếu (gõ số trên tờ phiếu);
    - không phải số: sai;
    - cùng xe + cùng khóa mà 1 số phiếu ghi ở nhiều hóa đơn: cần xem lại
      (khác khóa thì bình thường - mỗi quyển phiếu đánh số lại từ đầu);
    - phiếu có trong app nhưng khác khóa / cấp sau ngày HĐ: cần xem lại."""
    dung = defaultdict(list)  # (xe, khóa, số) -> [dòng]
    for r in rows:
        for so in tach_so_phieu(r["so_phieu"]):
            dung[(r["xe"], th._norm_lop(r["khoa"]), so)].append(r["dong"])
    out = []
    for r in rows:
        so_list = tach_so_phieu(r["so_phieu"])
        if not so_list:
            out.append({"muc": MUC_THIEU, "note": "Chưa có Số phiếu - gõ số ghi trên tờ phiếu đi kèm hóa đơn."})
            continue
        muc, notes = MUC_OK, []
        sai = [s for s in so_list if not s.isdigit()]
        if sai:
            muc = MUC_LOI
            notes.append(f"Số phiếu '{', '.join(sai)}' không phải số (gõ nhầm ô?).")
        for so in so_list:
            if not so.isdigit():
                continue
            khac = [d for d in dung[(r["xe"], th._norm_lop(r["khoa"]), so)] if d != r["dong"]]
            if khac:
                muc = worst(muc, MUC_CANH_BAO)
                notes.append(f"Phiếu số {so} của xe này, khóa {r['khoa'] or '(trống)'} đã ghi ở dòng "
                             + ", ".join(map(str, khac)) + ".")
            ps = phieu_index.find(r["xe"], so)
            if ps:
                lops = {th._norm_lop(p.get("lop", "")) for p in ps}
                if r["khoa"] and th._norm_lop(r["khoa"]) not in lops:
                    muc = worst(muc, MUC_CANH_BAO)
                    notes.append(f"Phiếu số {so} trong app cấp cho khóa "
                                 + ", ".join(sorted(p.get("lop", "") for p in ps)) + ".")
                ngay = None if r.get("ngay_sai") else r["ngay"]
                sau = [p for p in ps if ngay and (th._to_date(p.get("ngay_cap")) or ngay) > ngay]
                if sau and len(sau) == len(ps):
                    muc = worst(muc, MUC_CANH_BAO)
                    notes.append(f"Phiếu số {so} cấp ngày {sau[0].get('ngay_cap')} - SAU ngày hóa đơn.")
        out.append({"muc": muc, "note": " ".join(notes)})
    return out


def used_so_phieu(rows):
    """xe -> tập số phiếu đã ghi ở hóa đơn."""
    out = defaultdict(set)
    for r in rows:
        out[r["xe"]].update(s for s in tach_so_phieu(r["so_phieu"]) if s.isdigit())
    return out
