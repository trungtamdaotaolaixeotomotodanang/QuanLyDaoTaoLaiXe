"""Tab con PETROLIMEX của tab ĐIỀN FILE: từng hóa đơn đổ tại cây xăng, điền 3
cột cuối của sheet - GV quản lý / Khóa / Số phiếu (xem so_cap_xang_logic.py).
"Thêm hóa đơn mới từ file bảng kê..." nối hóa đơn chưa có vào cuối sheet."""
from PySide6.QtWidgets import QFileDialog, QMessageBox, QPushButton

import cap_xang_store
import dien_du_lieu_logic as dl
import so_cap_xang as so
import so_cap_xang_logic as lg
import tong_hop_petrolimex as th
import xe_rieng
from dien_file_grid import DienFileGrid, fmt_so
from excel_filter import num_sort_key

_MUC_FILE = {lg.MUC_TU_DIEN: "tu_dien", lg.MUC_THIEU: "thieu", lg.MUC_CANH_BAO: "canh_bao", lg.MUC_LOI: "loi"}


class PetrolimexGrid(DienFileGrid):
    TIEU_DE = so.SHEET_HOA_DON
    COLUMNS = ["Dòng", "Ngày HĐ", "Số HĐ", "Hàng hóa", "Giá", "Số lượng", "Tổng tiền", "Mã tra cứu", "BSX",
               "GV quản lý", "Khóa", "Số phiếu"]
    BAM_LA_MO = ("gv", "khoa")
    EDIT = {9: "gv", 10: "khoa", 11: "so_phieu"}
    _phieu_index = lg.PhieuIndex([])  # chưa có file thì rỗng
    # False: ô GV/Khóa trống thì để trống cho người dùng tự điền (chỉ gợi ý khi
    # bấm vào ô), không tự đoán theo biển số + ngày HĐ.
    TU_DIEN = True

    def _nut_rieng(self, row):
        b = QPushButton("Thêm hóa đơn mới từ file bảng kê...")
        b.setToolTip("Chọn file bảng kê hóa đơn tải từ Petrolimex (vd BKeHDMST.xlsx) - app thêm vào cuối sheet "
                     "các hóa đơn chưa có (so theo Mã tra cứu), kèm GV/Khóa/Số phiếu nếu file đã điền.")
        b.clicked.connect(lambda: self.them_hoa_don())
        row.addWidget(b)

    def _doc_file(self, path):
        self._phieu_index = lg.PhieuIndex(cap_xang_store.load()["records"])
        rows = []
        for h in self._doc_hoa_don(path):
            cands = [] if h["ngay_sai"] else dl.candidates_for_row(self.model, lg.as_datetime(h["ngay"]), h["bsx"])
            v = {k: h[k].strip() for k in ("gv", "khoa", "so_phieu")}
            rows.append({"dong": h["dong"], "h": h, "cands": cands, "orig": v, "final": dict(v), "auto": {}})
        return rows

    def _doc_hoa_don(self, path):
        return th.load_petrolimex(path)

    def _dong_ngoai(self):
        """Hóa đơn ở file khác, chỉ để đối chiếu số phiếu trùng."""
        return []

    def lit_cua(self, r):
        return r["h"]["so_luong"]

    def _khoa_dong(self, r):
        h = r["h"]
        return (h["ma_tc"], h["so_hd"], h["ngay"], h["bsx"], h["so_luong"])

    def _kiem_tra_dong(self, r):
        h, f = r["h"], r["final"]
        sua_ten = self._sua_ten_gv(r)
        chk = dl.check_row(self._matcher, lg.as_datetime(h["ngay"]), h["bsx"], f["gv"], f["khoa"], r["cands"])
        if not self.TU_DIEN:
            doan = [k for k in ("gv", "khoa") if chk[k + "_auto"]]
            for k in doan:
                chk[k], chk[k + "_auto"] = f[k], False
            if doan:
                chk["notes"] = [n for n in chk["notes"] if not n.startswith("App tự điền")]
                if chk["muc"] == lg.MUC_TU_DIEN:
                    chk["muc"] = lg.MUC_OK
                ten = {"gv": "GV", "khoa": "Khóa"}
                chk["notes"].append(f"Chưa điền {', '.join(ten[k] for k in doan)} - bấm vào ô để chọn trong gợi ý.")
        for k in ("gv", "khoa"):
            if chk[k + "_auto"]:
                r["auto"][k] = chk[k]
            f[k] = chk[k]
        muc = {}
        for k in ("gv", "khoa"):
            if not f[k]:
                if k == "khoa" and lg.khoa_trong_duoc(h["bsx"], r["cands"]):
                    continue
                muc[k] = lg.MUC_THIEU
            elif k in chk["bad"]:
                muc[k] = lg.MUC_LOI if chk["muc"] == lg.MUC_LOI else lg.MUC_CANH_BAO
        r["chk_sua"] = chk["sua"]
        r["chk_muc"], r["chk_dong"], r["chk_notes"] = muc, chk["muc"], [*sua_ten, *chk["notes"]]
        if h["ngay_sai"]:
            r["chk_dong"] = lg.MUC_LOI
            r["chk_notes"] = [f"Ô Ngày HĐ ghi sai ({h['ngay']:%d/%m/%Y}) - sửa lại ngày trong Excel.", *sua_ten, *chk["notes"]]

    def _kiem_tra_cheo(self):
        data = [{"xe": r["h"]["xe"], "ngay": r["h"]["ngay"], "ngay_sai": r["h"]["ngay_sai"], "dong": r["dong"],
                 "khoa": r["final"]["khoa"], "so_phieu": r["final"]["so_phieu"]} for r in self._rows] + self._dong_ngoai()
        for r, sp in zip(self._rows, lg.check_so_phieu_all(data, self._phieu_index)):
            r["cheo_muc"], r["cheo_notes"] = {"so_phieu": sp["muc"]}, [sp["note"]]
        self._used = lg.used_so_phieu(data)

    def _o_hien(self, r):
        h, f = r["h"], r["final"]
        return [
            (str(h["dong"]), h["dong"], True), (f"{h['ngay']:%d/%m/%Y}", h["ngay"].toordinal(), False),
            (h["so_hd"], None, False), (h["mat_hang"], None, False), (fmt_so(h["gia"]), h["gia"], True),
            (fmt_so(h["so_luong"]), h["so_luong"], True), (fmt_so(h["tong_tien"]), h["tong_tien"], True),
            (h["ma_tc"], None, False), (h["bsx"], None, False), (f["gv"], None, False), (f["khoa"], None, False),
            (f["so_phieu"], num_sort_key(f["so_phieu"]), False),
        ]

    def _goi_y_dong(self, r, key):
        ten = xe_rieng.ten_cua(r["h"]["bsx"])
        if ten and key != "so_phieu":
            return [(ten, f"{ten}  (xe riêng, không thuộc khóa nào)", True)] if key == "gv" else []
        if key == "gv":
            # Xanh, xếp trên: GV đang dạy xe này đúng ngày hóa đơn, rồi GV được
            # phân công xe này ở khóa khác (gần ngày hóa đơn trước).
            out = [(v, nhan, True) for v, nhan in lg.gv_choices(r["cands"])]
            co = {th._name_key(x[0]) for x in out}
            h = r["h"]
            for gv, lop, tu, den in dl.gv_cua_xe(self.model, h["bsx"], None if h["ngay_sai"] else lg.as_datetime(h["ngay"])):
                if th._name_key(gv) not in co:
                    co.add(th._name_key(gv))
                    out.append((gv, f"{gv}  (xe này ở {lop}, {tu} - {den})", True))
            return out
        if key == "khoa":
            return [(v, nhan, True) for v, nhan in lg.khoa_choices(r["cands"], r["final"]["gv"])]
        h = r["h"]
        return self._phieu_index.choices(h["xe"], None if h["ngay_sai"] else h["ngay"], self._used.get(h["xe"], set()))

    def _ghi_file(self, _doi):
        # Ghi cả màu + Ghi chú (app) của mọi dòng: dòng không đổi cũng có thể
        # vừa hết/thành cảnh báo.
        n, bak = so.ghi_petrolimex(self._path, {
            r["dong"]: {**r["final"], "note": r["note"], "muc": {k: _MUC_FILE.get(m, "ok") for k, m in r["muc"].items()}}
            for r in self._rows})
        return f"Đã ghi sheet PETROLIMEX ({n} dòng đổi giá trị).", bak

    def nhan_dao_tao(self, sua, them, ghi_chu=""):
        """Từ tab ĐÀO TẠO: sửa hóa đơn đã có + thêm hóa đơn chưa có (so.dua_dao_tao)."""
        if self._path is None:
            QMessageBox.warning(self, "Chưa đưa được", "File tổng hợp chưa dùng được - xem lý do ở đầu tab ĐIỀN FILE.")
            return
        if self.co_sua_tay():
            QMessageBox.information(self, "Còn ô chưa ghi", "Sheet PETROLIMEX còn ô chưa ghi - bấm Ghi vào file trước, rồi "
                                                            "đưa dữ liệu từ tab ĐÀO TẠO sang.")
            return
        if not self.hoi("Đưa dữ liệu ĐÀO TẠO sang file tổng hợp",
                        f"Sheet PETROLIMEX của file tổng hợp sẽ:\n- sửa {len(sua)} hóa đơn đã có\n- thêm {len(them)} hóa đơn "
                        "chưa có" + ghi_chu + self.cau_ghi_vao()):
            return
        try:
            n, m, bak = so.dua_dao_tao(so.file_dang_dung(), sua, them)
        except (so.SoCapXangError, OSError) as e:
            QMessageBox.warning(self, "Không ghi được", str(e))
            return
        self._lan_dau = bool(m)
        self.xong(f"Đã sửa {n} và thêm {m} hóa đơn ở sheet PETROLIMEX.\n\nBảng TONGHOP trong app đã tính theo số mới; muốn "
                  "có trong file Excel thì vào ĐIỀN FILE - TONGHOP bấm nút tạo sheet.", bak)

    def them_hoa_don(self, path=""):
        if self._path is None:
            if path:
                QMessageBox.warning(self, "Chưa thêm được", "File tổng hợp chưa dùng được - xem lý do ở đầu tab ĐIỀN FILE.")
            return
        if self.co_sua_tay():
            QMessageBox.information(self, "Còn ô chưa ghi", "Bấm Ghi vào file trước, rồi thêm hóa đơn mới.")
            return
        if not path:
            path, _ = QFileDialog.getOpenFileName(self, "Chọn file bảng kê hóa đơn Petrolimex", str(self._path.parent),
                                                  "Excel Files (*.xlsx *.xlsm)")
        if not path:
            return
        try:
            hoa_don = so.doc_bang_ke(path)
            da_co = so.ma_tra_cuu_da_co(self._path)
        except Exception as e:  # file người dùng chọn - hỏng kiểu gì cũng chỉ báo
            QMessageBox.warning(self, "Không đọc được", str(e))
            return
        tat_ca = len(hoa_don)
        hoa_don = [h for h in hoa_don if not lg.la_sh(h.get("khoa"))]
        n_sh = tat_ca - len(hoa_don)
        cau_sh = f"\n\nKhông đưa vào {n_sh} hóa đơn xe sát hạch (SH)." if n_sh else ""
        moi = [h for h in hoa_don if (("ma", str(h.get("ma_tc") or "").strip().upper()) if h.get("ma_tc")
                                      else ("hd", str(h.get("so_hd") or "").strip())) not in da_co]
        if not moi:
            QMessageBox.information(self, "Không có hóa đơn mới",
                                    f"Cả {len(hoa_don)} hóa đơn trong file đã có trong sheet PETROLIMEX." + cau_sh)
            return
        ds = [h["ngay"] for h in moi]
        if not self.hoi("Thêm hóa đơn", f"File có {tat_ca} hóa đơn, {len(moi)} hóa đơn CHƯA có trong sổ "
                                        f"(từ {min(ds):%d/%m/%Y} đến {max(ds):%d/%m/%Y}).\n\nThêm vào cuối sheet "
                                        "PETROLIMEX? GV/Khóa/Số phiếu đã điền trong file được đưa vào theo; ô còn "
                                        "trống app điền tiếp nếu đoán chắc - kiểm tra rồi bấm Ghi vào file." + cau_sh + self.cau_ghi_vao()):
            return
        try:
            n, bo, bak = so.them_hoa_don(self._path, hoa_don)
        except (so.SoCapXangError, OSError) as e:
            QMessageBox.warning(self, "Không ghi được", str(e))
            return
        self._lan_dau = True
        self.xong(f"Đã thêm {n} hóa đơn mới vào cuối sheet PETROLIMEX (bỏ qua {bo} hóa đơn đã có).{cau_sh}", bak)
