import json
import sys

from PySide6.QtCore import QThread, QTimer, Signal
from PySide6.QtWidgets import (
    QApplication,
    QHBoxLayout,
    QLabel,
    QMainWindow,
    QMessageBox,
    QTabWidget,
    QVBoxLayout,
    QWidget,
)

import data_repo
import git_sync
import khoa_hoc_store
import khoa_tay
from cap_xang_model import CapXangModel
from runtime_paths import app_dir
import so_cap_xang
import ui_sizes
from style import apply_style
from khoa_tay_dialog import ThongBaoGhiDe
from tab_canh_bao import CanhBaoTab
from tab_cap_xang import CapXangTab
from tab_dao_tao import DaoTaoTab
from tab_dien_file import DienFileTab
from tab_dinh_muc_xang import DinhMucXangTab
from tab_ngoai_le import NgoaiLeTab
from tab_khoa_hoc import KhoaHocTab
from tab_petrolimex import PetrolimexTab
from tab_qua_trinh_cap_xang import QuaTrinhCapXangTab
from tab_tong_hop_cap_xang import TongHopCapXangTab

APP_DIR = app_dir()
REPO_ROOT = APP_DIR.parent
CAP_XANG_DATA_JSON = REPO_ROOT / "docs" / "cap_xang_data.json"

# Không còn nút bấm tay - cứ 10 phút tự kiểm tra GitHub có gì mới 1 lần (xem
# MainWindow._queue_sync), cộng với lúc mở app (QTimer.singleShot(0, ...)).
_SYNC_INTERVAL_MS = 10 * 60 * 1000
# Đẩy lên thất bại (mất mạng...) -> tự thử lại sau từng ấy (và mỗi lượt sync
# định kỳ cũng thử lại), không đợi tới lần thêm/sửa phiếu kế tiếp.
_PUSH_RETRY_MS = 2 * 60 * 1000


class _SyncWorker(QThread):
    """Chạy git_sync.sync_from_remote() ở thread riêng để không treo UI -
    xem MainWindow._queue_sync."""

    # (ok, message, changed) - changed: nội dung file dữ liệu có đổi không
    # (git_sync.data_signature trước/sau) - chỉ khi đổi mới vẽ lại các tab.
    finished_result = Signal(bool, str, bool)

    def run(self):
        before = git_sync.data_signature()
        try:
            ok, message = git_sync.sync_from_remote()
        except Exception as exc:
            ok, message = False, str(exc)
        self.finished_result.emit(ok, message, git_sync.data_signature() != before)


class _PushWorker(QThread):
    """Chạy git_sync.push_shared_data() ở thread riêng - xem
    MainWindow._queue_push."""

    finished_result = Signal(bool, str, bool)  # như _SyncWorker

    def run(self):
        # push_shared_data kéo về + gộp trước khi đẩy - dữ liệu máy khác có
        # thể về theo luôn, nên cũng báo changed như _SyncWorker.
        before = git_sync.data_signature()
        try:
            ok, message = git_sync.push_shared_data("Cập nhật phiếu/định mức cấp xăng")
        except Exception as exc:
            ok, message = False, str(exc)
        self.finished_result.emit(ok, message, git_sync.data_signature() != before)


class _DataRepoWorker(QThread):
    """Lấy về thư mục dữ liệu chung DuLieuGTCC (git repo RIÊNG, nằm cùng cấp
    thư mục repo app - xem data_repo.py) lúc mở app, ở thread riêng. Repo
    khác repo của app nên chạy độc lập, không cần xếp hàng với _SyncWorker/
    _PushWorker."""

    finished_result = Signal(dict)

    def __init__(self, push=False, reason="Mở phần mềm cấp xăng"):
        super().__init__()
        self.push, self.reason = push, reason

    def run(self):
        try:
            result = data_repo.sync(push=self.push, reason=self.reason)
        except Exception as exc:
            result = {"ok": False, "message": str(exc), "backups": []}
        self.finished_result.emit(result)


class MainWindow(QMainWindow):
    def __init__(self, model):
        super().__init__()
        self.setWindowTitle("Quản lý cấp xăng")
        # Máy văn phòng của khách màn hình nhỏ/cũ (vd 1024x768) - cửa sổ xin
        # kích thước cố định lớn hơn màn hình thật sẽ làm các khối phía trên
        # (box chọn giáo viên/khóa, khối Định mức...) vẫn chiếm đủ chiều cao
        # chúng cần, đẩy bảng (phần có stretch) chỉ còn hiện 1-2 dòng. Mở
        # LUÔN Ở CHẾ ĐỘ PHÓNG TO (xem main()) để luôn chiếm trọn màn hình
        # thật, bất kể độ phân giải máy khách; minimumSize chỉ còn là giới
        # hạn dưới nếu người dùng tự kéo nhỏ cửa sổ lại.
        self.setMinimumSize(1000, 600)
        self.model = model

        self.tab_dinh_muc_xang = DinhMucXangTab(model)
        self.tab_cap_xang = CapXangTab(model)
        self.tab_tong_hop_cap_xang = TongHopCapXangTab(model)
        self.tab_khoa_hoc = KhoaHocTab(model)
        self.tab_qua_trinh = QuaTrinhCapXangTab(model)
        # ĐIỀN FILE: điền thẳng 3 sheet của file sổ chính - gộp 3 tab cũ TỔNG
        # HỢP PETROLIMEX (= sheet TONGHOP), SỔ CẤP XĂNG (EXCEL), XÁC THỰC &
        # NHẬP PHIẾU. Chỉ điền file (ra bản "- đã điền"), không nhập vào app.
        self.tab_dien_file = DienFileTab(model)

        tabs = QTabWidget()
        tabs.addTab(self.tab_cap_xang, "CẤP XĂNG")
        tabs.addTab(self.tab_dinh_muc_xang, "ĐỊNH MỨC XĂNG")
        tabs.addTab(self.tab_tong_hop_cap_xang, "TỔNG HỢP CẤP XĂNG")
        tabs.addTab(self.tab_qua_trinh, "QUÁ TRÌNH CẤP XĂNG")
        tabs.addTab(self.tab_khoa_hoc, "KHÓA HỌC")
        self.tab_ngoai_le = NgoaiLeTab(model)
        tabs.addTab(self.tab_ngoai_le, "NGOẠI LỆ")
        self.tab_petrolimex = PetrolimexTab(model)  # bảng kê mới tải -> file cho sếp duyệt
        tabs.addTab(self.tab_petrolimex, "PETROLIMEX")
        self.tab_dao_tao = DaoTaoTab(model)  # kiểm tra/sửa các sheet ĐÀO TẠO - nguồn của phần tổng hợp
        tabs.addTab(self.tab_dao_tao, "ĐÀO TẠO")
        tabs.addTab(self.tab_dien_file, "ĐIỀN FILE")
        self.tab_canh_bao = CanhBaoTab(model)
        tabs.addTab(self.tab_canh_bao, "CẢNH BÁO")
        self.tabs = tabs
        self.tab_canh_bao.mo.connect(self._toi_canh_bao)
        self.tab_canh_bao.so_luong_doi.connect(lambda n: tabs.setTabText(
            tabs.indexOf(self.tab_canh_bao), f"CẢNH BÁO ({n})" if n else "CẢNH BÁO"))

        # Đồng bộ GitHub chạy tự động (xem _queue_sync/_queue_push), không có
        # nút bấm - chỉ giữ 1 dòng chữ báo nếu có sự cố (vd mất mạng khiến đẩy
        # lên thất bại) để biết mà kiểm tra.
        self.lbl_trang_thai = QLabel("")
        self.lbl_trang_thai.setStyleSheet("color: #b3261e; font-weight: 600;")
        top_row = QHBoxLayout()
        top_row.addWidget(self.lbl_trang_thai)
        top_row.addStretch()
        self.lbl_file_so = QLabel("")
        self.lbl_file_so.setStyleSheet("color: #5b6372;")
        top_row.addWidget(self.lbl_file_so)

        central = QWidget()
        central_layout = QVBoxLayout(central)
        central_layout.setContentsMargins(8, 6, 8, 8)
        central_layout.addLayout(top_row)
        central_layout.addWidget(tabs)
        self.setCentralWidget(central)

        # Hàng đợi 1 lệnh git tại 1 thời điểm (push HOẶC sync, không chạy
        # song song - 2 lệnh git cùng lúc trên cùng 1 repo không an toàn).
        # Push được ưu tiên hơn (đẩy thay đổi của máy này lên trước), sync
        # định kỳ/lúc mở app xếp sau nếu đang có push chạy - xem _run_git_queue.
        self._git_worker = None
        self._dang_cho_sync = False
        self._dang_cho_push = False
        self._loi_push = ""  # lỗi lần đẩy gần nhất ("" = ổn)
        self._loi_xung_dot = ""  # lỗi xung đột lần sync gần nhất
        self._push_retry_timer = QTimer(self)
        self._push_retry_timer.setSingleShot(True)
        self._push_retry_timer.setInterval(_PUSH_RETRY_MS)
        self._push_retry_timer.timeout.connect(self._queue_push)

        # Thêm/sửa/xóa phiếu hoặc định mức ở tab CẤP XĂNG/TỔNG HỢP CẤP XĂNG/
        # KHÓA HỌC -> tự đẩy lên GitHub NGAY (xem *.du_lieu_da_doi/
        # _queue_push).
        self.tab_cap_xang.du_lieu_da_doi.connect(self._queue_push)
        self.tab_tong_hop_cap_xang.du_lieu_da_doi.connect(self._queue_push)
        self.tab_dinh_muc_xang.du_lieu_da_doi.connect(self._queue_push)
        self.tab_khoa_hoc.du_lieu_da_doi.connect(self._on_khoa_hoc_doi)
        self.tab_khoa_hoc.khoa_tay_da_doi.connect(self._on_khoa_tay_doi)
        self.tab_ngoai_le.du_lieu_da_doi.connect(self._on_ngoai_le_doi)
        self.tab_dien_file.so_da_ghi.connect(self._on_so_da_ghi)
        self.tab_dien_file.file_da_doi.connect(self._on_doi_file_so)
        self.tab_petrolimex.da_ghi.connect(self._on_bang_ke_da_ghi)
        self.tab_petrolimex.da_sua.connect(self._ve_tab_petrolimex)
        self.tab_petrolimex.dua_vao_tong_hop.connect(self._dua_vao_tong_hop)
        self.tab_dao_tao.da_ghi.connect(self._on_dao_tao_da_ghi)
        self.tab_dao_tao.da_sua.connect(self._ve_tab_dao_tao)
        self.tab_dao_tao.dua_vao_tong_hop.connect(self._dao_tao_sang_tong_hop)
        self._ve_ten_file_so()
        self._data_push_worker = None
        self._dang_cho_data_push = False

        # Lấy dữ liệu mới nhất ngay lúc mở app (hoãn 0ms để cửa sổ hiện ra
        # trước, không chặn chờ mạng) + định kỳ 10 phút/lần sau đó.
        QTimer.singleShot(0, self._ghi_de_khoa_tay)
        QTimer.singleShot(0, self._queue_sync)
        # Lấy luôn thư mục dữ liệu chung DuLieuGTCC về (chỉ lúc mở app).
        QTimer.singleShot(0, self._pull_data_repo)
        self._sync_timer = QTimer(self)
        self._sync_timer.setInterval(_SYNC_INTERVAL_MS)
        self._sync_timer.timeout.connect(self._queue_sync)
        self._sync_timer.start()

    def _pull_data_repo(self):
        if not data_repo.is_git_repo():
            return  # máy này không có DuLieuGTCC cùng cấp thư mục phần mềm
        self._data_repo_worker = _DataRepoWorker()
        self._data_repo_worker.finished_result.connect(self._on_data_repo_done)
        self._data_repo_worker.start()

    def _on_data_repo_done(self, result):
        # Best-effort như sync định kỳ: lỗi mạng thì bỏ qua, lần mở app sau
        # (hoặc app quản lý giáo viên) tự lấy lại. Chỉ ghi lại để rê chuột xem.
        self._loi_data_repo = "" if result["ok"] else result["message"]
        self.tab_dien_file.refresh()  # có thể vừa kéo về file sổ mới
        self.tab_petrolimex.refresh()
        self.tab_dao_tao.refresh()
        self.tab_qua_trinh.refresh()

    def _toi_canh_bao(self, w):
        """Bấm đúp 1 cảnh báo ở tab CẢNH BÁO -> mở đúng tab để sửa."""
        if w["nguon"] == "Phiếu trong app":
            self.tabs.setCurrentWidget(self.tab_tong_hop_cap_xang)
            self.tab_tong_hop_cap_xang.chi_hien(w["dong"], f"{w['loai']} - {w['ghi']}")
        elif w["nguon"].startswith("File sổ"):
            self.tabs.setCurrentWidget(self.tab_dien_file)
            self.tab_dien_file.mo_canh_bao()
        elif w["nguon"] == "Bảng định mức":
            self.tabs.setCurrentWidget(self.tab_khoa_hoc if w["loai"].startswith("Số sửa tay") else self.tab_dinh_muc_xang)
        else:
            QMessageBox.information(self, w["loai"], w["giai_thich"])

    def _ve_ten_file_so(self):
        """Tên file sổ đang dùng, hiện ở góc trên mọi tab."""
        path = so_cap_xang.file_dang_dung()
        self.lbl_file_so.setText(f"File sổ: {path.name}" if path else "")
        self.lbl_file_so.setToolTip(f"{path}\nĐổi file ở tab ĐIỀN FILE." if path else "")

    def _ve_tab_petrolimex(self):
        self._ve_ten_tab(self.tab_petrolimex, "PETROLIMEX", len(self.tab_petrolimex.grid.dong_can_sua()))

    def _ve_tab_dao_tao(self):
        self._ve_ten_tab(self.tab_dao_tao, "ĐÀO TẠO", self.tab_dao_tao.grid.tong_can_sua())

    def _ve_ten_tab(self, tab, ten, sua):
        n = tab.so_dong_chua_ghi()
        ghi = ", ".join(x for x in (f"{sua} cần sửa" if sua else "", f"{n} chưa lưu" if n else "") if x)
        self.tabs.setTabText(self.tabs.indexOf(tab), f"{ten} ({ghi})" if ghi else ten)

    def _on_bang_ke_da_ghi(self):
        if so_cap_xang.trong_kho_du_lieu(self.tab_petrolimex.grid.goc):
            self._day_kho_du_lieu()

    def _on_dao_tao_da_ghi(self):
        if so_cap_xang.trong_kho_du_lieu(self.tab_dao_tao.grid.goc):
            self._day_kho_du_lieu()

    def _dao_tao_sang_tong_hop(self, sua, them, ghi_chu):
        self.tabs.setCurrentWidget(self.tab_dien_file)
        self.tab_dien_file.tabs.setCurrentWidget(self.tab_dien_file.tab_petrolimex)
        self.tab_dien_file.tab_petrolimex.nhan_dao_tao(sua, them, ghi_chu)

    def _dua_vao_tong_hop(self, path):
        self.tabs.setCurrentWidget(self.tab_dien_file)
        self.tab_dien_file.tabs.setCurrentWidget(self.tab_dien_file.tab_petrolimex)
        self.tab_dien_file.tab_petrolimex.them_hoa_don(path)

    def _on_doi_file_so(self):
        self._ve_ten_file_so()
        self.tab_petrolimex.refresh()
        self.tab_dao_tao.refresh()
        self.tab_qua_trinh.refresh()

    def closeEvent(self, event):
        if all(t.cho_bo_phan_chua_ghi() for t in (self.tab_dien_file, self.tab_petrolimex, self.tab_dao_tao)):
            super().closeEvent(event)
        else:
            event.ignore()

    def _on_so_da_ghi(self):
        """Tab ĐIỀN FILE vừa ghi file sổ - các tab đọc sổ tính lại."""
        self._ve_ten_file_so()
        self.tab_qua_trinh.refresh()
        self.tab_petrolimex.refresh()
        self.tab_dao_tao.refresh()
        if so_cap_xang.trong_kho_du_lieu(so_cap_xang.main_file()):
            self._day_kho_du_lieu()

    def _day_kho_du_lieu(self):
        """Đẩy thư mục DuLieuGTCC lên GitHub cho máy khác (thread riêng; đang
        đẩy thì đợi xong rồi đẩy thêm 1 lần)."""
        if not data_repo.is_git_repo():
            return
        if self._data_push_worker is not None:
            self._dang_cho_data_push = True
            return
        self._data_push_worker = _DataRepoWorker(push=True, reason="Cập nhật sổ cấp xăng")
        self._data_push_worker.finished_result.connect(self._on_data_push_done)
        self._data_push_worker.start()

    def _on_data_push_done(self, result):
        if self._data_push_worker is not None:
            self._data_push_worker.wait()  # như _on_git_done
        self._data_push_worker = None
        self._loi_data_repo = "" if result["ok"] else result["message"]
        if result.get("backups"):
            QMessageBox.warning(self, "Sổ cấp xăng bị sửa cùng lúc ở máy khác", result["message"])
            self.tab_dien_file.refresh()
        if self._dang_cho_data_push:
            self._dang_cho_data_push = False
            self._day_kho_du_lieu()

    def _ve_lai_moi_tab(self):
        for tab in (self.tab_dinh_muc_xang, self.tab_cap_xang, self.tab_tong_hop_cap_xang, self.tab_khoa_hoc,
                    self.tab_dien_file, self.tab_petrolimex, self.tab_dao_tao, self.tab_qua_trinh, self.tab_ngoai_le, self.tab_canh_bao):
            tab.refresh()

    def _on_khoa_tay_doi(self):
        """Vừa thêm/sửa/xóa khóa thêm tay (sửa xong có thể trùng khóa chính thức)."""
        if not self._ghi_de_khoa_tay():
            self._ve_lai_moi_tab()
        self._queue_push()

    def _ghi_de_khoa_tay(self):
        """App quản lý giáo viên đã có khóa thêm tay nào thì ghi đè bằng thông tin
        chính thức, rồi báo người dùng. -> True nếu có đổi (đã vẽ lại các tab)."""
        _moi, doi = khoa_tay.ghi_de(self.model)
        if doi:
            self.model.reload()
            self._ve_lai_moi_tab()
            self._queue_push()
        self._bao_da_ghi_de()
        return doi

    def _bao_da_ghi_de(self):
        """Hiện các khóa đã ghi đè mà máy này chưa báo (kể cả do máy khác làm).
        Không dùng exec(): hộp thoại không được chặn hàng đợi git."""
        st = so_cap_xang._settings()
        da_xem = set(json.loads(str(st.value("khoa_ghi_de_da_xem", "") or "[]")))
        muc = [m for m in khoa_hoc_store.load()["da_ghi_de"] if m["id"] not in da_xem]
        if not muc:
            return
        st.setValue("khoa_ghi_de_da_xem", json.dumps(sorted(da_xem | {m["id"] for m in muc})))
        self._dlg_ghi_de = ThongBaoGhiDe(muc, parent=self)
        self._dlg_ghi_de.open()

    def _on_ngoai_le_doi(self):
        """Vừa cấp phiếu/đổi danh sách xe ở tab NGOẠI LỆ (tab đó đã tự vẽ lại)."""
        for tab in (self.tab_tong_hop_cap_xang, self.tab_dien_file, self.tab_petrolimex, self.tab_dao_tao, self.tab_qua_trinh,
                    self.tab_canh_bao):
            tab.refresh()
        self._queue_push()

    def _on_khoa_hoc_doi(self):
        """Vừa sửa tay số HV/định mức ở tab KHÓA HỌC - các tab khác tính
        theo số mới (vẽ lại) + đẩy lên GitHub cho máy khác."""
        self.tab_dinh_muc_xang.refresh()
        self.tab_cap_xang.refresh()
        self.tab_tong_hop_cap_xang.refresh()
        self.tab_qua_trinh.refresh()
        self.tab_dien_file.refresh()
        self.tab_petrolimex.refresh()
        self.tab_dao_tao.refresh()
        self._queue_push()

    # ---------------- hàng đợi git (sync kéo về / push đẩy lên) ----------------
    def _queue_sync(self):
        self._dang_cho_sync = True
        if self._loi_push:
            self._dang_cho_push = True  # còn dữ liệu chưa đẩy lên được - thử lại luôn
        self._run_git_queue()

    def _queue_push(self):
        self._dang_cho_push = True
        self._run_git_queue()

    def _run_git_queue(self):
        if self._git_worker is not None:
            return  # đang có lệnh git chạy - lượt này tự chạy tiếp lúc lệnh đó xong (xem _on_git_done)
        if self._dang_cho_push:
            self._dang_cho_push = False
            worker = _PushWorker()
            self._git_worker = worker
            worker.finished_result.connect(lambda ok, msg, changed: self._on_git_done("push", ok, msg, changed))
            worker.start()
        elif self._dang_cho_sync:
            self._dang_cho_sync = False
            worker = _SyncWorker()
            self._git_worker = worker
            worker.finished_result.connect(lambda ok, msg, changed: self._on_git_done("sync", ok, msg, changed))
            worker.start()

    def _on_git_done(self, kind, ok, message, changed):
        # Tín hiệu tới TRƯỚC khi thread kết thúc hẳn: bỏ đối tượng QThread lúc
        # nó còn chạy là Qt tắt ngang cả app - phải chờ (rất ngắn) rồi mới bỏ.
        if self._git_worker is not None:
            self._git_worker.wait()
        self._git_worker = None
        if changed:
            # CHỈ vẽ lại khi dữ liệu thật sự đổi (máy khác đẩy phiếu/khóa mới)
            # - mỗi lần refresh() là 1 lần đụng vào form đang nhập dở.
            self.model.reload()
            if not self._ghi_de_khoa_tay():
                self._ve_lai_moi_tab()
        if kind == "sync":
            # Lỗi mạng lúc tự sync - BỎ QUA ÂM THẦM ("best-effort"), lượt 10
            # phút sau tự thử lại. Riêng XUNG ĐỘT thì không tự hết - báo đỏ.
            if ok:
                self._loi_xung_dot = ""
            elif git_sync.is_conflict(message):
                self._loi_xung_dot = message
        else:  # push
            if ok:
                self._loi_push = ""
                self._loi_xung_dot = ""
            else:
                self._loi_push = message
                self._push_retry_timer.start()
        self._cap_nhat_trang_thai()
        self._run_git_queue()

    def _cap_nhat_trang_thai(self):
        if self._loi_xung_dot or (self._loi_push and git_sync.is_conflict(self._loi_push)):
            self.lbl_trang_thai.setText(
                "⚠ Dữ liệu máy này XUNG ĐỘT với máy khác trên GitHub, chưa đồng bộ được - "
                "dữ liệu vẫn được lưu ở máy này. Liên hệ bộ phận quản trị phần mềm (rê chuột để xem chi tiết)."
            )
            self.lbl_trang_thai.setToolTip(self._loi_xung_dot or self._loi_push)
        elif self._loi_push:
            self.lbl_trang_thai.setText(
                "⚠ Không tự đẩy phiếu/định mức lên GitHub được (rê chuột để xem chi tiết) - "
                "dữ liệu vẫn được lưu ở máy này, app tự thử lại sau 2 phút."
            )
            self.lbl_trang_thai.setToolTip(self._loi_push)
        else:
            self.lbl_trang_thai.setText("")
            self.lbl_trang_thai.setToolTip("")

def main():
    app = QApplication(sys.argv)
    ui_sizes.install(app, "QuanLyCapXang")  # kéo đổi cỡ bảng/cột + nhớ cho lần sau
    apply_style(app)

    model = CapXangModel(CAP_XANG_DATA_JSON)
    window = MainWindow(model)
    window.showMaximized()
    sys.exit(app.exec())


if __name__ == "__main__":
    main()
