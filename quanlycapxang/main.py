import sys

from PySide6.QtCore import QThread, QTimer, Signal
from PySide6.QtWidgets import (
    QApplication,
    QHBoxLayout,
    QLabel,
    QMainWindow,
    QTabWidget,
    QVBoxLayout,
    QWidget,
)

import data_repo
import git_sync
from cap_xang_model import CapXangModel
from dien_du_lieu_panel import DienDuLieuPanel
from export_phieu_panel import ExportPhieuPanel
from runtime_paths import app_dir
from style import apply_style
from tab_cap_xang import CapXangTab
from tab_dinh_muc_xang import DinhMucXangTab
from tab_khoa_hoc import KhoaHocTab
from tab_qua_trinh_cap_xang import QuaTrinhCapXangTab
from tab_tong_hop_petrolimex import TongHopPetrolimexTab
from tab_tong_hop_cap_xang import TongHopCapXangTab
from validate_panel import ValidateSheetPanel

APP_DIR = app_dir()
REPO_ROOT = APP_DIR.parent
CAP_XANG_DATA_JSON = REPO_ROOT / "docs" / "cap_xang_data.json"

# Sổ cấp xăng nhân viên gõ tay (mới nhất) nằm ở import/ (xem .gitignore) -
# KHÔNG phải data/ (đó là file tham chiếu/định mức ít đổi, xem BKeHDMST.xlsx
# bên dưới) - dùng cho 3 tab gộp từ app XacThucCapXang cũ (xem _build_ui).
IMPORT_DIR = APP_DIR / "import"
LEDGER_FILE = IMPORT_DIR / "Re_ Cấp nhiên liệu cho xe tập lái Phương thực hiện và tổng hợp (1).xlsx"
DATA_DIR = APP_DIR / "data"
BKEHDMST_FILE = DATA_DIR / "BKeHDMST.xlsx"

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

    def run(self):
        try:
            result = data_repo.sync(push=False, reason="Mở phần mềm cấp xăng")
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
        self.tab_petrolimex = TongHopPetrolimexTab(model)
        self.tab_qua_trinh = QuaTrinhCapXangTab(model)
        # 3 tab gộp từ app XacThucCapXang cũ (nay chạy chung 1 process/1
        # CapXangModel với 3 tab trên, không còn là app/exe riêng).
        self.tab_xac_thuc = ValidateSheetPanel(model, IMPORT_DIR, LEDGER_FILE, "PETROLIMEX")
        self.tab_dien_du_lieu = DienDuLieuPanel(model, DATA_DIR, BKEHDMST_FILE, "Sheet1")
        self.tab_nhap_so_tay = ExportPhieuPanel(model, IMPORT_DIR, LEDGER_FILE, "NLDACAP")

        tabs = QTabWidget()
        tabs.addTab(self.tab_cap_xang, "CẤP XĂNG")
        tabs.addTab(self.tab_dinh_muc_xang, "ĐỊNH MỨC XĂNG")
        tabs.addTab(self.tab_tong_hop_cap_xang, "TỔNG HỢP CẤP XĂNG")
        tabs.addTab(self.tab_petrolimex, "TỔNG HỢP PETROLIMEX")
        tabs.addTab(self.tab_qua_trinh, "QUÁ TRÌNH CẤP XĂNG")
        tabs.addTab(self.tab_khoa_hoc, "KHÓA HỌC")
        tabs.addTab(self.tab_dien_du_lieu, "ĐIỀN DỮ LIỆU")
        # 2 tab xác thực để cuối cùng.
        tabs.addTab(self.tab_xac_thuc, "XÁC THỰC DỮ LIỆU")
        tabs.addTab(self.tab_nhap_so_tay, "XÁC THỰC && NHẬP PHIẾU")

        # Đồng bộ GitHub chạy tự động (xem _queue_sync/_queue_push), không có
        # nút bấm - chỉ giữ 1 dòng chữ báo nếu có sự cố (vd mất mạng khiến đẩy
        # lên thất bại) để biết mà kiểm tra.
        self.lbl_trang_thai = QLabel("")
        self.lbl_trang_thai.setStyleSheet("color: #b3261e; font-weight: 600;")
        top_row = QHBoxLayout()
        top_row.addWidget(self.lbl_trang_thai)
        top_row.addStretch()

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
        # XÁC THỰC & NHẬP PHIẾU -> tự đẩy lên GitHub NGAY (xem *.du_lieu_da_doi/
        # _queue_push).
        self.tab_cap_xang.du_lieu_da_doi.connect(self._queue_push)
        self.tab_tong_hop_cap_xang.du_lieu_da_doi.connect(self._queue_push)
        self.tab_dinh_muc_xang.du_lieu_da_doi.connect(self._queue_push)
        self.tab_nhap_so_tay.du_lieu_da_doi.connect(self._on_nhap_so_tay_doi)
        self.tab_khoa_hoc.du_lieu_da_doi.connect(self._on_khoa_hoc_doi)

        # Lấy dữ liệu mới nhất ngay lúc mở app (hoãn 0ms để cửa sổ hiện ra
        # trước, không chặn chờ mạng) + định kỳ 10 phút/lần sau đó.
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
        self.tab_petrolimex.refresh()  # có thể vừa kéo về file sổ PETROLIMEX mới
        self.tab_qua_trinh.refresh()

    def _on_khoa_hoc_doi(self):
        """Vừa sửa tay số HV/định mức ở tab KHÓA HỌC - các tab khác tính
        theo số mới (vẽ lại) + đẩy lên GitHub cho máy khác."""
        self.tab_dinh_muc_xang.refresh()
        self.tab_cap_xang.refresh()
        self.tab_tong_hop_cap_xang.refresh()
        self.tab_qua_trinh.refresh()
        self._queue_push()

    def _on_nhap_so_tay_doi(self):
        """Vừa nhập phiếu từ tab XÁC THỰC & NHẬP PHIẾU - 3 tab kia đọc thẳng
        cap_xang_store từ đĩa mỗi lần render() nên không cần refresh() để
        THẤY phiếu mới, nhưng vẫn phải gọi để các bảng ĐANG HIỆN TRÊN MÀN
        HÌNH vẽ lại ngay (không đợi người dùng tự chuyển tab qua lại)."""
        self.tab_dinh_muc_xang.refresh()
        self.tab_cap_xang.refresh()
        self.tab_tong_hop_cap_xang.refresh()
        self.tab_qua_trinh.refresh()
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
        self._git_worker = None
        if changed:
            # CHỈ vẽ lại khi dữ liệu thật sự đổi (máy khác đẩy phiếu/khóa mới)
            # - mỗi lần refresh() là 1 lần đụng vào form đang nhập dở.
            self.model.reload()
            self.tab_dinh_muc_xang.refresh()
            self.tab_cap_xang.refresh()
            self.tab_tong_hop_cap_xang.refresh()
            self.tab_khoa_hoc.refresh()
            self.tab_petrolimex.refresh()
            self.tab_qua_trinh.refresh()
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
    apply_style(app)

    model = CapXangModel(CAP_XANG_DATA_JSON)
    window = MainWindow(model)
    window.showMaximized()
    sys.exit(app.exec())


if __name__ == "__main__":
    main()
