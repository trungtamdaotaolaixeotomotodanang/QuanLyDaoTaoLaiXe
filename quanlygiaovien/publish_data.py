"""Pipeline cập nhật dữ liệu công khai cho trang web (GitHub Pages):

1. Đọc các nguồn trong data_sources.json (xem load_data_sources()):
   - File Excel "BIÊN CHẾ XE KHÓA xxxx.xlsx/.xls" (mỗi khóa 1 file)
   - File PDF "LICH HOC THUC HANH xxxx.pdf" (mỗi khóa 1 file)
   - File DSGV_*.xml (danh sách toàn bộ giáo viên, nguồn ID chính thức)
   - File DSXTL_*.xml (danh sách xe tập lái, dùng để đối chiếu biển số)
   - Thư mục hồ sơ cá nhân giáo viên (.pdf)
2. Convert Excel -> data.json (dữ liệu đầy đủ, chỉ dùng nội bộ, KHÔNG commit lên git)
3. Build docs/public_data.json: tên/SĐT/ngày sinh/địa chỉ giáo viên (theo
   yêu cầu - lấy từ DSGV_*.xml) + chi tiết từng khóa đang đào tạo (khóa/lớp,
   thời gian, xe, SĐT, danh sách tên học viên) + file lịch học PDF + link
   giấy tờ xe (nhập tay, xem xe_extra.json - KHÔNG còn nhúng file PDF/Word
   giấy tờ xe lên trang web nữa)
4. Sinh mã QR cho MỌI giáo viên trong DSGV (mã QR = MaGV - mã chính thức, cố
   định, không bao giờ trùng lặp) vào qr_codes/<MaGV>.png, có ghi tên bên dưới.
   Link/mã QR không bao giờ đổi; nếu DSGV sửa lại tên 1 giáo viên đã có QR,
   app tự nhận ra (so với qr_codes/_captions.json) và vẽ lại ảnh với tên mới,
   không cần xóa tay.

Lưu ý: public_data.json có TÊN + kết quả thi/ngày tốt nghiệp (nếu có) của
HỌC VIÊN (theo yêu cầu) nhưng KHÔNG có ngày sinh / địa chỉ / CMT / ảnh của
HỌC VIÊN - những trường đó không bao giờ được đọc ra khỏi data.json nội bộ
(chỉ lấy tên + điện thoại + ghi chú + kết quả thi + ngày tốt nghiệp). SĐT/ngày
sinh/địa chỉ CỦA GIÁO VIÊN thì CÓ public (theo yêu cầu) - riêng ảnh chân
dung (AnhCD) và số CMT/CCCD (SoCMT) trong DSGV thì không bao giờ đọc, kể
cả của giáo viên.

Không đụng tới git ở đây - phần git do git_publish.py xử lý.
"""
import hashlib
import json
import shutil
import unicodedata
from pathlib import Path

import attach_files
import convert_excel_to_json
import data_repo
import quyen
import git_publish
import roster_xml
from data_model import DataModel
from runtime_paths import app_dir

APP_DIR = app_dir()
REPO_ROOT = APP_DIR.parent  # docs/ phải nằm ở root repo để GitHub Pages phục vụ được
# 3 file override bên dưới (lich_hoc/ngay_hoc/ten_gv) tính theo REPO_ROOT,
# KHÔNG theo APP_DIR - vì APP_DIR đổi theo tên thư mục chứa main.exe (có
# thể khác nhau giữa các máy/các lần gửi release), nếu tính theo APP_DIR
# thì git sẽ coi đó là 1 file KHÁC mỗi khi đổi tên thư mục, làm mất đồng
# bộ giữa các máy (đã gặp thực tế). shared_data/ cố định vị trí bất kể
# APP_DIR tên gì, miễn còn nằm trong đúng git clone.
SHARED_DATA_DIR = REPO_ROOT / "shared_data"
DATA_DIR = APP_DIR / "data"
DOCS_DIR = REPO_ROOT / "docs"
PUBLIC_DATA_FILE = DOCS_DIR / "public_data.json"
# Dữ liệu gọn riêng cho app "Quản lý cấp xăng" (quanlycapxang/, project
# khác, cùng git repo) - chỉ mã khóa/lớp/ngày/xe/giáo viên/số học viên
# TÍNH XĂNG (không tên/CMND/ngày sinh/địa chỉ học viên) - KHÔNG giới hạn
# theo trạng thái khóa (khác public_data.json chỉ giữ khóa "Đang đào tạo"),
# vì app cấp xăng cần đối chiếu cả khóa đã xong. Xem khối xây dựng trong
# run_pipeline (biến cap_xang_courses).
CAP_XANG_DATA_FILE = DOCS_DIR / "cap_xang_data.json"
FILES_OUT_DIR = DOCS_DIR / "files"
QR_DIR = APP_DIR / "qr_codes"
QR_CAPTIONS_FILE = QR_DIR / "_captions.json"
APP_SETTINGS_FILE = APP_DIR / "app_settings.json"
DATA_SOURCES_FILE = APP_DIR / "data_sources.json"
LICH_HOC_OVERRIDES_FILE = SHARED_DATA_DIR / "lich_hoc_overrides.json"  # mã khóa -> TÊN
# file lịch học PDF gán tay (xem tab LỊCH HỌC - nút "Cập nhật"/"Chọn file",
# set_lich_hoc_override) - ưu tiên hơn so khớp tự động theo mã lớp
# (attach_files.find_lich_hoc_pdf/resolve_lich_hoc_pdf), để không phụ thuộc
# đúng quy ước đặt tên file. Lưu theo TÊN FILE (không phải đường dẫn tuyệt
# đối) và commit qua git (giống ten_gv_overrides.json) nên dùng chung được
# giữa các máy - máy nào cũng cần có 1 file tên này trong "lich_hoc_files"
# (data_sources.json) của máy đó thì mới áp dụng được.
NGAY_HOC_OVERRIDES_FILE = SHARED_DATA_DIR / "ngay_hoc_overrides.json"  # mã khóa -> {tu_ngay,
# den_ngay} gán tay (xem tab PHÂN XE - nút "Xem chi tiết...", set_ngay_hoc_overrides_bulk)
# - chỉ áp dụng khi file Excel "Sổ phân công GV" KHÔNG có ngày (convert_excel_to_json.
# _find_period trả về rỗng); file Excel vẫn luôn là nguồn chính, sửa đúng Excel rồi
# "Tải lại từ Excel"/"Cập nhật && Đăng lên web" thì override tự hết tác dụng. Commit
# qua git (giống ten_gv_overrides.json) nên dùng chung được giữa các máy.
PHOTOS_DIR = APP_DIR / "anh_gv"  # ảnh đại diện giáo viên - lưu local, bản resize sẽ copy sang docs/files
GV_EXTRA_FILE = APP_DIR / "giao_vien_extra.json"  # hạng lái xe dạy - tách khỏi DSGV, lưu local theo MaGV
XE_EXTRA_FILE = APP_DIR / "xe_extra.json"  # link giấy tờ xe (nhập tay) - lưu local theo biển số chuẩn hoá
TEN_GV_OVERRIDES_FILE = SHARED_DATA_DIR / "ten_gv_overrides.json"  # tên GV trong Excel không khớp DSGV - xử lý tay
# từ hộp thoại cảnh báo lúc cập nhật (xem set_ten_gv_override) - giá trị là
# mã GV đúng (tên viết tắt của GV khác) hoặc "ignore" (GV đã nghỉ, không còn
# trong DSGV) - commit qua git nên dùng chung được giữa các máy.


def _load_json_safe(path):
    """Đọc JSON, dùng cho 3 file override đồng bộ qua git (ten_gv/lich_hoc/
    ngay_hoc) - các file này có thể bị hỏng trên máy khách (vd xung đột git
    để sót, ghi dở lúc mất điện/crash) mà KHÔNG được làm sập cả app lúc mở
    lên (đã gặp thực tế: JSONDecodeError ở load_ngay_hoc_overrides làm app
    không mở được). Lỗi thì đổi tên file hỏng sang .broken (không ghi đè nếu
    đã có từ lần trước) để còn xem lại sau, rồi coi như chưa có gì (trả {})."""
    if not path.exists():
        return {}
    try:
        return json.loads(path.read_text(encoding="utf-8"))
    except (json.JSONDecodeError, OSError, UnicodeDecodeError):
        broken = path.with_suffix(path.suffix + ".broken")
        try:
            if broken.exists():
                broken.unlink()
            path.rename(broken)
        except OSError:
            pass
        return {}


BASE_URL = "https://trungtamdaotaolaixeotomotodanang.github.io/QuanLyDaoTaoLaiXe/gv.html"

DEFAULT_XE_FOLDER_NAME = "Xe tập lái"
DEFAULT_HO_SO_FOLDER_NAME = "HO SO GV (2026_GTCC)"

# Thư mục con chứa file biên chế xe trong thư mục dữ liệu riêng DuLieuGTCC
# (git repo riêng, xem data_repo.py) - xem default_bien_che_dir().
DEFAULT_BIEN_CHE_SUBDIR = "BIÊN CHẾ XE"

# Mật khẩu xem hồ sơ cá nhân mặc định (máy mới chưa từng lưu cài đặt riêng).
DEFAULT_HO_SO_PASSWORD = "gtcc2026"

ANH_GV_SUBDIR = "anh_gv"


# ---------------- cài đặt chung (mật khẩu hồ sơ cá nhân) ----------------
def load_app_settings():
    if APP_SETTINGS_FILE.exists():
        return json.loads(APP_SETTINGS_FILE.read_text(encoding="utf-8"))
    # Máy mới chưa từng lưu cài đặt - mặc định đặt sẵn mật khẩu hồ sơ cá
    # nhân (người dùng vẫn đổi/xóa được ở tab CẬP NHẬT WEB như bình thường).
    return {"ho_so_password": DEFAULT_HO_SO_PASSWORD}


def save_app_settings(settings):
    if quyen.la_khach():
        return  # khách: cột đang ẩn, ô mẫu in... chỉ dùng trong lần mở này
    APP_SETTINGS_FILE.write_text(
        json.dumps(settings, ensure_ascii=False, indent=2), encoding="utf-8"
    )


# ---------------- cột ẩn/hiện đã chọn trong dialog "Danh sách chi tiết" ----------------
# `key` phân biệt giáo viên/xe (vd "giao_vien", "xe"). Trả None nếu người
# dùng chưa từng tự chọn cho key này - khi đó dialog tự tính mặc định (ẩn
# cột không có dữ liệu) thay vì coi là "ẩn tất cả".
def get_detail_dialog_hidden_columns(key):
    settings = load_app_settings()
    return settings.get("detail_dialog_hidden_columns", {}).get(key)


def set_detail_dialog_hidden_columns(key, hidden_columns):
    settings = load_app_settings()
    hidden_map = settings.setdefault("detail_dialog_hidden_columns", {})
    hidden_map[key] = list(hidden_columns)
    save_app_settings(settings)


# ---------------- thông tin riêng từng giáo viên (hạng lái xe dạy) ----------------
# Lưu local theo MaGV, tách khỏi DSGV/DSXTL (những file này lấy từ nguồn của
# Sở và có thể bị thay thế bất cứ lúc nào) nên không bị mất khi đổi file XML,
# miễn MaGV của giáo viên đó không đổi.
def load_giao_vien_extra():
    if GV_EXTRA_FILE.exists():
        return json.loads(GV_EXTRA_FILE.read_text(encoding="utf-8"))
    return {}


@quyen.chan_khach
def save_giao_vien_extra(data):
    GV_EXTRA_FILE.write_text(
        json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8"
    )


def get_qr_show_photo():
    """Checkbox "Hiện ảnh giáo viên trong mã QR" ở tab DANH SÁCH GIÁO VIÊN -
    áp dụng cho mã QR trên THẺ giáo viên (teacher_card.py), lưu chung cho cả
    app (không theo từng giáo viên). Mặc định bật (giữ hành vi trước đây)."""
    return bool(load_app_settings().get("qr_show_photo", True))


def set_qr_show_photo(value):
    settings = load_app_settings()
    settings["qr_show_photo"] = bool(value)
    save_app_settings(settings)


def get_hang_lai_xe(ma_gv):
    return load_giao_vien_extra().get(ma_gv, {}).get("hang", "")


def set_hang_lai_xe(ma_gv, hang):
    data = load_giao_vien_extra()
    rec = data.setdefault(ma_gv, {})
    rec["hang"] = (hang or "").strip()
    save_giao_vien_extra(data)


# ---------------- thông tin riêng từng xe (link giấy tờ xe) ----------------
# Trang web KHÔNG còn nhúng file PDF/Word giấy tờ xe nữa - thay bằng 1 link
# do người dùng tự nhập (vd trang tra cứu của Sở), lưu local theo biển số đã
# chuẩn hoá (attach_files.normalize_plate) - tách khỏi DSXTL.
def load_xe_extra():
    if XE_EXTRA_FILE.exists():
        return json.loads(XE_EXTRA_FILE.read_text(encoding="utf-8"))
    return {}


@quyen.chan_khach
def save_xe_extra(data):
    XE_EXTRA_FILE.write_text(
        json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8"
    )


def get_xe_link(plate_norm):
    return load_xe_extra().get(plate_norm, {}).get("link", "")


def set_xe_link(plate_norm, link):
    data = load_xe_extra()
    rec = data.setdefault(plate_norm, {})
    rec["link"] = (link or "").strip()
    save_xe_extra(data)


# ---------------- xử lý tay tên giáo viên không khớp DSGV ----------------
# Đặt từ hộp thoại cảnh báo lúc "Cập nhật && Đăng lên web" (xem
# tab_cap_nhat_web.py _PublishResultDialog) khi 1 tên trong Excel biên chế
# không khớp được DSGV: "ignore" (giáo viên đã nghỉ, không còn trong DSGV -
# bỏ qua, không báo lại) hoặc mã GV đúng (tên trong Excel là viết tắt/ghi
# sai của giáo viên này). run_pipeline() áp dụng ở lần chạy kế tiếp.
def load_ten_gv_overrides():
    return _load_json_safe(TEN_GV_OVERRIDES_FILE)


@quyen.chan_khach
def save_ten_gv_overrides(data):
    SHARED_DATA_DIR.mkdir(exist_ok=True)
    TEN_GV_OVERRIDES_FILE.write_text(
        json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8"
    )


@quyen.chan_khach
def set_ten_gv_override(ten_goc, value):
    """value: mã GV đúng (string) nếu tên này là viết tắt/ghi sai của 1 giáo
    viên khác, hoặc "ignore" nếu giáo viên đã nghỉ. Đăng lên web ngay (giống
    add_teacher_photo) để máy khác cũng thấy, không cần đợi lần "Cập nhật &&
    Đăng lên web" kế tiếp. Trả về (ok: bool, message: str)."""
    ok, err = git_publish.sync_from_remote()
    if not ok:
        return False, err

    data = load_ten_gv_overrides()
    data[ten_goc] = value
    save_ten_gv_overrides(data)

    return git_publish.push_public_data(f"Xử lý tên giáo viên không khớp: '{ten_goc}' -> '{value}'")


def load_ngay_hoc_overrides():
    return _load_json_safe(NGAY_HOC_OVERRIDES_FILE)


@quyen.chan_khach
def save_ngay_hoc_overrides(data):
    SHARED_DATA_DIR.mkdir(exist_ok=True)
    NGAY_HOC_OVERRIDES_FILE.write_text(
        json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8"
    )


def apply_ngay_hoc_overrides_fallback(courses):
    """Với khóa nào chưa có đủ tu_ngay/den_ngay, dùng tạm ngày đã gán tay
    (ngay_hoc_overrides.json, xem set_ngay_hoc_overrides_bulk) - Excel luôn ưu
    tiên hơn, sửa đúng Excel thì override này không còn tác dụng. Gọi mỗi
    khi nạp data.json (khởi động app, sau "Tải lại từ Excel"...), không chỉ
    lúc "Cập nhật && Đăng lên web" - để ngày gán tay vẫn hiện lại sau khi
    tắt/mở lại app. Sửa trực tiếp trong courses (list các dict), không trả
    về gì."""
    overrides = load_ngay_hoc_overrides()
    if not overrides:
        return
    for c in courses:
        override = overrides.get(c.get("ma_khoa"))
        if not override:
            continue
        if not c.get("tu_ngay"):
            c["tu_ngay"] = override.get("tu_ngay", "")
        if not c.get("den_ngay"):
            c["den_ngay"] = override.get("den_ngay", "")


def _update_course_dates_in_public_data(ma_khoa, tu_ngay, den_ngay):
    """Cập nhật ngay tu_ngay/den_ngay của 1 khóa trong docs/public_data.json
    (nếu khóa đó đang nằm trong "khoa_dang_day" của giáo viên nào - khóa
    thiếu ngày mặc định được coi là "Đang đào tạo" nên thường đã có ở đây
    rồi, xem DataModel.status_of) - để web công khai cập nhật ngay khi gán
    tay, không cần đợi lần "Cập nhật && Đăng lên web" kế tiếp. Trả về True
    nếu có sửa gì đó (để biết có cần push không)."""
    data = _load_public_data()
    changed = False
    for rec in data.get("teachers", {}).values():
        for khoa in rec.get("khoa_dang_day", []):
            if khoa.get("ma_khoa") == ma_khoa:
                khoa["tu_ngay"] = tu_ngay
                khoa["den_ngay"] = den_ngay
                changed = True
    if changed:
        _save_public_data(data)
    return changed


@quyen.chan_khach
def set_ngay_hoc_overrides_bulk(changes):
    """Gán tay ngày bắt đầu/kết thúc cho NHIỀU khóa cùng lúc (xem tab PHÂN
    XE - nút "Lưu thay đổi"), dùng khi file Excel "Sổ phân công GV" chưa có
    ngày. 1 lần đồng bộ + 1 lần đăng web cho tất cả khóa thay đổi (thay vì
    lặp lại cho từng khóa), kể cả sửa luôn docs/public_data.json cho khóa
    nào đang hiển thị công khai - để máy khác/web công khai thấy ngay,
    không cần đợi lần "Cập nhật && Đăng lên web" kế tiếp.
    changes: dict ma_khoa -> (tu_ngay, den_ngay). Trả về (ok, message)."""
    ok, err = git_publish.sync_from_remote()
    if not ok:
        return False, err

    data = load_ngay_hoc_overrides()
    for ma_khoa, (tu_ngay, den_ngay) in changes.items():
        data[ma_khoa] = {"tu_ngay": tu_ngay, "den_ngay": den_ngay}
    save_ngay_hoc_overrides(data)

    for ma_khoa, (tu_ngay, den_ngay) in changes.items():
        _update_course_dates_in_public_data(ma_khoa, tu_ngay, den_ngay)

    if len(changes) == 1:
        (ma_khoa, (tu_ngay, den_ngay)), = changes.items()
        message = f"Cập nhật thời gian khóa {ma_khoa}: {tu_ngay} - {den_ngay}"
    else:
        message = f"Cập nhật thời gian {len(changes)} khóa"
    return git_publish.push_public_data(message)


@quyen.chan_khach
def replace_course_in_data_json(new_course):
    """Thay dữ liệu 1 khóa trong data.json bằng bản vừa đọc lại từ file
    Excel nguồn của khóa đó (xem tab PHÂN XE - nút "Tải lại từ Excel",
    convert_excel_to_json.load_course_from_file) - chỉ cập nhật data.json
    cục bộ (máy này dùng để hiển thị), KHÔNG đụng tới docs/ (web công khai)
    - vẫn cần bấm "Cập nhật && Đăng lên web" ở tab CẬP NHẬT WEB để đăng
    thay đổi này lên web."""
    data_json_path = APP_DIR / "data.json"
    raw = json.loads(data_json_path.read_text(encoding="utf-8"))
    courses = raw.get("courses", [])
    for i, c in enumerate(courses):
        if c.get("ma_khoa") == new_course["ma_khoa"]:
            courses[i] = new_course
            break
    else:
        courses.append(new_course)
    data_json_path.write_text(
        json.dumps(raw, ensure_ascii=False, indent=2), encoding="utf-8"
    )


# ---------------- data.json dùng chung qua DuLieuGTCC ----------------
# data.json (dữ liệu các tab TRA CỨU/PHÂN XE/... hiển thị - có tên, ngày sinh,
# địa chỉ học viên) KHÔNG đưa lên repo app (công khai), mà gửi qua repo riêng
# tư DuLieuGTCC: máy bấm "Cập nhật && Đăng lên web" chép sang đây rồi đẩy lên
# (export_data_json_to_shared), máy khác mở app pull về là thấy ngay
# (import_shared_data_json) - không phải tự chạy lại pipeline.
SHARED_APP_DATA_SUBDIR = "_DU_LIEU_APP"


def shared_data_json_path():
    root = data_repo.data_root()
    return root / SHARED_APP_DATA_SUBDIR / "data.json" if root is not None else None


def _read_json(path):
    try:
        return json.loads(Path(path).read_text(encoding="utf-8"))
    except (OSError, json.JSONDecodeError, UnicodeDecodeError):
        return None


def export_data_json_to_shared():
    """Chép data.json của máy này sang DuLieuGTCC (chưa đẩy lên - gọi
    data_repo.sync(push=True) sau). Đường dẫn file Excel nguồn nằm trong
    DuLieuGTCC được lưu thêm dạng TƯƠNG ĐỐI (source_file_rel) để máy khác
    (DuLieuGTCC ở ổ/thư mục khác) đổi lại đúng. Trả đường dẫn đã ghi hoặc None."""
    dst = shared_data_json_path()
    raw = _read_json(APP_DIR / "data.json")
    if dst is None or raw is None:
        return None
    root = data_repo.data_root().resolve()
    for c in raw.get("courses", []):
        try:
            rel = Path(c.get("source_file_path", "")).resolve().relative_to(root)
            c["source_file_rel"] = rel.as_posix()
        except (ValueError, OSError):
            c.pop("source_file_rel", None)
    dst.parent.mkdir(parents=True, exist_ok=True)
    # File sinh tự động - git không được tự gộp từng dòng 2 bản của 2 máy
    # (ra dữ liệu lai lộn xộn); xung đột thì data_repo giữ nguyên 1 bản.
    attrs = dst.parent / ".gitattributes"
    if not attrs.exists():
        attrs.write_text("* binary\n", encoding="utf-8")
    dst.write_text(json.dumps(raw, ensure_ascii=False, indent=2), encoding="utf-8")
    return dst


def import_shared_data_json():
    """Lấy data.json chung (DuLieuGTCC) về làm data.json của máy này nếu bản
    chung MỚI HƠN (theo generated_at - lúc chạy "Cập nhật && Đăng lên web"),
    hoặc máy này chưa có dữ liệu. Không ghi đè bản của máy này nếu bản đó
    mới hơn (vd máy này vừa đăng nhưng chưa đẩy lên được). Trả True nếu đã
    thay data.json."""
    src = shared_data_json_path()
    if src is None or not src.exists():
        return False
    shared = _read_json(src)
    if not shared or not shared.get("courses"):
        return False
    local_path = APP_DIR / "data.json"
    local = _read_json(local_path) or {}
    if local.get("courses") and (local.get("generated_at") or "") >= (shared.get("generated_at") or ""):
        return False
    root = data_repo.data_root()
    for c in shared.get("courses", []):
        rel = c.pop("source_file_rel", None)
        if rel:
            c["source_file_path"] = (root / rel).as_posix()
    local_path.write_text(json.dumps(shared, ensure_ascii=False, indent=2), encoding="utf-8")
    return True


# ---------------- nguồn dữ liệu (data_sources.json) ----------------
def _latest_by_mtime(paths):
    """Chọn file được sửa đổi gần đây nhất (đáng tin hơn sort theo tên khi
    định dạng tên file xuất ra có thể thay đổi)."""
    paths = list(paths)
    return max(paths, key=lambda p: p.stat().st_mtime) if paths else None


def _scan_default_sources():
    """Tự động quét thư mục data/ để gợi ý sẵn danh sách nguồn lần đầu mở app."""
    bien_che = sorted(
        str(p)
        for p in list(DATA_DIR.glob("*.xlsx")) + list(DATA_DIR.glob("*.xls"))
        if "BIÊN CHẾ XE KHÓA" in p.name.upper()
    )
    lich_hoc = sorted(str(p) for p in DATA_DIR.glob("*.pdf") if "LICH HOC" in p.name.upper())
    dsgv = _latest_by_mtime(DATA_DIR.glob("DSGV_*.xml"))
    dsxtl = _latest_by_mtime(DATA_DIR.glob("DSXTL_*.xml"))
    ket_qua_thi = _latest_by_mtime(
        p
        for p in list(DATA_DIR.glob("*.xlsx")) + list(DATA_DIR.glob("*.xls"))
        if "THI ĐẠT TỐT NGHIỆP" in p.name.upper()
    )
    xe_folder = DATA_DIR / DEFAULT_XE_FOLDER_NAME
    ho_so_folder = DATA_DIR / DEFAULT_HO_SO_FOLDER_NAME
    return {
        "bien_che_files": bien_che,
        "lich_hoc_files": lich_hoc,
        "dsgv_file": str(dsgv) if dsgv else "",
        "dsxtl_file": str(dsxtl) if dsxtl else "",
        "ket_qua_thi_file": str(ket_qua_thi) if ket_qua_thi else "",
        "xe_folder": str(xe_folder) if xe_folder.is_dir() else "",
        "ho_so_folder": str(ho_so_folder) if ho_so_folder.is_dir() else "",
    }


# ---------------- thư mục dữ liệu chung DuLieuGTCC (tự lấy nguồn) ----------------
# Mỗi loại nguồn dữ liệu có 1 thư mục con cố định trong DuLieuGTCC (git repo
# riêng, nằm cùng cấp thư mục repo app, đồng bộ giữa các máy - xem
# data_repo.py). Có thư mục đó thì app TỰ LẤY nguồn từ đây, người dùng
# không phải chọn tay; không có thì app chạy như cũ (chọn tay).
SUBDIR_XML = "FILE XML - GIÁO VIÊN - XE TẬP LÁI"
SUBDIR_HO_SO = "HỒ SƠ CÁ NHÂN GIÁO VIÊN"  # có thể kèm năm: "..._2026"
SUBDIR_KET_QUA_THI = "KẾT QUẢ THI TỐT NGHIỆP"
SUBDIR_KET_QUA_SAT_HACH = "KẾT QUẢ SÁT HẠCH"
SUBDIR_LICH_HOC = "LỊCH HỌC"

EXCEL_SUFFIXES = (".xlsx", ".xls")

# Loại nguồn nhiều file: key trong sources -> (thư mục con, chữ bắt buộc có
# trong tên file hoặc None, các đuôi file nhận).
MULTI_FILE_KINDS = {
    "bien_che_files": (DEFAULT_BIEN_CHE_SUBDIR, "BIÊN CHẾ XE", EXCEL_SUFFIXES),
    "lich_hoc_files": (SUBDIR_LICH_HOC, None, (".pdf",)),
    "ket_qua_thi_files": (SUBDIR_KET_QUA_THI, None, EXCEL_SUFFIXES),
    "ket_qua_sat_hach_files": (SUBDIR_KET_QUA_SAT_HACH, None, EXCEL_SUFFIXES),
}


def _norm_name(name):
    # Tên file tiếng Việt có thể ở dạng Unicode tổ hợp (NFD, vd chép từ
    # máy Mac/giải nén rar) - chuẩn hóa NFC trước khi so khớp.
    return unicodedata.normalize("NFC", name).upper()


def data_subdir(name):
    """<DuLieuGTCC>/<name> nếu có, ngược lại None. Riêng hồ sơ giáo viên
    tên thư mục kèm năm (vd "HỒ SƠ CÁ NHÂN GIÁO VIÊN_2026") - lấy thư mục
    có tên bắt đầu bằng SUBDIR_HO_SO, năm mới nhất."""
    root = data_repo.data_root()
    if root is None:
        return None
    p = root / name
    if p.is_dir():
        return p
    if name == SUBDIR_HO_SO:
        cands = sorted(
            (d for d in root.iterdir() if d.is_dir() and _norm_name(d.name).startswith(_norm_name(name))),
            key=lambda d: _norm_name(d.name),
        )
        return cands[-1] if cands else None
    return None


def default_bien_che_dir():
    """Thư mục chứa file biên chế xe: <DuLieuGTCC>/BIÊN CHẾ XE. Người dùng
    chỉ cần chép file Excel "BIÊN CHẾ XE ..." vào đây (được phép để trong
    thư mục con, vd "NĂM 2026"), app tự nhận."""
    return data_subdir(DEFAULT_BIEN_CHE_SUBDIR)


def kind_dir(kind):
    """Thư mục mặc định của 1 loại nguồn nhiều file (xem MULTI_FILE_KINDS)."""
    return data_subdir(MULTI_FILE_KINDS[kind][0])


def _is_in(path, folder):
    if folder is None:
        return False
    try:
        Path(path).resolve().relative_to(folder.resolve())
        return True
    except ValueError:
        return False


def is_in_default_bien_che(path):
    return _is_in(path, default_bien_che_dir())


def _scan_files(folder, suffixes, must_contain=None):
    """Mọi file (quét cả thư mục con) có đuôi suffixes, bỏ file tạm "~$..."
    của Office khi đang mở file, sắp theo tên."""
    if folder is None:
        return []
    found = []
    for p in folder.rglob("*"):
        if (
            p.is_file()
            and p.suffix.lower() in suffixes
            and not p.name.startswith("~$")
            and (must_contain is None or must_contain in _norm_name(p.name))
        ):
            found.append(p.as_posix())
    return sorted(found, key=lambda s: _norm_name(Path(s).name))


def scan_kind_files(kind):
    sub, must, suffixes = MULTI_FILE_KINDS[kind]
    return _scan_files(data_subdir(sub), suffixes, must)


def scan_default_bien_che_files():
    return scan_kind_files("bien_che_files")


def merge_kind_files(kind, paths):
    """Danh sách file sẽ dùng cho 1 loại nguồn nhiều file. Máy có thư mục
    mặc định thì thư mục đó là nguồn DUY NHẤT (bỏ file chọn tay ở chỗ khác -
    tránh bản cũ khác tên nằm ngoài đè lên bản mới, đã gặp: "BK0226.xlsx" cũ
    đè "BK0226 (LỚP 2)"; và để mọi máy dùng đúng 1 bộ file). Không có thư
    mục đó thì giữ nguyên danh sách chọn tay."""
    if kind_dir(kind) is None:
        return list(paths)
    return scan_kind_files(kind)


def merge_default_bien_che(paths):
    return merge_kind_files("bien_che_files", paths)


@quyen.chan_khach
def copy_into_kind_dir(kind, src):
    """Chép 1 file vào thư mục mặc định của loại nguồn (nút "Thêm...").
    Trả (đường dẫn mới, None) hoặc (None, lý do lỗi). File đã nằm trong thư
    mục đó thì giữ nguyên."""
    folder = kind_dir(kind)
    _, must, suffixes = MULTI_FILE_KINDS[kind]
    src = Path(src)
    if folder is None or _is_in(src, folder):
        return src.as_posix(), None
    if src.suffix.lower() not in suffixes:
        return None, f"Chỉ nhận file {', '.join(suffixes)}: {src.name}"
    if must and must not in _norm_name(src.name):
        return None, f'Tên file phải có chữ "{must}": {src.name}'
    if any(_norm_name(Path(p).name) == _norm_name(src.name) for p in scan_kind_files(kind)):
        return None, f"Thư mục {folder} đã có file trùng tên: {src.name}"
    dst = folder / src.name
    shutil.copy2(src, dst)
    return dst.as_posix(), None


@quyen.chan_khach
def import_into_kind_dir(kind, src):
    """Như copy_into_kind_dir, nhưng thư mục đã có file CÙNG TÊN thì dùng
    luôn file đó (không báo lỗi) - dùng khi gán file lịch học cho 1 khóa
    (tab LỊCH HỌC): gán tay lưu theo TÊN file nên file cùng tên là đủ.
    Trả (đường dẫn, đã_chép_mới, lỗi)."""
    if kind_dir(kind) is not None and not _is_in(src, kind_dir(kind)):
        for p in scan_kind_files(kind):
            if _norm_name(Path(p).name) == _norm_name(Path(src).name):
                return p, False, None
        path, err = copy_into_kind_dir(kind, src)
        return path, err is None, err
    return Path(src).as_posix(), False, None


@quyen.chan_khach
def delete_from_kind_dir(kind, path):
    """Xóa hẳn 1 file khỏi thư mục mặc định của loại nguồn (nút "Xóa") -
    lần đồng bộ sau sẽ xóa theo trên các máy khác. Vẫn lấy lại được từ lịch
    sử git của repo DuLieuGTCC nếu xóa nhầm. Trả None hoặc lý do lỗi."""
    if not _is_in(path, kind_dir(kind)):
        return None  # không thuộc thư mục mặc định - chỉ bỏ khỏi danh sách
    try:
        Path(path).unlink(missing_ok=True)
    except OSError as e:
        return f"{Path(path).name}: {e} (file đang mở trong Excel?)"
    return None


def copy_into_default_bien_che(src):
    return copy_into_kind_dir("bien_che_files", src)


@quyen.chan_khach
def delete_from_default_bien_che(path):
    return delete_from_kind_dir("bien_che_files", path)


def _latest_xml(folder, prefix):
    """File XML mới nhất theo tên (tên có sẵn thời điểm xuất, vd
    DSGV_48_48002_20261108084806.xml) - KHÔNG theo ngày sửa file, vì git
    checkout trên máy khác đặt lại ngày sửa = lúc tải về."""
    files = [
        p for p in _scan_files(folder, (".xml",))
        if _norm_name(Path(p).name).startswith(prefix)
    ]
    return max(files, key=lambda s: _norm_name(Path(s).name)) if files else ""


def auto_sources():
    """Các nguồn tự lấy được từ DuLieuGTCC trên máy này: key -> giá trị.
    Chỉ có key khi tìm thấy thư mục/file tương ứng."""
    auto = {}
    xml_dir = data_subdir(SUBDIR_XML)
    if xml_dir is not None:
        for key, prefix in (("dsgv_file", "DSGV_"), ("dsxtl_file", "DSXTL_")):
            f = _latest_xml(xml_dir, prefix)
            if f:
                auto[key] = f
    ho_so = data_subdir(SUBDIR_HO_SO)
    if ho_so is not None:
        auto["ho_so_folder"] = ho_so.as_posix()
    for kind in MULTI_FILE_KINDS:
        if kind_dir(kind) is not None:
            auto[kind] = scan_kind_files(kind)
    return auto


def apply_auto_sources(sources):
    """Ghi đè các nguồn tự lấy được (auto_sources) lên sources (sửa tại chỗ
    và trả lại chính nó)."""
    # Bản cũ chỉ có 1 file kết quả thi tốt nghiệp ("ket_qua_thi_file").
    if "ket_qua_thi_files" not in sources:
        old = sources.get("ket_qua_thi_file") or ""
        sources["ket_qua_thi_files"] = [old] if old else []
    sources.pop("ket_qua_thi_file", None)
    sources.update(auto_sources())
    return sources


def load_data_sources():
    """Danh sách nguồn dữ liệu đã chọn (lưu lại giữa các lần mở app).
    Lần đầu (chưa có file cấu hình) sẽ tự quét thư mục data/ để gợi ý sẵn.
    Nguồn nào có thư mục tương ứng trong DuLieuGTCC thì luôn tự lấy từ đó
    (apply_auto_sources)."""
    if DATA_SOURCES_FILE.exists():
        saved = json.loads(DATA_SOURCES_FILE.read_text(encoding="utf-8"))
    else:
        saved = _scan_default_sources()
    for key in ("bien_che_files", "lich_hoc_files", "ket_qua_thi_files", "ket_qua_sat_hach_files"):
        saved[key] = [p for p in saved.get(key, []) if Path(p).exists()]
    if saved.get("ket_qua_thi_file") and not Path(saved["ket_qua_thi_file"]).exists():
        saved["ket_qua_thi_file"] = ""
    return apply_auto_sources(saved)


@quyen.chan_khach
def save_data_sources(sources):
    DATA_SOURCES_FILE.write_text(
        json.dumps(sources, ensure_ascii=False, indent=2), encoding="utf-8"
    )


def load_lich_hoc_overrides():
    """Danh sách tên file lịch học đã gán tay theo mã khóa (xem
    LICH_HOC_OVERRIDES_FILE) - việc file đó có tồn tại/khớp được trên máy
    này hay không do attach_files.resolve_lich_hoc_pdf tự kiểm tra (so với
    "lich_hoc_files" của máy này), không lọc ở đây."""
    return _load_json_safe(LICH_HOC_OVERRIDES_FILE)


@quyen.chan_khach
def save_lich_hoc_overrides(data):
    SHARED_DATA_DIR.mkdir(exist_ok=True)
    LICH_HOC_OVERRIDES_FILE.write_text(
        json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8"
    )


@quyen.chan_khach
def set_lich_hoc_override(ma_khoa, ten_file):
    """Gán tay file lịch học (theo TÊN FILE) cho 1 khóa, đăng lên web ngay
    (giống set_ten_gv_override/add_teacher_photo) để máy khác cũng thấy
    ngay, không cần đợi lần "Cập nhật && Đăng lên web" kế tiếp.
    Trả về (ok: bool, message: str)."""
    ok, err = git_publish.sync_from_remote()
    if not ok:
        return False, err

    data = load_lich_hoc_overrides()
    data[ma_khoa] = ten_file
    save_lich_hoc_overrides(data)

    return git_publish.push_public_data(f"Gán file lịch học cho khóa {ma_khoa}: {ten_file}")


# ---------------- QR ----------------
def _load_caption_font(size):
    import os

    from PIL import ImageFont

    windir = os.environ.get("WINDIR", "C:\\Windows")
    for name in ("segoeui.ttf", "arial.ttf"):
        path = os.path.join(windir, "Fonts", name)
        if os.path.exists(path):
            try:
                return ImageFont.truetype(path, size)
            except OSError:
                continue
    return ImageFont.load_default()


def _paste_photo_center(qr_img, photo_path, ratio=0.26):
    """Dán ảnh đại diện giáo viên (cắt tròn, viền trắng) vào chính giữa mã QR.
    Mã QR phải dùng error_correction mức H (30%) để vẫn đọc được khi bị che
    1 phần ở giữa (xem _generate_qr)."""
    from PIL import Image, ImageDraw

    photo = Image.open(photo_path).convert("RGB")
    side = min(photo.size)
    left = (photo.width - side) // 2
    top = (photo.height - side) // 2
    size = int(qr_img.width * ratio)
    photo = photo.crop((left, top, left + side, top + side)).resize(
        (size, size), Image.LANCZOS
    )

    mask = Image.new("L", (size, size), 0)
    ImageDraw.Draw(mask).ellipse((0, 0, size, size), fill=255)

    border = max(size // 12, 4)
    badge_size = size + border * 2
    badge = Image.new("RGBA", (badge_size, badge_size), (0, 0, 0, 0))
    ImageDraw.Draw(badge).ellipse((0, 0, badge_size, badge_size), fill="white")
    badge.paste(photo, (border, border), mask)

    canvas = qr_img.convert("RGBA")
    x = (canvas.width - badge_size) // 2
    y = (canvas.height - badge_size) // 2
    canvas.paste(badge, (x, y), badge)
    return canvas.convert("RGB")


def _generate_qr(ma_gv, ten):
    """Tạo mã QR (link cố định theo MaGV) kèm tên giáo viên in bên dưới, để
    dễ phân biệt các mã QR đã in. Nếu giáo viên đã có ảnh đại diện, dán ảnh
    (cắt tròn) vào chính giữa mã QR cho đẹp - dùng error_correction mức H để
    mã QR vẫn đọc được dù bị che giữa."""
    import qrcode
    from qrcode.constants import ERROR_CORRECT_H
    from PIL import Image, ImageDraw

    QR_DIR.mkdir(exist_ok=True)
    url = f"{BASE_URL}?id={ma_gv}"
    qr = qrcode.QRCode(error_correction=ERROR_CORRECT_H, border=2)
    qr.add_data(url)
    qr.make(fit=True)
    qr_img = qr.make_image(fill_color="black", back_color="white").convert("RGB")

    photo_path = teacher_photo_path(ma_gv)
    if photo_path:
        qr_img = _paste_photo_center(qr_img, photo_path)

    font = _load_caption_font(20)
    caption_h = 34
    canvas = Image.new("RGB", (qr_img.width, qr_img.height + caption_h), "white")
    canvas.paste(qr_img, (0, 0))
    draw = ImageDraw.Draw(canvas)
    bbox = draw.textbbox((0, 0), ten, font=font)
    text_w, text_h = bbox[2] - bbox[0], bbox[3] - bbox[1]
    x = max((canvas.width - text_w) // 2, 0)
    y = qr_img.height + max((caption_h - text_h) // 2, 0)
    draw.text((x, y), ten, fill="black", font=font)
    canvas.save(QR_DIR / f"{ma_gv}.png")


def _load_qr_captions():
    if QR_CAPTIONS_FILE.exists():
        return json.loads(QR_CAPTIONS_FILE.read_text(encoding="utf-8"))
    return {}


def _save_qr_captions(captions):
    QR_CAPTIONS_FILE.write_text(
        json.dumps(captions, ensure_ascii=False, indent=2), encoding="utf-8"
    )


def _copy_public_file(src_path, rel_subdir, dest_stem):
    """Copy 1 file gốc vào docs/files/<rel_subdir>/<dest_stem><ext>.
    Trả về đường dẫn tương đối (vd "files/xe/43A38936.docx") để nhúng vào
    public_data.json, hoặc None nếu src_path rỗng."""
    if not src_path:
        return None
    dest_dir = FILES_OUT_DIR / rel_subdir
    dest_dir.mkdir(parents=True, exist_ok=True)
    dest_path = dest_dir / f"{dest_stem}{src_path.suffix.lower()}"
    shutil.copyfile(src_path, dest_path)
    return f"files/{rel_subdir}/{dest_path.name}"


def _is_bao_luu(ghi_chu):
    """So khớp ghi chú học viên với "Bảo lưu", không phân biệt hoa/thường
    hay có dấu/không dấu (vd "bao luu", "BẢO LƯU", "Bảo Lưu" đều khớp)."""
    text = unicodedata.normalize("NFD", ghi_chu or "")
    text = "".join(c for c in text if unicodedata.category(c) != "Mn")
    text = text.replace("đ", "d").replace("Đ", "D")
    text = " ".join(text.split()).strip().upper()
    return text == "BAO LUU"


@quyen.chan_khach
def run_pipeline(sources=None):
    """Chạy toàn bộ pipeline theo data_sources.json (hoặc sources truyền vào).
    Trả về dict kết quả để hiển thị cho người dùng."""
    if sources is None:
        sources = load_data_sources()

    bien_che_files = sources.get("bien_che_files") or []
    if not bien_che_files:
        raise FileNotFoundError(
            "Chưa chọn file Excel 'BIÊN CHẾ XE KHÓA ...' nào."
        )
    for p in bien_che_files:
        if not Path(p).exists():
            raise FileNotFoundError(f"Không tìm thấy file Excel: {p}")

    dsgv_file = sources.get("dsgv_file") or ""
    if not dsgv_file or not Path(dsgv_file).exists():
        raise FileNotFoundError(
            "Chưa chọn file danh sách giáo viên (DSGV_*.xml). File này là "
            "nguồn mã QR chính thức cho giáo viên, bắt buộc phải có."
        )

    # Kết quả thi tốt nghiệp: có thể nhiều file (vd mỗi năm 1 file) - gộp
    # lại, file sau (theo tên) ghi đè file trước nếu trùng học viên.
    ket_qua_thi_files = list(sources.get("ket_qua_thi_files") or [])
    if not ket_qua_thi_files and sources.get("ket_qua_thi_file"):
        ket_qua_thi_files = [sources["ket_qua_thi_file"]]
    ket_qua_thi = {}
    for f in ket_qua_thi_files:
        if f and Path(f).exists():
            ket_qua_thi.update(convert_excel_to_json.load_ket_qua_thi(f))

    # Đồng bộ với bản mới nhất trên GitHub trước khi xây lại docs/ - để biết
    # ảnh/dữ liệu mà máy khác vừa đăng (xem phần backup anh_file dưới), tránh
    # pipeline này ghi đè mất chúng.
    ok, err = git_publish.sync_from_remote()
    if not ok:
        raise RuntimeError(err)

    data_json_path = APP_DIR / "data.json"
    data, overwritten = convert_excel_to_json.build_data(bien_che_files, ket_qua_thi=ket_qua_thi)

    warnings = []

    # Khóa nào Excel không ghi ngày bắt đầu/kết thúc thì dùng tạm ngày đã
    # gán tay (xem tab PHÂN XE - nút "Xem chi tiết...", set_ngay_hoc_overrides_bulk)
    # - Excel luôn ưu tiên hơn, sửa đúng Excel thì ghi đè lại override này.
    apply_ngay_hoc_overrides_fallback(data["courses"])

    # Khóa nào sau khi áp override vẫn còn thiếu ngày thì báo cảnh báo luôn,
    # kèm lý do cụ thể (không tìm thấy sheet / không tìm thấy dòng mã khóa /
    # dữ liệu "Thời gian" sai format - xem convert_excel_to_json._find_period)
    # để người dùng biết chính xác cần sửa gì trong file Excel.
    for c in data["courses"]:
        if not c.get("tu_ngay") or not c.get("den_ngay"):
            ly_do = c.get("ngay_ly_do") or "Không lấy được ngày bắt đầu/kết thúc."
            warnings.append({
                "label": "Thiếu ngày bắt đầu/kết thúc",
                "file": c.get("source_file", ""),
                "file_path": c.get("source_file_path", ""),
                "vi_tri": c.get("ngay_vi_tri", ""),
                "noi_dung": (
                    f"Khóa {c['ma_khoa']}: {ly_do} Có thể gán tay ở tab "
                    "PHÂN XE - \"Xem chi tiết...\" trong lúc chờ sửa Excel."
                ),
            })

    data_json_path.write_text(
        json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8"
    )

    model = DataModel(data_json_path)
    dsgv = roster_xml.parse_dsgv(dsgv_file)
    dsgv_file_name = Path(dsgv_file).name

    dsxtl_file = sources.get("dsxtl_file") or ""
    dsxtl = roster_xml.parse_dsxtl(dsxtl_file) if dsxtl_file and Path(dsxtl_file).exists() else {}
    dsxtl_plates = {attach_files.normalize_plate(p) for p in dsxtl}
    dsxtl_file_name = Path(dsxtl_file).name if dsxtl_file else ""

    lich_hoc_files = sources.get("lich_hoc_files") or []
    lich_hoc_overrides = load_lich_hoc_overrides()
    ho_so_folder = sources.get("ho_so_folder") or ""
    xe_extra = load_xe_extra()
    ten_gv_overrides = load_ten_gv_overrides()

    name_to_magv = {attach_files.normalize_name(rec["ten"]): magv for magv, rec in dsgv.items()}

    # Sao lưu ảnh đại diện giáo viên ĐÃ ĐĂNG trước khi xoá sạch docs/files/ -
    # để không mất ảnh của giáo viên mà máy này không có file ảnh gốc cục bộ
    # (anh_gv/<MaGV>.jpg - vd ảnh do máy khác thêm trực tiếp lên web, máy này
    # chưa từng tải ảnh gốc về). Đã sync_from_remote() ở trên nên đây là bản
    # mới nhất.
    prev_anh_file_bytes = {}
    for ma_gv, rec in _load_public_data().get("teachers", {}).items():
        anh_file = rec.get("anh_file")
        src = DOCS_DIR / anh_file if anh_file else None
        if src and src.exists():
            prev_anh_file_bytes[ma_gv] = src.read_bytes()

    # Dọn sạch file public cũ (PDF/Word) trước khi gắn lại cho đúng danh sách
    # giáo viên/khóa đang active hiện tại (tránh file cũ của khóa/giáo viên
    # không còn dạy nằm lại trên web public).
    shutil.rmtree(FILES_OUT_DIR, ignore_errors=True)

    lich_hoc_pdf_cache = {}  # ma_khoa -> rel path (hoặc None), tránh copy trùng
    teaching_now = {}  # ma_gv -> [khoa...]
    cap_xang_courses = {}  # ma_khoa -> {..., "groups": [...]} - xem CAP_XANG_DATA_FILE
    teacher_phone = {}  # ma_gv -> SĐT (lấy từ cột SĐT trong Excel biên chế xe,
    # khóa nào có nhập trước thì lấy khóa đó) - hiện ở mục "Thông tin giáo
    # viên", không còn hiện riêng trong từng khóa (mục "Xe tập lái") nữa.

    for c in model.all_courses():
        # Cảnh báo dữ liệu (tên GV/biển số không khớp) phải kiểm tra ở TẤT CẢ
        # khóa, kể cả khóa đã đào tạo xong/chưa bắt đầu - chỉ phần hồ sơ công
        # khai trên web (teaching_now, lịch học PDF...) mới giới hạn khóa
        # "Đang đào tạo" (is_active phía dưới), để không bỏ sót lỗi dữ liệu
        # của khóa cũ chỉ vì khóa đó không còn hiển thị công khai.
        is_active = model.status_of(c) == "Đang đào tạo"
        ma_khoa = c["ma_khoa"]
        lop = c.get("lop", "")
        if is_active and ma_khoa not in lich_hoc_pdf_cache:
            src = attach_files.resolve_lich_hoc_pdf(ma_khoa, lop, lich_hoc_files, lich_hoc_overrides)
            lich_hoc_pdf_cache[ma_khoa] = _copy_public_file(src, "lich_hoc", ma_khoa or lop)
        lich_hoc_pdf = lich_hoc_pdf_cache.get(ma_khoa) if is_active else None

        for g in c.get("groups", []):
            name = g.get("giao_vien")
            if not name:
                continue
            ma_gv = name_to_magv.get(attach_files.normalize_name(name))
            if not ma_gv:
                # Đã có người xử lý tay trước đó (xem set_ten_gv_override) -
                # áp dụng luôn, không báo lại.
                override = ten_gv_overrides.get(name)
                if override == "ignore":
                    continue
                if override and override in dsgv:
                    ma_gv = override
            if not ma_gv:
                # Không khớp hệt - thử nhận diện tên viết tắt (vd "Trần N. Đ.
                # Phương" -> "Trần Ngô Đông Phương") trước khi báo không khớp.
                candidates = attach_files.find_teacher_candidates(name, dsgv)
                if len(candidates) == 1:
                    ma_gv, ten_day_du = candidates[0]
                    warnings.append({
                        "label": "Tên viết tắt tự nhận diện",
                        "file": c.get("source_file", ""),
                        "file_path": c.get("source_file_path", ""),
                        "vi_tri": g.get("cell_ref", ""),
                        "noi_dung": f"'{name}' → '{ten_day_du}' (khóa {ma_khoa}) - nên sửa Excel cho đúng chính tả.",
                        "ten_goc": name,
                    })
                elif candidates:
                    goi_y = "; ".join(f"'{ten}'" for _, ten in candidates)
                    warnings.append({
                        "label": "Tên giáo viên khớp mơ hồ",
                        "file": c.get("source_file", ""),
                        "file_path": c.get("source_file_path", ""),
                        "vi_tri": g.get("cell_ref", ""),
                        "noi_dung": f"'{name}' (khóa {ma_khoa}) khớp mơ hồ với nhiều giáo viên: {goi_y}.",
                        "ten_goc": name,
                    })
                    continue
                else:
                    warnings.append({
                        "label": "Tên giáo viên không khớp",
                        "file": c.get("source_file", ""),
                        "file_path": c.get("source_file_path", ""),
                        "vi_tri": g.get("cell_ref", ""),
                        "noi_dung": f"'{name}' (khóa {ma_khoa}) không khớp danh sách giáo viên trong '{dsgv_file_name}'.",
                        "ten_goc": name,
                    })
                    continue

            # Ghi lại tên ĐẦY ĐỦ (DSGV) ngay vào data.json - không chỉ dùng
            # tạm lúc chạy app, để máy khác mở data.json này (vd release gửi
            # khách) vẫn hiện đúng tên dù máy đó KHÔNG đọc được dsgv_file
            # (đường dẫn tuyệt đối riêng của máy build, xem data_sources.json).
            g["giao_vien"] = dsgv[ma_gv]["ten"]

            hoc_vien = g.get("hoc_vien", [])
            xe = g.get("xe", "")
            if dsxtl_plates and xe and attach_files.normalize_plate(xe) not in dsxtl_plates:
                warnings.append({
                    "label": "Biển số không khớp DSXTL",
                    "file": c.get("source_file", ""),
                    "file_path": c.get("source_file_path", ""),
                    "vi_tri": g.get("cell_ref", ""),
                    "noi_dung": f"Biển số '{xe}' (GV {name}, khóa {ma_khoa}) không có trong '{dsxtl_file_name}'.",
                })

            so_hoc_vien_dem = sum(
                1 for hv in hoc_vien if not _is_bao_luu((hv.get("ghi_chu") or "").strip())
            )

            cap_xang_courses.setdefault(ma_khoa, {
                "ma_khoa": ma_khoa,
                "lop": lop,
                "tu_ngay": c.get("tu_ngay", ""),
                "den_ngay": c.get("den_ngay", ""),
                "groups": [],
            })["groups"].append({
                "giao_vien": dsgv[ma_gv]["ten"],
                "xe": xe,
                "ca": g.get("ca", ""),
                "so_hoc_vien": so_hoc_vien_dem,
            })

            if not is_active:
                # Khóa đã xong/chưa bắt đầu - đã kiểm tra cảnh báo xong, không
                # đưa vào hồ sơ công khai "đang dạy" trên web.
                continue

            giay_to_xe_link = xe_extra.get(attach_files.normalize_plate(xe), {}).get("link") or None

            sdt = g.get("sdt", "")
            if sdt and ma_gv not in teacher_phone:
                teacher_phone[ma_gv] = sdt

            hoc_vien_display = []
            for hv in hoc_vien:
                ghi_chu = (hv.get("ghi_chu") or "").strip()
                ten_hv = f"{hv['ho_ten']} ({ghi_chu})" if ghi_chu else hv["ho_ten"]
                hoc_vien_display.append(
                    {
                        "ten": ten_hv,
                        # Chỉ công khai kết quả thi (Đạt/chưa) + ngày tốt nghiệp -
                        # KHÔNG đưa CMND/ngày sinh/địa chỉ học viên lên web public.
                        "ket_qua_thi": hv.get("ket_qua_thi", ""),
                        "ngay_tot_nghiep": hv.get("ngay_tot_nghiep", ""),
                    }
                )

            teaching_now.setdefault(ma_gv, []).append(
                {
                    "ma_khoa": ma_khoa,
                    "lop": lop,
                    "ca": g.get("ca", ""),  # "Ca 1"/"Ca 2" - 1 GV dạy nhiều ca cùng
                    # khóa/xe thì mỗi ca vẫn là 1 thẻ riêng ở gv.html (title.
                    # textContent), không có "ca" thì 2 thẻ giống hệt nhau,
                    # không phân biệt được (xem gv.html dòng gần "Khóa ${k.ma_khoa}").
                    "tu_ngay": c.get("tu_ngay", ""),
                    "den_ngay": c.get("den_ngay", ""),
                    "xe": xe,
                    "so_hoc_vien": so_hoc_vien_dem,
                    "hoc_vien": hoc_vien_display,
                    "lich_hoc_pdf": lich_hoc_pdf,
                    "giay_to_xe_link": giay_to_xe_link,
                }
            )

    # Ghi lại data.json với tên giáo viên đã thay bằng tên DSGV (xem "Ghi lại
    # tên ĐẦY ĐỦ..." phía trên) - data["courses"] vẫn là bản tên thô lúc nãy,
    # model.courses mới là bản đã thay.
    data["courses"] = model.courses
    data_json_path.write_text(
        json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8"
    )

    DOCS_DIR.mkdir(exist_ok=True)
    QR_DIR.mkdir(exist_ok=True)
    existing_qr = {f.stem for f in QR_DIR.glob("*.png")}
    qr_captions = _load_qr_captions()
    giao_vien_moi = []
    giao_vien_doi_ten = []

    teachers_out = {}
    for ma_gv, rec in dsgv.items():
        ho_so_src = attach_files.find_ho_so_gv(rec["ten"], ho_so_folder)
        ho_so_file = _copy_public_file(ho_so_src, "ho_so_gv", ma_gv)
        anh_src = PHOTOS_DIR / f"{ma_gv}.jpg"
        if anh_src.exists():
            anh_file = _copy_public_file(anh_src, ANH_GV_SUBDIR, ma_gv)
        elif ma_gv in prev_anh_file_bytes:
            # Không có ảnh gốc cục bộ trên máy này nhưng đã có ảnh đăng từ
            # trước (xem backup phía trên) - giữ lại, không xoá mất.
            dest_dir = FILES_OUT_DIR / ANH_GV_SUBDIR
            dest_dir.mkdir(parents=True, exist_ok=True)
            (dest_dir / f"{ma_gv}.jpg").write_bytes(prev_anh_file_bytes[ma_gv])
            anh_file = f"files/{ANH_GV_SUBDIR}/{ma_gv}.jpg"
        else:
            anh_file = None
        teachers_out[ma_gv] = {
            "ten": rec["ten"],
            "dien_thoai": teacher_phone.get(ma_gv) or rec.get("dien_thoai", ""),
            "ngay_sinh": rec.get("ngay_sinh", ""),
            "dia_chi": rec.get("dia_chi", ""),
            "hang_lai_xe": get_hang_lai_xe(ma_gv),
            "khoa_dang_day": teaching_now.get(ma_gv, []),
            "ho_so_file": ho_so_file,
            "anh_file": anh_file,
        }
        if ma_gv not in existing_qr:
            _generate_qr(ma_gv, rec["ten"])
            qr_captions[ma_gv] = rec["ten"]
            giao_vien_moi.append((rec["ten"], ma_gv))
        else:
            ten_cu = qr_captions.get(ma_gv)
            if ten_cu is None:
                # QR có từ trước khi có cơ chế theo dõi tên - coi như đang khớp,
                # không cần tạo lại.
                qr_captions[ma_gv] = rec["ten"]
            elif ten_cu != rec["ten"]:
                _generate_qr(ma_gv, rec["ten"])
                giao_vien_doi_ten.append((ten_cu, rec["ten"], ma_gv))
                qr_captions[ma_gv] = rec["ten"]

    _save_qr_captions(qr_captions)

    app_settings = load_app_settings()
    ho_so_password = (app_settings.get("ho_so_password") or "").strip()
    ho_so_password_hash = (
        hashlib.sha256(ho_so_password.encode("utf-8")).hexdigest()
        if ho_so_password
        else None
    )

    out = {
        "generated_at": model.generated_at,
        "teachers": teachers_out,
        "ho_so_password_hash": ho_so_password_hash,
    }
    PUBLIC_DATA_FILE.write_text(
        json.dumps(out, ensure_ascii=False, indent=2), encoding="utf-8"
    )

    cap_xang_out = {
        "generated_at": model.generated_at,
        # Toàn bộ tên giáo viên trong DSGV (kể cả giáo viên hiện KHÔNG có
        # khóa/xe nào trong "courses" bên dưới) - để app cấp xăng hiện đủ
        # giáo viên trong ô chọn, giống DANH SÁCH GIÁO VIÊN bên app này.
        "teachers": sorted(rec["ten"] for rec in dsgv.values() if rec.get("ten")),
        "courses": list(cap_xang_courses.values()),
    }
    CAP_XANG_DATA_FILE.write_text(
        json.dumps(cap_xang_out, ensure_ascii=False, indent=2), encoding="utf-8"
    )

    return {
        "so_giao_vien": len(teachers_out),
        "giao_vien_moi": giao_vien_moi,
        "giao_vien_doi_ten": giao_vien_doi_ten,
        "generated_at": model.generated_at,
        "ma_khoa_trung": overwritten,
        "so_file_excel": len(bien_che_files),
        "canh_bao": warnings,
        # Danh sách (mã GV, tên) từ DSGV - để hộp thoại cảnh báo cho người
        # dùng chọn "đây là tên viết tắt của giáo viên nào" (xem
        # tab_cap_nhat_web.py _PublishResultDialog).
        "dsgv_teachers": sorted(
            ((ma_gv, rec["ten"]) for ma_gv, rec in dsgv.items()),
            key=lambda x: attach_files.given_name_sort_key(x[1]),
        ),
    }


# ---------------- ảnh đại diện giáo viên ----------------
# Thêm/xóa ảnh không cần chạy lại toàn bộ pipeline - sửa trực tiếp
# docs/public_data.json + docs/files/anh_gv rồi đăng (git push) ngay. Ảnh
# gốc (đã resize) còn giữ ở PHOTOS_DIR để lần "Cập nhật && Đăng lên web"
# sau vẫn tự copy lại đúng ảnh này (run_pipeline xóa sạch docs/files/ mỗi
# lần chạy, xem shutil.rmtree ở trên).
def _load_public_data():
    if PUBLIC_DATA_FILE.exists():
        return json.loads(PUBLIC_DATA_FILE.read_text(encoding="utf-8"))
    return {"generated_at": "", "teachers": {}, "ho_so_password_hash": None}


def _save_public_data(data):
    DOCS_DIR.mkdir(exist_ok=True)
    PUBLIC_DATA_FILE.write_text(
        json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8"
    )


def _save_resized_photo(src_path, dest_path, max_dim=1000):
    from PIL import Image

    dest_path.parent.mkdir(parents=True, exist_ok=True)
    img = Image.open(src_path).convert("RGB")
    if max(img.size) > max_dim:
        img.thumbnail((max_dim, max_dim), Image.LANCZOS)
    img.save(dest_path, "JPEG", quality=85)


def teacher_photo_path(ma_gv):
    """Đường dẫn ảnh local hiện tại của 1 giáo viên (None nếu chưa có ảnh).
    Nếu máy này chưa có ảnh gốc cục bộ (anh_gv/ - không đưa lên git) nhưng
    máy khác đã thêm ảnh này rồi đăng lên web (docs/files/anh_gv - CÓ đưa
    lên git, đã kéo về qua sync_from_remote trước khi gọi hàm này) thì tự
    chép bản public đó về làm ảnh gốc cục bộ luôn - để máy này xem được
    trong app và dùng dán ảnh vào QR/thẻ, không cần máy kia gửi ảnh riêng."""
    path = PHOTOS_DIR / f"{ma_gv}.jpg"
    if path.exists():
        return path
    rec = _load_public_data().get("teachers", {}).get(ma_gv)
    anh_file = rec.get("anh_file") if rec else None
    if not anh_file:
        return None
    src = DOCS_DIR / anh_file
    if not src.exists():
        return None
    PHOTOS_DIR.mkdir(exist_ok=True)
    shutil.copy2(src, path)
    return path


@quyen.chan_khach
def add_teacher_photo(ma_gv, ten, src_path):
    """Thêm/đổi ảnh đại diện 1 giáo viên và đăng ngay lên web.
    Trả về (ok: bool, message: str)."""
    # Đồng bộ với bản mới nhất trên GitHub trước khi sửa - để không vô tình
    # đọc/ghi đè lên dữ liệu mà máy khác vừa đăng (vd thêm ảnh giáo viên khác).
    ok, err = git_publish.sync_from_remote()
    if not ok:
        return False, err

    PHOTOS_DIR.mkdir(exist_ok=True)
    local_path = PHOTOS_DIR / f"{ma_gv}.jpg"
    _save_resized_photo(src_path, local_path)

    rel_path = _copy_public_file(local_path, ANH_GV_SUBDIR, ma_gv)
    _generate_qr(ma_gv, ten)  # vẽ lại QR, dán ảnh mới vào giữa

    data = _load_public_data()
    teachers = data.setdefault("teachers", {})
    rec = teachers.setdefault(ma_gv, {"ten": ten, "khoa_dang_day": [], "ho_so_file": None})
    rec["anh_file"] = rel_path
    _save_public_data(data)

    return git_publish.push_public_data(f"Thêm ảnh giáo viên {ten} ({ma_gv})")


@quyen.chan_khach
def remove_teacher_photo(ma_gv, ten):
    """Xóa ảnh đại diện 1 giáo viên (local + public) và đăng ngay lên web.
    Trả về (ok: bool, message: str)."""
    # Đồng bộ với bản mới nhất trên GitHub trước khi sửa (xem add_teacher_photo).
    ok, err = git_publish.sync_from_remote()
    if not ok:
        return False, err

    local_path = PHOTOS_DIR / f"{ma_gv}.jpg"
    if local_path.exists():
        local_path.unlink()
    public_path = FILES_OUT_DIR / ANH_GV_SUBDIR / f"{ma_gv}.jpg"
    if public_path.exists():
        public_path.unlink()
    if (QR_DIR / f"{ma_gv}.png").exists():
        _generate_qr(ma_gv, ten)  # vẽ lại QR không còn ảnh giữa

    data = _load_public_data()
    teachers = data.get("teachers", {})
    if ma_gv in teachers:
        teachers[ma_gv]["anh_file"] = None
        _save_public_data(data)

    return git_publish.push_public_data(f"Xóa ảnh giáo viên {ten} ({ma_gv})")


# ---------------- thẻ (phù hiệu) giáo viên dạy lái xe ----------------
# Chỉ in ấn cục bộ (không đăng lên web) - ảnh + hạng lái xe dạy lấy từ
# anh_gv/ và giao_vien_extra.json, KHÔNG đọc trực tiếp từ DSGV/DSXTL.
def build_card_data(ma_gv, rec, hang_override=None):
    """Dựng teacher_card.CardData cho 1 giáo viên (rec như roster_xml.parse_dsgv
    trả về). `hang_override` dùng để xem trước hạng chưa lưu (xem
    render_teacher_card_preview) - None thì lấy hạng đã lưu trong
    giao_vien_extra.json."""
    import teacher_card

    settings = load_app_settings()
    hang = hang_override
    if hang is None:
        hang = load_giao_vien_extra().get(ma_gv, {}).get("hang", "")

    return teacher_card.CardData(
        ma_gv=ma_gv,
        ten=rec.get("ten", ""),
        hang=hang,
        photo_path=teacher_photo_path(ma_gv),
        org_line1=settings.get("the_org_line1", ""),
        org_line2=settings.get("the_org_line2", ""),
        url=f"{BASE_URL}?id={ma_gv}",
        ngay_sinh=rec.get("ngay_sinh", ""),
        dia_chi=rec.get("dia_chi", ""),
        show_photo_in_qr=get_qr_show_photo(),
    )


def render_teacher_card_preview(ma_gv, rec, hang_override=None):
    """Vẽ thẻ (ảnh PIL) của 1 giáo viên để xem trước trong app - không xuất
    file. Dùng chung logic/toạ độ với export_teacher_cards (teacher_card.py)."""
    import teacher_card

    return teacher_card.generate_card_image(build_card_data(ma_gv, rec, hang_override))


def export_teacher_cards(teachers, output_path):
    """teachers: list (ma_gv, rec) với rec là dict như roster_xml.parse_dsgv
    trả về (ít nhất có "ten", có thể kèm "ngay_sinh"/"dia_chi"). Xuất file
    PDF "Phù hiệu giáo viên dạy lái xe" (Mẫu số 01), tối đa 8 thẻ/trang.
    Trả về số trang đã xuất."""
    import teacher_card

    items = [build_card_data(ma_gv, rec) for ma_gv, rec in teachers]
    return teacher_card.generate_cards_pdf(items, output_path)
