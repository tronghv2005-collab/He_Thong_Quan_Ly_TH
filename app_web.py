import streamlit as st
import pandas as pd
import numpy as np
from datetime import datetime, date
import calendar
import os
import hashlib
import shutil
import uuid
import time
import inspect

# Import trực tiếp module_giaoviec và các module báo cáo
import module_giaoviec

try:
    import BC_th as bc
except ImportError:
    bc = None

try:
    import BC_NHNN
except ImportError:
    BC_NHNN = None

try:
    import BC_ATM
except ImportError:
    BC_ATM = None

try:
    import giao_dich_lon
except ImportError:
    giao_dich_lon = None

try:
    import bc_xnk
except ImportError:
    bc_xnk = None

try:
    import nhapdknoplinh
except ImportError:
    nhapdknoplinh = None

try:
    import quanlyloi
except ImportError:
    quanlyloi = None

try:
    from sla_report import show_sla_report_page
except ImportError:
    show_sla_report_page = None

try:
    import kpi_module
except ImportError:
    kpi_module = None

try:
    import bao_cao_word_module as bc_word
except ImportError:
    bc_word = None

try:
    import nhap_tien_moi
except ImportError:
    nhap_tien_moi = None


# ==================== CẤU HÌNH UPLOAD CHO FILE DUNG LƯỢNG LỚN ====================
def _configure_large_upload_limit(max_mb=512):
    try:
        current_limit = st.get_option("server.maxUploadSize")
        if current_limit is None or current_limit < max_mb:
            st.set_option("server.maxUploadSize", max_mb)
    except Exception:
        pass


_configure_large_upload_limit(max_mb=512)


# ==================== ĐỊNH NGHĨA THƯ MỤC DÙNG CHUNG ====================
BASE_DIR = os.path.dirname(os.path.abspath(__file__))
SHARED_DATA_DIR = os.path.join(BASE_DIR, "data_source")
UPLOAD_ROOT_DIR = os.path.join(SHARED_DATA_DIR, "_uploaded_session")
PENDING_SYNC_DIR = os.path.join(SHARED_DATA_DIR, "_pending_sync")
OUTPUT_DIR = os.path.join(BASE_DIR, "templates")
VANBAN_LUU_DIR = os.path.join(OUTPUT_DIR, "van_ban_ket_luan")

os.makedirs(SHARED_DATA_DIR, exist_ok=True)
os.makedirs(UPLOAD_ROOT_DIR, exist_ok=True)
os.makedirs(PENDING_SYNC_DIR, exist_ok=True)
os.makedirs(OUTPUT_DIR, exist_ok=True)
os.makedirs(VANBAN_LUU_DIR, exist_ok=True)

# Ánh xạ chính xác các file thuộc data_source theo từng chức năng/báo cáo
REPORT_REQUIRED_FILES = {
    "📋 Quản Trị Kết Luận & Giao Việc": [
        "Thamso_daumuc_congviec-v2.xlsx",
        "Thamso_daumuc_congviec.xlsx",
        "Thamso_canbo.xlsx",
    ],
    "Báo Cáo Tổng Hợp (Tiếp Quỹ & Thu Gom)": [
        "Ds_TiepQuyThuGom.xlsx",
        "Ds_Noplinhkhac.xlsx",
    ],
    "Báo Cáo Nộp Lĩnh NHNN (Ds_NopLinhNHNN)": [
        "Ds_NopLinhNHNN.xlsx",
    ],
    "Báo Cáo Hoạt Động ATM (BC_atm)": [
        "BC_nhatkygiaodich.xlsx",
    ],
    "Báo Cáo XNK Theo Loại Tiền & Đối Tác": [
        "xnk_2026.xlsx",
    ],
    "Giao Dịch Phát Sinh Lớn (Ds_TiepQuyThuGom)": [
        "Ds_TiepQuyThuGom.xlsx",
    ],
    "Báo Cáo SLA Kho Quỹ": [
        "Ds_TiepQuyThuGom.xlsx",
        "QLNT.xlsx",
    ],
    "Báo Cáo KPI Cán Bộ": [
        "Ds_TiepQuyThuGom.xlsx",
        "Ds_Noplinhkhac.xlsx",
        "Ds_NopLinhNHNN.xlsx",
        "atm.xlsx",
        "kiemdem.xlsx",
    ],
}

ALL_DATA_SOURCE_FILES = sorted(
    {fname for flist in REPORT_REQUIRED_FILES.values() for fname in flist}
)


# ==================== CẦU NỐI ĐỌC / GHI GOOGLE SHEETS (4 FILE) ====================
GSHEET_SECRET_MAP = {
    "ds_giaodichtienmoi": "SHEET_ID_ds_gdtm",
    "ds+giaodichtienmoi": "SHEET_ID_ds_gdtm",
    "ds_gdtm": "SHEET_ID_ds_gdtm",
    "gl_tienmo": "SHEET_ID_TIENMO",
    "ds_loi": "SHEET_ID_DS_LOI",
    "ds_dangkynoplinh": "SHEET_ID_DANGKYNOPLINH",
    "ds_ketluangiaoviec": "SHEET_ID_KETLUANGIAOVIEC",
}


_ORIG_READ_EXCEL = pd.read_excel
_ORIG_TO_EXCEL = pd.DataFrame.to_excel
_GSHEET_BRIDGE_INSTALLED = False


@st.cache_resource
def _get_gsheet_client():
    import gspread
    from google.oauth2.service_account import Credentials

    scopes = [
        "https://www.googleapis.com/auth/spreadsheets",
        "https://www.googleapis.com/auth/drive",
    ]
    creds = Credentials.from_service_account_info(
        dict(st.secrets["gcp_service_account"]), scopes=scopes
    )
    return gspread.authorize(creds)


def _resolve_gsheet_secret_key(path_or_buf):
    if not isinstance(path_or_buf, (str, os.PathLike)):
        return None
    stem = os.path.splitext(os.path.basename(str(path_or_buf)))[0].strip().lower()
    key = GSHEET_SECRET_MAP.get(stem)
    if key and key in st.secrets:
        return key
    if stem in ("ds_giaodichtienmoi", "ds+giaodichtienmoi", "ds_gdtm") and "SHEET_ID_GIAODICHTIENMOI" in st.secrets:
        return "SHEET_ID_GIAODICHTIENMOI"
    return None


def _gs_read_excel(io, sheet_name=0, *args, **kwargs):
    secret_key = _resolve_gsheet_secret_key(io)
    if not secret_key:
        return _ORIG_READ_EXCEL(io, sheet_name=sheet_name, *args, **kwargs)

    sh = _get_gsheet_client().open_by_key(st.secrets[secret_key])
    ws = sh.worksheet(sheet_name) if isinstance(sheet_name, str) else sh.sheet1
    values = ws.get_all_values()
    if not values:
        return pd.DataFrame()
    return pd.DataFrame(values[1:], columns=values[0])


def _gs_to_excel(self, excel_writer, sheet_name="Sheet1", index=True, *args, **kwargs):
    secret_key = _resolve_gsheet_secret_key(excel_writer)
    if not secret_key:
        return _ORIG_TO_EXCEL(self, excel_writer, sheet_name=sheet_name, index=index, *args, **kwargs)

    sh = _get_gsheet_client().open_by_key(st.secrets[secret_key])
    ws = sh.worksheet(sheet_name) if isinstance(sheet_name, str) else sh.sheet1

    df_out = self.reset_index() if index else self.copy()
    df_clean = df_out.fillna("").astype(str)
    ws.clear()
    ws.update(values=[df_clean.columns.tolist()] + df_clean.values.tolist(), range_name="A1")


def install_gsheet_excel_bridge():
    global _GSHEET_BRIDGE_INSTALLED
    if _GSHEET_BRIDGE_INSTALLED:
        return
    try:
        if "gcp_service_account" not in st.secrets:
            return
    except Exception:
        return

    pd.read_excel = _gs_read_excel
    pd.DataFrame.to_excel = _gs_to_excel
    _GSHEET_BRIDGE_INSTALLED = True


def get_session_upload_dir():
    if "upload_session_id" not in st.session_state:
        st.session_state.upload_session_id = uuid.uuid4().hex[:12]
    s_dir = os.path.join(UPLOAD_ROOT_DIR, st.session_state.upload_session_id)
    os.makedirs(s_dir, exist_ok=True)
    return s_dir


def save_uploaded_stream(uploaded_file, dest_path):
    """Ghi file tải lên theo từng khối (1MB) để tối ưu bộ nhớ với file > 150 MB."""
    os.makedirs(os.path.dirname(dest_path), exist_ok=True)
    uploaded_file.seek(0)
    with open(dest_path, "wb") as f_out:
        shutil.copyfileobj(uploaded_file, f_out, length=1024 * 1024)


def get_data_file_path_with_source(filename, active_data_dir):
    session_dir = get_session_upload_dir()
    uploaded_path = os.path.join(session_dir, filename)
    hub_path = os.path.join(SHARED_DATA_DIR, filename)

    if active_data_dir != SHARED_DATA_DIR:
        candidate = os.path.join(active_data_dir, filename)
        if os.path.exists(candidate):
            return candidate, "Kéo từ máy"
        if os.path.exists(uploaded_path):
            return uploaded_path, "Kéo từ máy"

    return hub_path, "Thư mục HUB"


def get_data_file_path(filename, active_data_dir):
    fpath, _ = get_data_file_path_with_source(filename, active_data_dir)
    return fpath


def build_effective_data_dir(required_files, active_data_dir):
    if active_data_dir == SHARED_DATA_DIR or not required_files:
        return SHARED_DATA_DIR

    session_dir = get_session_upload_dir()
    effective_dir = os.path.join(session_dir, "_active_run")
    os.makedirs(effective_dir, exist_ok=True)

    for old_f in os.listdir(effective_dir):
        old_p = os.path.join(effective_dir, old_f)
        if os.path.isfile(old_p):
            try:
                os.remove(old_p)
            except OSError:
                pass

    for fname in required_files:
        up_file_p = os.path.join(session_dir, fname)
        hub_file_p = os.path.join(SHARED_DATA_DIR, fname)
        src_p = up_file_p if os.path.exists(up_file_p) else hub_file_p
        if os.path.exists(src_p):
            dst_p = os.path.join(effective_dir, fname)
            with open(src_p, "rb") as f_src, open(dst_p, "wb") as f_dst:
                shutil.copyfileobj(f_src, f_dst, length=1024 * 1024)

    return effective_dir


def render_data_source_selector(required_files, report_label=""):
    if "data_source_mode" not in st.session_state:
        st.session_state.data_source_mode = "Thư mục HUB"

    if not required_files:
        return "Thư mục HUB", SHARED_DATA_DIR

    session_dir = get_session_upload_dir()

    st.sidebar.markdown("---")
    st.sidebar.subheader(f"📂 Nguồn dữ liệu: {report_label}")

    mode = st.sidebar.radio(
        "Chọn cách lấy dữ liệu:",
        options=["Thư mục HUB", "Kéo lên từ máy"],
        index=0 if st.session_state.data_source_mode == "Thư mục HUB" else 1,
        key=f"radio_ds_mode_{report_label}",
    )
    st.session_state.data_source_mode = mode

    if mode == "Thư mục HUB":
        st.sidebar.caption("Đang lấy trực tiếp từ thư mục HUB (`data_source`):")
        lines = [f"🏢 `{fname}`" for fname in required_files]
        st.sidebar.markdown("<br>".join(lines), unsafe_allow_html=True)
        return "Thư mục HUB", SHARED_DATA_DIR

    st.sidebar.caption("Kéo thả nhiều file Excel cần cập nhật (file chưa kéo lên sẽ tự lấy từ HUB):")
    uploaded_files = st.sidebar.file_uploader(
        "Kéo thả file Excel vào đây:",
        type=["xlsx", "xls", "xlsm"],
        accept_multiple_files=True,
        key=f"uploader_ds_{report_label}",
    )

    if uploaded_files:
        saved_names = []
        skipped_names = []
        allowed_lower = {f.lower(): f for f in required_files}

        for up_file in uploaded_files:
            up_lower = up_file.name.strip().lower()
            if up_lower in allowed_lower:
                std_name = allowed_lower[up_lower]
                save_path = os.path.join(session_dir, std_name)
                save_uploaded_stream(up_file, save_path)
                saved_names.append(std_name)
            else:
                skipped_names.append(up_file.name)

        if saved_names:
            st.sidebar.success(f"Đã nạp: {', '.join(saved_names)}")
        if skipped_names:
            st.sidebar.warning(f"Bỏ qua file không thuộc báo cáo này: {', '.join(skipped_names)}")

    status_lines = []
    for fname in required_files:
        up_p = os.path.join(session_dir, fname)
        if os.path.exists(up_p):
            sz_mb = os.path.getsize(up_p) / (1024 * 1024)
            status_lines.append(f"📤 `{fname}` → **Kéo từ máy** ({sz_mb:.1f} MB)")
        else:
            status_lines.append(f"🏢 `{fname}` → **Thư mục HUB**")
    st.sidebar.markdown("<br>".join(status_lines), unsafe_allow_html=True)

    if st.sidebar.button("↩️ Xóa file kéo lên (Dùng HUB)", key=f"btn_clear_up_{report_label}", use_container_width=True):
        for fname in required_files:
            up_p = os.path.join(session_dir, fname)
            if os.path.exists(up_p):
                try:
                    os.remove(up_p)
                except OSError:
                    pass
        st.rerun()

    effective_dir = build_effective_data_dir(required_files, session_dir)
    return "Kéo lên từ máy (thiếu tự lấy HUB)", effective_dir


def render_source_file_diagnostics(file_paths_dict):
    for label, fpath in file_paths_dict.items():
        if os.path.exists(fpath):
            sz_mb = os.path.getsize(fpath) / (1024 * 1024)
            mtime = datetime.fromtimestamp(os.path.getmtime(fpath)).strftime("%Y-%m-%d %H:%M:%S")
            st.write(f"📁 **{label}**: `{fpath}` | Dung lượng: **{sz_mb:.2f} MB** | Cập nhật: **{mtime}**")
        else:
            st.warning(f"⚠️ Không tìm thấy **{label}** tại: `{fpath}`")


def format_thousands_table(df_in, round_unit=True):
    if df_in is None or df_in.empty:
        return pd.DataFrame()
    df_fmt = df_in.copy()
    for col in df_fmt.columns:
        num_vals = pd.to_numeric(df_fmt[col], errors="coerce")
        if num_vals.notna().any():
            if round_unit:
                df_fmt[col] = [
                    "{:,.0f}".format(round(float(n))) if pd.notnull(n) else orig
                    for orig, n in zip(df_fmt[col], num_vals)
                ]
            else:
                df_fmt[col] = [
                    "{:,.2f}".format(float(n)) if pd.notnull(n) else orig
                    for orig, n in zip(df_fmt[col], num_vals)
                ]
    return df_fmt


# ==================== HỖ TRỢ CẬP NHẬT & TÌM KIẾM CÁN BỘ ====================
def _normalize_canbo_df_for_admin(df_cb):
    df_out = df_cb.copy()
    df_out.columns = [str(c).strip() for c in df_out.columns]

    if "TenNV" not in df_out.columns:
        col_ten = next(
            (c for c in df_out.columns if "ten" in c.lower().replace("_", "") or "tên" in c.lower().replace("_", "")),
            None,
        )
        df_out["TenNV"] = df_out[col_ten] if col_ten else df_out.get("MaNV", "")

    col_donvi = next(
        (c for c in df_out.columns if c.lower().replace("_", "").replace(" ", "") in ["donvi", "đơnvị", "madonvi"]),
        None,
    )
    if col_donvi and col_donvi != "DonVi":
        df_out.rename(columns={col_donvi: "DonVi"}, inplace=True)
    elif not col_donvi:
        df_out["DonVi"] = ""

    col_coso = next(
        (c for c in df_out.columns if c.lower().replace("_", "").replace(" ", "") in ["coso", "cơsở"]),
        None,
    )
    if col_coso and col_coso != "CoSo":
        df_out.rename(columns={col_coso: "CoSo"}, inplace=True)
    elif not col_coso:
        df_out["CoSo"] = ""

    col_quyen = next(
        (c for c in df_out.columns if c.lower().replace("_", "").replace(" ", "") in ["nhomquyen", "quyen", "quyền"]),
        None,
    )
    if col_quyen and col_quyen != "NhomQuyen":
        df_out.rename(columns={col_quyen: "NhomQuyen"}, inplace=True)
    elif not col_quyen:
        df_out["NhomQuyen"] = "NV"

    if "TrangThai" not in df_out.columns:
        df_out["TrangThai"] = True

    for col in ["MaNV", "TenNV", "CoSo", "NhomQuyen", "DonVi"]:
        if col in df_out.columns:
            df_out[col] = df_out[col].fillna("").astype(str).apply(
                lambda x: "" if x.strip().lower() in ["nan", "none", "nat"] else x.strip()
            )

    return df_out


def _extract_gl_ma_ten_map(base_dir, active_data_dir=None):
    ma_list = []
    ten_list = []
    ten_to_ma = {}

    def _clean_str(val):
        if val is None:
            return ""
        s = str(val).strip()
        return "" if s.lower() in ["nan", "none", "nat"] else s

    candidate_gl_paths = []
    if active_data_dir:
        candidate_gl_paths.append(os.path.join(active_data_dir, "gl_tienmo.xlsx"))
    candidate_gl_paths.append(os.path.join(SHARED_DATA_DIR, "gl_tienmo.xlsx"))
    candidate_gl_paths.append(os.path.join(base_dir, "gl_tienmo.xlsx"))

    gl_path_found = next((p for p in candidate_gl_paths if os.path.exists(p)), None)
    if gl_path_found:
        try:
            df_gl = pd.read_excel(gl_path_found)
            df_gl.columns = [str(c).strip() for c in df_gl.columns]
            col_ma_dv = next(
                (c for c in df_gl.columns if c.upper().replace("_", "").replace(" ", "") in ["MADONVI", "DONVI", "MACOSO", "MA"]),
                None,
            )
            col_ten_dv = next(
                (c for c in df_gl.columns if c.upper().replace("_", "").replace(" ", "") in ["TENDONVI", "TENCOSO", "COSO", "TEN"]),
                None,
            )

            for _, r in df_gl.iterrows():
                ma_val = _clean_str(r[col_ma_dv]) if col_ma_dv else ""
                ten_val = _clean_str(r[col_ten_dv]) if col_ten_dv else ""

                if ma_val and ma_val not in ma_list:
                    ma_list.append(ma_val)
                if ten_val and ten_val not in ten_list:
                    ten_list.append(ten_val)
                if ten_val and ma_val and ten_val not in ten_to_ma:
                    ten_to_ma[ten_val] = ma_val
        except Exception:
            pass

    return ma_list, ten_list, ten_to_ma


def _get_coso_suggestions(base_dir, active_data_dir=None):
    param_dir = os.path.join(base_dir, "parameters")
    suggestions = []

    def _add_name(val):
        s_v = "" if val is None else str(val).strip()
        if s_v and s_v.lower() not in ["nan", "none", "nat"] and s_v not in suggestions:
            suggestions.append(s_v)

    _, gl_ten_list, _ = _extract_gl_ma_ten_map(base_dir, active_data_dir)
    for t in gl_ten_list:
        _add_name(t)

    path_coso = os.path.join(param_dir, "Thamso_coso.xlsx")
    if os.path.exists(path_coso):
        try:
            df_cs = pd.read_excel(path_coso)
            df_cs.columns = [str(c).strip() for c in df_cs.columns]
            for col in df_cs.columns:
                col_l = col.lower().replace("_", "").replace(" ", "")
                if any(k in col_l for k in ["ten", "tên", "coso", "cơsở", "kho", "hub", "chinhanh", "chinhánh"]):
                    if "ma" not in col_l and "mã" not in col_l:
                        for val in df_cs[col].dropna().tolist():
                            _add_name(val)
        except Exception:
            pass

    path_canbo = os.path.join(param_dir, "Thamso_canbo.xlsx")
    if os.path.exists(path_canbo):
        try:
            df_cb_tmp = pd.read_excel(path_canbo, dtype={"MaNV": str})
            df_cb_tmp.columns = [str(c).strip() for c in df_cb_tmp.columns]
            if "CoSo" in df_cb_tmp.columns:
                for val in df_cb_tmp["CoSo"].dropna().tolist():
                    _add_name(val)
        except Exception:
            pass

    for fallback_name in ["Toàn trung tâm", "Cơ sở 1", "Cơ sở 2", "Hub NVC"]:
        _add_name(fallback_name)

    return suggestions


def _get_donvi_suggestions(base_dir, active_data_dir=None):
    param_dir = os.path.join(base_dir, "parameters")
    ma_suggestions = []

    def _add_ma(val):
        s_v = "" if val is None else str(val).strip()
        if s_v and s_v.lower() not in ["nan", "none", "nat"] and s_v not in ma_suggestions:
            ma_suggestions.append(s_v)

    gl_ma_list, _, _ = _extract_gl_ma_ten_map(base_dir, active_data_dir)
    for m in gl_ma_list:
        _add_ma(m)

    path_canbo = os.path.join(param_dir, "Thamso_canbo.xlsx")
    if os.path.exists(path_canbo):
        try:
            df_cb_tmp = pd.read_excel(path_canbo, dtype={"MaNV": str})
            df_cb_tmp.columns = [str(c).strip() for c in df_cb_tmp.columns]
            if "DonVi" in df_cb_tmp.columns:
                for val in df_cb_tmp["DonVi"].dropna().tolist():
                    _add_ma(val)
        except Exception:
            pass

    return ma_suggestions


def _build_canbo_lookup(df_cb, exclude_admin=False):
    ma_list = []
    label_map = {}
    for _, row in df_cb.iterrows():
        ma = str(row.get("MaNV", "")).strip()
        if not ma:
            continue
        if exclude_admin and ma.lower() == "admin":
            continue
        ten = str(row.get("TenNV", "")).strip()
        quyen = str(row.get("NhomQuyen", "")).strip()
        donvi = str(row.get("DonVi", "")).strip()
        meta_parts = [p for p in [quyen, donvi] if p]
        meta_str = f" ({' | '.join(meta_parts)})" if meta_parts else ""
        disp = f"{ma} - {ten}{meta_str}" if ten and ten != ma else f"{ma}{meta_str}"
        ma_list.append(ma)
        label_map[ma] = disp
    return ma_list, label_map


def _filter_ma_by_keyword(ma_list, label_map, keyword):
    kw = str(keyword or "").strip().lower()
    if not kw:
        return ma_list
    filtered = [
        m for m in ma_list
        if kw in m.lower() or kw in str(label_map.get(m, "")).lower()
    ]
    return filtered if filtered else ma_list


# ==================== HỆ THỐNG XÁC THỰC & BẢO MẬT ĐĂNG NHẬP ====================
def hash_password(password):
    return hashlib.sha256(str(password).encode('utf-8')).hexdigest()


def _set_user_session(
    ma_nv: str,
    ten_nv: str,
    nhom_quyen: str,
    chuc_danh: str = "",
    co_so: str = "",
    don_vi: str = "",
):
    """Lưu đồng bộ thông tin phiên đăng nhập theo Mã NV duy nhất."""
    clean_ma = str(ma_nv or "").strip()
    clean_ten = str(ten_nv or "").strip() or clean_ma
    clean_quyen = str(nhom_quyen or "").strip().upper() or "NV"
    clean_chucdanh = str(chuc_danh or "").strip()
    clean_coso = str(co_so or "").strip()
    clean_donvi = str(don_vi or "").strip()

    st.session_state.current_manv = clean_ma
    st.session_state.current_user = clean_ten
    st.session_state.current_role = clean_quyen
    st.session_state.current_chucdanh = clean_chucdanh
    st.session_state.current_coso = clean_coso
    st.session_state.current_donvi = clean_donvi

    # Lưu object thống nhất để các module truy xuất trực tiếp không cần tra ngược tên
    st.session_state.auth_user = {
        "ma_nv": clean_ma,
        "ho_ten": clean_ten,
        "chuc_danh": clean_chucdanh,
        "nhom_quyen": clean_quyen,
        "co_so": clean_coso,
        "don_vi": clean_donvi,
    }


def _clear_user_session():
    st.session_state.logged_in = False
    st.session_state.current_user = None
    st.session_state.current_manv = None
    st.session_state.current_role = None
    st.session_state.current_chucdanh = None
    st.session_state.current_coso = None
    st.session_state.current_donvi = None
    st.session_state.auth_user = None
    st.session_state.force_change_pass = False


def _call_giaoviec_page(base_dir, active_data_dir):
    """Gọi module_giaoviec.show_ketluan_giaoviec_page và truyền đủ ngữ cảnh định danh theo MaNV."""
    fn = module_giaoviec.show_ketluan_giaoviec_page
    payload = {
        "base_dir": base_dir,
        "active_data_dir": active_data_dir,
        "current_user": st.session_state.get("current_user", "System"),
        "current_role": st.session_state.get("current_role", "NV"),
        "current_manv": st.session_state.get("current_manv", ""),
        "ma_nv": st.session_state.get("current_manv", ""),
        "current_chucdanh": st.session_state.get("current_chucdanh", ""),
        "chuc_danh": st.session_state.get("current_chucdanh", ""),
        "nhom_quyen": st.session_state.get("current_role", "NV"),
        "current_coso": st.session_state.get("current_coso", ""),
        "current_donvi": st.session_state.get("current_donvi", ""),
        "auth_user": st.session_state.get("auth_user", {}),
    }

    try:
        sig = inspect.signature(fn)
        accepts_var_kw = any(
            p.kind == inspect.Parameter.VAR_KEYWORD for p in sig.parameters.values()
        )
        if accepts_var_kw:
            fn(**payload)
        else:
            accepted_kwargs = {
                k: v for k, v in payload.items() if k in sig.parameters
            }
            fn(**accepted_kwargs)
    except TypeError:
        fn(
            base_dir=base_dir,
            active_data_dir=active_data_dir,
            current_user=st.session_state.get("current_user", "System"),
            current_role=st.session_state.get("current_role", "NV"),
        )


def check_login_system(base_dir):
    param_dir = os.path.join(base_dir, "parameters")
    path_canbo = os.path.join(param_dir, "Thamso_canbo.xlsx")
    path_recovery = os.path.join(param_dir, "admin_recovery.key")
    os.makedirs(param_dir, exist_ok=True)

    if not os.path.exists(path_canbo):
        try:
            df_init_cb = pd.DataFrame([
                {'MaNV': 'admin', 'MatKhau': hash_password('admin123'), 'TrangThai': False, 'TenNV': 'Quản trị viên Hệ thống', 'ChucDanh': 'Quản trị hệ thống', 'NhomQuyen': 'ADMIN', 'CoSo': 'Toàn trung tâm', 'DonVi': '990'},
                {'MaNV': '97474', 'MatKhau': hash_password('00'), 'TrangThai': True, 'TenNV': '97474 - Nguyễn Văn A', 'ChucDanh': 'Kiểm soát viên', 'NhomQuyen': 'KSV', 'CoSo': 'Cơ sở 1', 'DonVi': '990.1.GDV'},
                {'MaNV': '67890', 'MatKhau': hash_password('00'), 'TrangThai': True, 'TenNV': '67890 - Trần Thị B', 'ChucDanh': 'Nhân viên', 'NhomQuyen': 'NV', 'CoSo': 'Cơ sở 2', 'DonVi': '990.3.GDV'}
            ])
            df_init_cb['MaNV'] = df_init_cb['MaNV'].astype(str)
            df_init_cb['MatKhau'] = df_init_cb['MatKhau'].astype(str)
            df_init_cb['TrangThai'] = df_init_cb['TrangThai'].astype(bool)
            df_init_cb.to_excel(path_canbo, index=False)
        except Exception:
            pass

    if not os.path.exists(path_recovery):
        try:
            with open(path_recovery, "w", encoding="utf-8") as f_rec:
                f_rec.write(hash_password("ADMIN@460"))
        except Exception:
            pass

    for key, default_val in [
        ("logged_in", False),
        ("current_user", None),
        ("current_manv", None),
        ("current_role", None),
        ("current_chucdanh", None),
        ("current_coso", None),
        ("current_donvi", None),
        ("auth_user", None),
        ("force_change_pass", False),
    ]:
        if key not in st.session_state:
            st.session_state[key] = default_val

    if not st.session_state.logged_in:
        st.set_page_config(
            page_title="Đăng Nhập - Hệ Thống Báo Cáo Trung Tâm",
            page_icon="🔐",
            layout="centered"
        )
        st.markdown("### 🔐 ĐĂNG NHẬP HỆ THỐNG TRUNG TÂM TIẾP QUỸ & NHNN")

        tab_login, tab_reset_admin = st.tabs(["🚪 Đăng nhập hệ thống", "🔑 Cấp lại mật khẩu Admin"])

        with tab_login:
            with st.form("login_form_main"):
                username = st.text_input("Mã cán bộ (MaNV) hoặc tài khoản Admin")
                password = st.text_input("Mật khẩu", type="password")
                submit_login = st.form_submit_button("Đăng nhập", type="primary", use_container_width=True)

                if submit_login:
                    try:
                        df_cb = pd.read_excel(path_canbo, dtype={'MaNV': str, 'MatKhau': str})
                        df_cb.columns = [str(c).strip() for c in df_cb.columns]
                        df_cb['MaNV'] = df_cb['MaNV'].fillna("").astype(str).str.strip()
                        df_cb['MatKhau'] = df_cb['MatKhau'].fillna("").astype(str).str.strip()

                        clean_input_ma = username.strip()
                        user_row = df_cb[df_cb['MaNV'].str.lower() == clean_input_ma.lower()]

                        if not user_row.empty:
                            row_data = user_row.iloc[0]
                            db_ma_nv = str(row_data.get('MaNV', clean_input_ma)).strip()
                            db_pass = str(row_data.get('MatKhau', '')).strip()
                            raw_trang_thai = row_data.get('TrangThai', False)

                            if isinstance(raw_trang_thai, str):
                                is_first_login = raw_trang_thai.strip().lower() in ['true', '1', 'yes', 't']
                            else:
                                is_first_login = bool(raw_trang_thai) if pd.notnull(raw_trang_thai) else False

                            input_pass_clean = password.strip()
                            input_hashed = hash_password(input_pass_clean)

                            if db_pass == input_hashed or db_pass == input_pass_clean:
                                col_ten = next(
                                    (c for c in df_cb.columns if c.lower().replace("_", "") in ["tennv", "tencb", "tencanbo", "hoten"] or "ten" in c.lower() or "tên" in c.lower()),
                                    None,
                                )
                                col_quyen = next(
                                    (c for c in df_cb.columns if c.lower().replace("_", "") in ["nhomquyen", "quyen", "quyền"] or "quyen" in c.lower() or "nhom" in c.lower()),
                                    None,
                                )
                                col_chucdanh = next(
                                    (c for c in df_cb.columns if c.lower().replace("_", "") in ["chucdanh", "chứcvụ", "chucvu", "vaitro"]),
                                    None,
                                )
                                col_coso = next(
                                    (c for c in df_cb.columns if c.lower().replace("_", "") in ["coso", "cơsở"]),
                                    None,
                                )
                                col_donvi = next(
                                    (c for c in df_cb.columns if c.lower().replace("_", "") in ["donvi", "đơnvị", "madonvi"]),
                                    None,
                                )

                                ten_nv = str(row_data[col_ten]).strip() if (col_ten and pd.notnull(row_data[col_ten]) and str(row_data[col_ten]).strip()) else db_ma_nv
                                nhom_quyen = str(row_data[col_quyen]).strip().upper() if (col_quyen and pd.notnull(row_data[col_quyen]) and str(row_data[col_quyen]).strip()) else "NV"
                                chuc_danh = str(row_data[col_chucdanh]).strip() if (col_chucdanh and pd.notnull(row_data[col_chucdanh]) and str(row_data[col_chucdanh]).strip()) else nhom_quyen
                                co_so = str(row_data[col_coso]).strip() if (col_coso and pd.notnull(row_data[col_coso])) else ""
                                don_vi = str(row_data[col_donvi]).strip() if (col_donvi and pd.notnull(row_data[col_donvi])) else ""

                                if db_ma_nv.lower() == "admin":
                                    nhom_quyen = "ADMIN"

                                _set_user_session(
                                    ma_nv=db_ma_nv,
                                    ten_nv=ten_nv,
                                    nhom_quyen=nhom_quyen,
                                    chuc_danh=chuc_danh,
                                    co_so=co_so,
                                    don_vi=don_vi,
                                )
                                st.session_state.logged_in = True

                                if nhom_quyen == "ADMIN":
                                    st.session_state.force_change_pass = False
                                else:
                                    st.session_state.force_change_pass = bool(is_first_login)

                                st.rerun()
                            else:
                                st.error("❌ Mật khẩu không chính xác!")
                        else:
                            st.error("❌ Không tìm thấy mã cán bộ trong hệ thống!")
                    except Exception as e:
                        st.error(f"❌ Lỗi đọc file danh sách cán bộ: {e}")

        with tab_reset_admin:
            st.info("ℹ️ Dùng **Mã khôi phục hệ thống (Master Recovery Key)** để cấp lại mật khẩu cho tài khoản `admin` khi bị quên (Mặc định ban đầu: `ADMIN@460`).")
            with st.form("recover_admin_form"):
                admin_id_input = st.text_input("Tài khoản Admin cần khôi phục", value="admin")
                recovery_key_input = st.text_input("Nhập Mã khôi phục hệ thống (Recovery Key)", type="password")
                new_admin_pass = st.text_input("Mật khẩu Admin mới", type="password")
                confirm_admin_pass = st.text_input("Xác nhận mật khẩu Admin mới", type="password")
                submit_recover = st.form_submit_button("🔄 Cấp lại mật khẩu Admin", type="primary", use_container_width=True)

                if submit_recover:
                    if not recovery_key_input.strip() or not new_admin_pass.strip():
                        st.warning("⚠️ Vui lòng nhập đầy đủ Mã khôi phục và Mật khẩu mới!")
                    elif new_admin_pass.strip() != confirm_admin_pass.strip():
                        st.warning("⚠️ Mật khẩu xác nhận không khớp!")
                    else:
                        try:
                            with open(path_recovery, "r", encoding="utf-8") as f_rec:
                                saved_key_hash = f_rec.read().strip()

                            if hash_password(recovery_key_input.strip()) != saved_key_hash:
                                st.error("❌ Mã khôi phục hệ thống không chính xác!")
                            else:
                                df_cb = pd.read_excel(path_canbo, dtype={'MaNV': str, 'MatKhau': str})
                                df_cb['MaNV'] = df_cb['MaNV'].str.strip()
                                idx_admin = df_cb[df_cb['MaNV'].str.lower() == admin_id_input.strip().lower()].index

                                if not idx_admin.empty:
                                    df_cb.loc[idx_admin, 'MatKhau'] = str(hash_password(new_admin_pass.strip()))
                                    if 'TrangThai' in df_cb.columns:
                                        df_cb['TrangThai'] = df_cb['TrangThai'].astype(bool)
                                        df_cb.loc[idx_admin, 'TrangThai'] = False
                                    df_cb.to_excel(path_canbo, index=False)

                                    log_path = os.path.join(param_dir, "Audit_Reset_Log.xlsx")
                                    new_log = pd.DataFrame([{
                                        "ThoiGian": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                                        "NguoiThucHien": "RECOVERY_KEY",
                                        "TaiKhoanDuocReset": admin_id_input.strip(),
                                        "GhiChu": "Khôi phục mật khẩu Admin qua Master Recovery Key"
                                    }])
                                    if os.path.exists(log_path):
                                        df_old_log = pd.read_excel(log_path)
                                        new_log = pd.concat([df_old_log, new_log], ignore_index=True)
                                    new_log.to_excel(log_path, index=False)

                                    st.success("🎉 Cấp lại mật khẩu Admin thành công! Mời bạn chuyển sang tab **Đăng nhập hệ thống**.")
                                else:
                                    st.error(f"❌ Không tìm thấy tài khoản `{admin_id_input}` trong `Thamso_canbo.xlsx`!")
                        except Exception as e:
                            st.error(f"❌ Lỗi khi khôi phục mật khẩu Admin: {e}")

        return False

    if st.session_state.force_change_pass:
        st.set_page_config(page_title="Đổi Mật Khẩu Lần Đầu", page_icon="⚠️", layout="centered")
        st.warning("⚠️ **Đăng nhập lần đầu hoặc sau khi được Reset: Vui lòng nhập mật khẩu mới để tiếp tục!**")

        with st.form("change_pass_form_main"):
            new_pass = st.text_input("Nhập mật khẩu mới", type="password", key="np1")
            confirm_pass = st.text_input("Xác nhận lại mật khẩu mới", type="password", key="np2")
            submit_change = st.form_submit_button("Lưu mật khẩu và Vào hệ thống", type="primary")

            if submit_change:
                if new_pass.strip() == "":
                    st.warning("⚠️ Mật khẩu không được để trống!")
                elif new_pass.strip() != confirm_pass.strip():
                    st.warning("⚠️ Mật khẩu xác nhận không khớp!")
                else:
                    try:
                        df_cb = pd.read_excel(path_canbo, dtype={'MaNV': str, 'MatKhau': str})

                        if 'TrangThai' in df_cb.columns:
                            df_cb['TrangThai'] = df_cb['TrangThai'].astype(bool)
                        else:
                            df_cb['TrangThai'] = False

                        target_ma = str(st.session_state.get('current_manv', '')).strip()
                        idx = df_cb[df_cb['MaNV'].str.strip() == target_ma].index

                        if not idx.empty:
                            df_cb.loc[idx, 'MatKhau'] = str(hash_password(new_pass.strip()))
                            df_cb.loc[idx, 'TrangThai'] = False
                            df_cb.to_excel(path_canbo, index=False)
                            st.session_state.force_change_pass = False
                            st.success("🎉 Đổi mật khẩu thành công!")
                            st.rerun()
                    except Exception as e:
                        st.error(f"❌ Lỗi cập nhật mật khẩu: {e}")
        return False

    return True


if not check_login_system(BASE_DIR):
    st.stop()

install_gsheet_excel_bridge()

st.set_page_config(page_title="Hệ Thống Báo Cáo Trung Tâm Tiếp Quỹ & NHNN", page_icon="📊", layout="wide")

st.markdown("""
    <style>
    .main { background-color: #FAFAFC; }
    div[data-testid="stMetric"] {
        background: linear-gradient(135deg, #FFF9FB 0%, #F5EFF2 100%);
        border: 1px solid #EEDCE3;
        padding: 16px;
        border-radius: 14px;
        box-shadow: 0 4px 15px rgba(210, 180, 195, 0.12);
    }
    .stButton > button {
        border-radius: 10px;
        border: none;
        background: linear-gradient(135deg, #D4849D 0%, #B86B83 100%);
        color: white;
        font-weight: 500;
        box-shadow: 0 3px 10px rgba(184, 107, 131, 0.25);
    }
    .stButton > button:hover {
        background: linear-gradient(135deg, #C2728B 0%, #A35870 100%);
        color: white;
    }
    </style>
""", unsafe_allow_html=True)

st.title("📊 HỆ THỐNG QUẢN LÝ TT KHO QUỸ")
st.markdown("---")

today = date.today()
default_kc_start = date(today.year, today.month, 1)
default_kc_end = today
prev_month_year = today.year - 1 if today.month == 1 else today.year
prev_month = 12 if today.month == 1 else today.month - 1
last_day_of_prev_month = calendar.monthrange(prev_month_year, prev_month)[1]
default_kp_start = date(prev_month_year, prev_month, 1)
default_kp_end = date(prev_month_year, prev_month, last_day_of_prev_month)

# ==================== THANH ĐIỀU HƯỚNG (SIDEBAR) ====================
st.sidebar.markdown(f"🆔 **Mã NV:** `{st.session_state.current_manv}`")
st.sidebar.markdown(f"👤 **Cán bộ:** {st.session_state.current_user}")
if st.session_state.get("current_chucdanh"):
    st.sidebar.markdown(f"💼 **Chức danh:** {st.session_state.current_chucdanh}")
st.sidebar.markdown(f"🔑 **Nhóm quyền:** `{st.session_state.current_role}`")
if st.sidebar.button("🚪 Đăng xuất", use_container_width=True):
    _clear_user_session()
    st.rerun()

st.sidebar.markdown("---")
st.sidebar.header("⚙️ TÙY CHỌN CHỨC NĂNG")

list_options = [
    "📋 Quản Trị Kết Luận & Giao Việc",
    "💵 Giao Dịch Tiền Mới",
    "Báo Cáo Tổng Hợp (Tiếp Quỹ & Thu Gom)",
    "Báo Cáo Nộp Lĩnh NHNN (Ds_NopLinhNHNN)",
    "Báo Cáo Hoạt Động ATM (BC_atm)",
    "Giao Dịch Phát Sinh Lớn (Ds_TiepQuyThuGom)",
    "Báo Cáo XNK Theo Loại Tiền & Đối Tác",
    "Nhập Đăng Ký Nộp Lĩnh",
    "Quản Lý Lỗi / Vi Phạm",
    "Báo Cáo SLA Kho Quỹ",
    "Báo Cáo KPI Cán Bộ",
]

curr_role = str(st.session_state.get("current_role", "")).strip().upper()
curr_manv = str(st.session_state.get("current_manv", "")).strip().lower()

if curr_role in ["ADMIN", "QUẢN TRỊ", "QUAN TRI"] or "ADMIN" in curr_role or curr_manv == "admin":
    list_options.append("🔐 Quản Trị Hệ Thống (Cấp Lại Mật Khẩu)")

report_type = st.sidebar.selectbox("Chọn loại báo cáo / chức năng cần thực hiện:", tuple(list_options))

if report_type not in ["📋 Quản Trị Kết Luận & Giao Việc", "💵 Giao Dịch Tiền Mới", "🔐 Quản Trị Hệ Thống (Cấp Lại Mật Khẩu)"]:
    st.sidebar.markdown("---")
    st.sidebar.subheader("📅 Thiết lập khoảng thời gian")
    start_prev = st.sidebar.date_input("Từ ngày (Kỳ trước)", value=default_kp_start)
    end_prev = st.sidebar.date_input("Đến ngày (Kỳ trước)", value=default_kp_end)
    start_curr = st.sidebar.date_input("Từ ngày (Kỳ này)", value=default_kc_start)
    end_curr = st.sidebar.date_input("Đến ngày (Kỳ này)", value=default_kc_end)

req_files = REPORT_REQUIRED_FILES.get(report_type, [])
data_mode, active_data_dir = render_data_source_selector(req_files, report_type)

# ==================== XỬ LÝ CÁC MODULE ====================
if report_type == "📋 Quản Trị Kết Luận & Giao Việc":
    _call_giaoviec_page(BASE_DIR, active_data_dir)

elif report_type == "💵 Giao Dịch Tiền Mới":
    if nhap_tien_moi:
        nhap_tien_moi.show_nhap_tien_moi_page(
            base_dir=BASE_DIR,
            shared_data_dir=SHARED_DATA_DIR,
            current_user=st.session_state.get('current_user', 'System'),
            user_role=st.session_state.get('current_role', 'NV')
        )
    else:
        st.error("❌ Không tìm thấy module `nhap_tien_moi.py` trong thư mục hệ thống.")

elif report_type == "Báo Cáo Tổng Hợp (Tiếp Quỹ & Thu Gom)":
    st.subheader("📋 MODULE BÁO CÁO TỔNG HỢP HOẠT ĐỘNG CÁC PHÒNG NGÂN QUỸ")

    st.markdown(f"""
    <div style="background-color: #F5EFF2; padding: 12px 18px; border-radius: 10px; border: 1px solid #EEDCE3; margin-bottom: 20px;">
        <h4 style="margin: 0 0 8px 0; color: #4A3B45;">📅 KỲ BÁO CÁO ĐỐI CHIẾU</h4>
        • <b>Kỳ trước:</b> Từ ngày {start_prev.strftime('%d/%m/%Y')} đến {end_prev.strftime('%d/%m/%Y')}<br>
        • <b>Kỳ báo cáo:</b> Từ ngày {start_curr.strftime('%d/%m/%Y')} đến {end_curr.strftime('%d/%m/%Y')}<br>
        • <b>Nguồn dữ liệu:</b> {data_mode}
    </div>
    """, unsafe_allow_html=True)

    PATH_FILE1 = get_data_file_path("Ds_TiepQuyThuGom.xlsx", active_data_dir)
    PATH_FILE2 = get_data_file_path("Ds_Noplinhkhac.xlsx", active_data_dir)
    PATH_PARAM_KM = os.path.join(BASE_DIR, "parameters", "Thamso_KM.xlsx")
    PATH_TEMPLATE = os.path.join(BASE_DIR, "templates", "Template_BaoCao1.xlsx")

    st.info("ℹ️ **Lưu ý:** Quá trình xử lý file dữ liệu lớn (như `Ds_TiepQuyThuGom.xlsx` > 150 MB) có thể mất từ vài giây đến vài phút. Hệ thống sẽ tự động thông báo tiến trình.")

    use_ai_word = st.checkbox(
        "🤖 Bật phân tích điều hành chuyên sâu bằng Gemini AI trong báo cáo Word",
        value=True,
        key="chk_use_ai_word_report",
    )

    if st.button("⚡ Chạy và Xem Báo Cáo Tổng Hợp", type="primary"):
        if bc is None:
            st.error("❌ Không tìm thấy module `BC_th.py`.")
        else:
            with st.status("⏳ Đang xử lý dữ liệu hệ thống...", expanded=True) as status:
                try:
                    st.write("📂 Đang kiểm tra nguồn và đọc dữ liệu...")
                    render_source_file_diagnostics({
                        "File 1 (Ds_TiepQuyThuGom.xlsx)": PATH_FILE1,
                        "File 2 (Ds_Noplinhkhac.xlsx)": PATH_FILE2,
                    })

                    df1 = bc.clean_and_prepare_file1(PATH_FILE1) if os.path.exists(PATH_FILE1) else pd.DataFrame()
                    df2 = bc.clean_and_prepare_file2(PATH_FILE2) if os.path.exists(PATH_FILE2) else pd.DataFrame()
                    df_all = pd.concat([df1, df2], ignore_index=True)
                    df_param_km = pd.read_excel(PATH_PARAM_KM) if os.path.exists(PATH_PARAM_KM) else pd.DataFrame()

                    st.write("⚙️ Đang tiến hành tổng hợp số liệu...")
                    all_coso = ["Cơ sở 1", "Cơ sở 2", "Hub NVC", "CS HĐ", "CS HP", "Toàn trung tâm"]
                    all_nghiep_vu = [nv for nv in df_all['LoaiNghiepVu'].dropna().unique() if nv != 'Bỏ qua'] + ['Tổng Thu', 'Tổng Chi']

                    df_prev_res = bc.aggregate_period(df_all, start_prev, end_prev, df_param_km)
                    df_curr_res = bc.aggregate_period(df_all, start_curr, end_curr, df_param_km)
                    final_table = bc.format_summary_dataframe(df_prev_res, df_curr_res, all_nghiep_vu, all_coso)

                    st.write("💾 Đang định dạng và xuất file Excel thông minh...")
                    thang_nam_str = start_curr.strftime("%m%Y")
                    ten_file_excel = f"BC_{thang_nam_str}.xlsx"
                    path_output_excel = os.path.join(OUTPUT_DIR, ten_file_excel)

                    if hasattr(bc, "write_to_template"):
                        try:
                            bc.write_to_template(final_table, PATH_TEMPLATE, path_output_excel, start_prev, end_prev, start_curr, end_curr)
                        except TypeError:
                            bc.write_to_template(final_table, PATH_TEMPLATE, path_output_excel)

                    st.write("📝 Đang lập báo cáo phân tích biến động, so sánh Hub, thanh khoản & AI dạng Word (.docx)...")
                    path_output_word = None
                    smart_word_res = None
                    ten_file_word = f"Danh_Gia_Hoat_Dong_{thang_nam_str}.docx"
                    candidate_word_path = os.path.join(OUTPUT_DIR, ten_file_word)

                    if hasattr(bc, "export_smart_word_report"):
                        smart_word_res = bc.export_smart_word_report(
                            final_table=final_table,
                            output_docx_path=candidate_word_path,
                            start_prev=start_prev,
                            end_prev=end_prev,
                            start_curr=start_curr,
                            end_curr=end_curr,
                            use_ai=use_ai_word,
                        )
                        path_output_word = smart_word_res.get("docx_path")
                    elif bc_word:
                        path_output_word = candidate_word_path
                        bc_word.tao_bao_cao_word_danh_gia(final_table, start_prev, end_prev, start_curr, end_curr, path_output_word)

                    status.update(label="🎉 Hoàn thành xử lý toàn bộ báo cáo!", state="complete", expanded=False)
                except Exception as e:
                    status.update(label="❌ Xảy ra lỗi trong quá trình xử lý!", state="error", expanded=True)
                    st.error(f"Chi tiết lỗi: {e}")
                    st.stop()

            st.markdown("---")
            st.subheader("📋 BẢNG TỔNG HỢP HOẠT ĐỘNG CÁC PHÒNG NGÂN QUỸ")
            st.dataframe(format_thousands_table(final_table, round_unit=True), use_container_width=True)

            if smart_word_res:
                st.markdown("---")
                st.subheader("🤖 PHÂN TÍCH ĐIỀU HÀNH, SO SÁNH HUB & THANH KHOẢN THU - CHI")
                st.caption(f"Nguồn phân tích: {smart_word_res['insights']['nguon_phan_tich']}")
                st.info(smart_word_res["insights"]["tong_quan"])

                tab_tk, tab_hub, tab_nx = st.tabs([
                    "⚖️ Thanh khoản & Thu - Chi các Hub",
                    "🏆 So sánh chéo & Xếp hạng Hub",
                    "💡 Nhận xét & Kiến nghị điều hành",
                ])
                with tab_tk:
                    df_tc_disp = smart_word_res["analysis"].get("df_thu_chi", pd.DataFrame())
                    if not df_tc_disp.empty:
                        st.dataframe(format_thousands_table(df_tc_disp, round_unit=False), use_container_width=True)
                with tab_hub:
                    df_u_disp = smart_word_res["analysis"].get("df_don_vi", pd.DataFrame())
                    if not df_u_disp.empty:
                        st.dataframe(format_thousands_table(df_u_disp, round_unit=False), use_container_width=True)
                with tab_nx:
                    st.markdown("**1. Đánh giá mức độ thừa / thiếu thanh khoản các Hub:**")
                    st.write(smart_word_res["insights"]["phan_tich_thu_chi"])
                    st.markdown("**2. So sánh hiệu suất & biến động giữa các Hub:**")
                    st.write(smart_word_res["insights"]["danh_gia_don_vi"])
                    st.markdown("**3. Đề xuất giải pháp điều hành:**")
                    st.write(smart_word_res["insights"]["de_xuat_dieu_hanh"])

            st.markdown("---")
            st.subheader("📥 KẾT QUẢ XUẤT FILE BÁO CÁO")

            c_dl1, c_dl2 = st.columns(2)

            with c_dl1:
                if os.path.exists(path_output_excel):
                    with open(path_output_excel, "rb") as f_excel:
                        st.download_button(
                            label=f"📥 TẢI BÁO CÁO EXCEL ({ten_file_excel})",
                            data=f_excel,
                            file_name=ten_file_excel,
                            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                            use_container_width=True
                        )

            with c_dl2:
                if path_output_word and os.path.exists(path_output_word):
                    with open(path_output_word, "rb") as f_word:
                        st.download_button(
                            label=f"📥 TẢI BÁO CÁO WORD ({ten_file_word})",
                            data=f_word,
                            file_name=ten_file_word,
                            mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                            use_container_width=True
                        )

elif report_type == "Báo Cáo Nộp Lĩnh NHNN (Ds_NopLinhNHNN)":
    st.subheader("🏦 MODULE: DANH SÁCH NỘP LĨNH NHNN")
    ten_file_nhnn = f"Bao_Cao_DS_NopLinh_NHNN_{start_curr.strftime('%m%Y')}.xlsx"
    path_output_nhnn = os.path.join(OUTPUT_DIR, ten_file_nhnn)
    path_in_nhnn = get_data_file_path("Ds_NopLinhNHNN.xlsx", active_data_dir)

    if st.button("🚀 Chạy và Xem Báo Cáo NHNN", type="primary"):
        if BC_NHNN:
            render_source_file_diagnostics({"Ds_NopLinhNHNN.xlsx": path_in_nhnn})
            success = BC_NHNN.process_ds_nop_linh_nhnn_pipeline(
                active_data_dir, start_curr, end_curr, start_prev, end_prev, path_output_nhnn
            )
            if success and os.path.exists(path_output_nhnn):
                st.success("🎉 Xử lý báo cáo NHNN thành công!")
                df_nhnn = pd.read_excel(path_output_nhnn)
                st.dataframe(format_thousands_table(df_nhnn, round_unit=True), use_container_width=True)

                with open(path_output_nhnn, "rb") as f_nhnn:
                    st.download_button(
                        label=f"📥 TẢI BÁO CÁO EXCEL ({ten_file_nhnn})",
                        data=f_nhnn,
                        file_name=ten_file_nhnn,
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        use_container_width=True,
                    )
        else:
            st.error("❌ Không tìm thấy module `BC_NHNN.py`.")

elif report_type == "Báo Cáo Hoạt Động ATM (BC_atm)":
    st.subheader("🏧 MODULE BÁO CÁO HOẠT ĐỘNG ATM & CRM")
    PATH_NHATKY = get_data_file_path("BC_nhatkygiaodich.xlsx", active_data_dir)
    PATH_PARAM_ATM = os.path.join(BASE_DIR, "parameters", "Thamso_atm.xlsx")
    ten_file_atm = f"BC_atm_{start_curr.strftime('%m%Y')}.xlsx"
    path_output_atm = os.path.join(OUTPUT_DIR, ten_file_atm)

    if st.button("🚀 Chạy và Xuất Báo Cáo ATM", type="primary"):
        if BC_ATM:
            render_source_file_diagnostics({"BC_nhatkygiaodich.xlsx": PATH_NHATKY})
            df_res = BC_ATM.process_atm_summary_report(
                PATH_NHATKY, PATH_PARAM_ATM, start_curr, end_curr, start_prev, end_prev, path_output_atm
            )
            if df_res is not None and not df_res.empty:
                st.dataframe(format_thousands_table(df_res, round_unit=True), use_container_width=True)

                if os.path.exists(path_output_atm):
                    with open(path_output_atm, "rb") as f_atm:
                        st.download_button(
                            label=f"📥 TẢI BÁO CÁO EXCEL ({ten_file_atm})",
                            data=f_atm,
                            file_name=ten_file_atm,
                            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                            use_container_width=True,
                        )
        else:
            st.error("❌ Không tìm thấy module `BC_ATM.py`.")

elif report_type == "Giao Dịch Phát Sinh Lớn (Ds_TiepQuyThuGom)":
    st.subheader("🔥 MODULE LỌC GIAO DỊCH PHÁT SINH LỚN")
    top_n = st.slider("Top N giao dịch:", 1, 50, 10)
    path_in_gdl = get_data_file_path("Ds_TiepQuyThuGom.xlsx", active_data_dir)

    if st.button("🚀 Chạy Lọc", type="primary"):
        if giao_dich_lon:
            render_source_file_diagnostics({"Ds_TiepQuyThuGom.xlsx": path_in_gdl})
            (vnd_c, usd_c), (vnd_p, usd_p) = giao_dich_lon.process_giao_dich_lon_report(
                active_data_dir, start_curr, end_curr, start_prev, end_prev, top_n
            )
            st.markdown("#### 💵 Kỳ này - VND")
            st.dataframe(format_thousands_table(vnd_c, round_unit=True), use_container_width=True)

            if usd_c is not None and not usd_c.empty:
                st.markdown("#### 💲 Kỳ này - Ngoại tệ / USD")
                st.dataframe(format_thousands_table(usd_c, round_unit=True), use_container_width=True)
        else:
            st.error("❌ Không tìm thấy module `giao_dich_lon.py`.")

elif report_type == "Báo Cáo XNK Theo Loại Tiền & Đối Tác":
    st.subheader("💱 MODULE BÁO CÁO XUẤT NHẬP KHẨU")
    path_in_xnk = get_data_file_path("xnk_2026.xlsx", active_data_dir)

    if st.button("🚀 Chạy XNK", type="primary"):
        if bc_xnk:
            render_source_file_diagnostics({"xnk_2026.xlsx": path_in_xnk})
            curr, prev, diff, out = bc_xnk.xu_ly_bao_cao_xnk_pipeline(
                active_data_dir, OUTPUT_DIR, start_curr, end_curr, start_prev, end_prev
            )
            st.dataframe(format_thousands_table(curr, round_unit=True), use_container_width=True)
        else:
            st.error("❌ Không tìm thấy module `bc_xnk.py`.")

elif report_type == "Nhập Đăng Ký Nộp Lĩnh":
    if nhapdknoplinh:
        nhapdknoplinh.show_dang_ky_nop_linh_page(BASE_DIR, SHARED_DATA_DIR, st.session_state.get('current_user', 'System'))

elif report_type == "Quản Lý Lỗi / Vi Phạm":
    if quanlyloi:
        quanlyloi.show_quan_ly_loi_page(BASE_DIR, SHARED_DATA_DIR, current_user=st.session_state.get('current_user', 'System'))

elif report_type == "Báo Cáo SLA Kho Quỹ":
    if show_sla_report_page:
        try:
            show_sla_report_page(active_data_dir)
        except TypeError:
            show_sla_report_page()

elif report_type == "Báo Cáo KPI Cán Bộ":
    if kpi_module and hasattr(kpi_module, "show_kpi_report_page"):
        try:
            kpi_module.show_kpi_report_page(active_data_dir)
        except TypeError:
            kpi_module.show_kpi_report_page()

elif report_type == "🔐 Quản Trị Hệ Thống (Cấp Lại Mật Khẩu)":
    st.subheader("🛠️ QUẢN TRỊ HỆ THỐNG - QUẢN LÝ TÀI KHOẢN & CẤP LẠI MẬT KHẨU")

    if st.session_state.get("admin_status_msg"):
        st.success(st.session_state["admin_status_msg"])
        st.session_state["admin_status_msg"] = None

    param_dir = os.path.join(BASE_DIR, "parameters")
    path_canbo = os.path.join(param_dir, "Thamso_canbo.xlsx")
    path_recovery = os.path.join(param_dir, "admin_recovery.key")
    log_path = os.path.join(param_dir, "Audit_Reset_Log.xlsx")

    if os.path.exists(path_canbo):
        try:
            df_cb_raw = pd.read_excel(path_canbo, dtype={'MaNV': str})
            df_cb = _normalize_canbo_df_for_admin(df_cb_raw)

            st.write("📋 **Danh sách cán bộ hiện tại trong hệ thống:**")
            view_cols = [c for c in ['MaNV', 'TenNV', 'NhomQuyen', 'CoSo', 'DonVi', 'TrangThai'] if c in df_cb.columns]
            st.dataframe(df_cb[view_cols], use_container_width=True)

            all_ma_nv, all_nv_labels = _build_canbo_lookup(df_cb, exclude_admin=False)
            nv_only_ma, nv_only_labels = _build_canbo_lookup(df_cb, exclude_admin=True)

            coso_choices = _get_coso_suggestions(BASE_DIR, active_data_dir)
            donvi_choices = _get_donvi_suggestions(BASE_DIR, active_data_dir)
            _, _, ten_to_ma_gl = _extract_gl_ma_ten_map(BASE_DIR, active_data_dir)

            existing_roles = {
                ("LĐ_HUB" if r.strip().upper() == "LD_HUB" else r.strip().upper())
                for r in df_cb['NhomQuyen'].dropna().astype(str).tolist()
                if r.strip()
            }
            role_choices = sorted(
                list({"ADMIN", "GIÁM ĐỐC", "LĐ_HUB", "LĐCN", "THỦ KHO", "LĐTT", "KSV", "NV"} | existing_roles)
            )

            st.markdown("---")
            st.markdown("#### ➕ Thêm nhân viên mới vào danh sách (`Thamso_canbo.xlsx`)")
            with st.container(border=True):
                with st.form("admin_add_canbo_form", clear_on_submit=False):
                    add_r1_c1, add_r1_c2, add_r1_c3 = st.columns(3)
                    with add_r1_c1:
                        new_manv = st.text_input("🆔 Mã cán bộ (`MaNV`) *", value="", placeholder="VD: 154123 hoặc 99905")
                    with add_r1_c2:
                        new_tennv = st.text_input("👤 Họ tên cán bộ (`TenNV`) *", value="", placeholder="VD: Lãnh đạo CN 150")
                    with add_r1_c3:
                        default_nv_idx = role_choices.index("NV") if "NV" in role_choices else 0
                        add_sel_quyen = st.selectbox("🏷️ Nhóm quyền (`NhomQuyen`)", role_choices, index=default_nv_idx)
                        add_custom_quyen = st.text_input("Hoặc nhập tay `NhomQuyen` (nếu có):", value="", placeholder="VD: LĐCN, THỦ KHO, NV, KSV...")

                    add_r2_c1, add_r2_c2, add_r2_c3, add_r2_c4 = st.columns(4)
                    with add_r2_c1:
                        add_coso_preset = st.selectbox("🏢 Chọn nhanh Cơ sở (Tên Hub/CN):", ["-- Nhập/để trống --"] + coso_choices, index=0)
                        add_coso_text = st.text_input("Tên Cơ sở (`CoSo`):", value="", placeholder="VD: Cơ sở 1 hoặc CN 150")
                    with add_r2_c2:
                        add_donvi_preset = st.selectbox("🏬 Chọn nhanh Mã Đơn vị (`DonVi`):", ["-- Nhập tay/để trống --"] + donvi_choices, index=0)
                        add_donvi_text = st.text_input("Mã Đơn vị (`DonVi`):", value="", placeholder="VD: 990.1, 990.3, 150, 460")
                    with add_r2_c3:
                        add_init_pass = st.text_input("🔑 Mật khẩu khởi tạo:", value="00")
                    with add_r2_c4:
                        st.markdown("<div style='height: 28px;'></div>", unsafe_allow_html=True)
                        add_force_first_login = st.checkbox("Bắt đổi mật khẩu lần đầu (`TrangThai = True`)", value=True)

                    add_note = st.text_input("📝 Ghi chú phát sinh:", value="Bổ sung nhân viên / Lãnh đạo CN vào Thamso_canbo")
                    submit_add_cb = st.form_submit_button("➕ Thêm Nhân Viên Vào Danh Sách", type="primary", use_container_width=True)

                    if submit_add_cb:
                        clean_manv = str(new_manv or "").strip()
                        clean_tennv = str(new_tennv or "").strip()
                        final_add_coso = (
                            add_coso_preset
                            if add_coso_preset != "-- Nhập/để trống --"
                            else str(add_coso_text or "").strip()
                        )
                        if not final_add_coso and str(add_coso_text or "").strip():
                            final_add_coso = str(add_coso_text or "").strip()

                        if str(add_donvi_text or "").strip():
                            final_add_donvi = str(add_donvi_text or "").strip()
                        elif add_donvi_preset != "-- Nhập tay/để trống --":
                            final_add_donvi = str(add_donvi_preset or "").strip()
                        elif final_add_coso in ten_to_ma_gl:
                            final_add_donvi = ten_to_ma_gl[final_add_coso]
                        else:
                            final_add_donvi = ""

                        final_add_quyen = (
                            str(add_custom_quyen or "").strip().upper()
                            if str(add_custom_quyen or "").strip()
                            else str(add_sel_quyen or "NV").strip().upper()
                        )
                        if final_add_quyen == "LD_HUB":
                            final_add_quyen = "LĐ_HUB"
                        elif final_add_quyen == "THU KHO":
                            final_add_quyen = "THỦ KHO"
                        elif final_add_quyen == "LDCN":
                            final_add_quyen = "LĐCN"

                        clean_init_pass = str(add_init_pass or "").strip()
                        existing_manvs = {str(m).strip().lower() for m in df_cb['MaNV'].dropna().astype(str).tolist() if str(m).strip()}

                        if not clean_manv:
                            st.error("❌ Mã cán bộ (`MaNV`) không được để trống!")
                        elif clean_manv.lower() in existing_manvs:
                            st.error(f"❌ Mã cán bộ `{clean_manv}` đã tồn tại trong `Thamso_canbo.xlsx`!")
                        elif not clean_tennv:
                            st.error("❌ Họ tên cán bộ (`TenNV`) không được để trống!")
                        elif not clean_init_pass:
                            st.error("❌ Mật khẩu khởi tạo không được để trống!")
                        else:
                            df_save_cb = df_cb_raw.copy()
                            df_save_cb.columns = [str(c).strip() for c in df_save_cb.columns]

                            new_record = {}
                            for col in df_save_cb.columns:
                                col_l = col.lower().replace("_", "").replace(" ", "")
                                if col_l == "manv":
                                    new_record[col] = clean_manv
                                elif col_l in ["tennv", "tencb", "tencanbo", "hoten"]:
                                    new_record[col] = clean_tennv
                                elif col_l == "matkhau":
                                    new_record[col] = str(hash_password(clean_init_pass))
                                elif col_l == "trangthai":
                                    new_record[col] = bool(add_force_first_login)
                                elif col_l == "nhomquyen":
                                    new_record[col] = final_add_quyen
                                elif col_l == "coso":
                                    new_record[col] = final_add_coso
                                elif col_l in ["donvi", "madonvi"]:
                                    new_record[col] = final_add_donvi
                                else:
                                    new_record[col] = ""

                            for req_col, req_val in [
                                ("MaNV", clean_manv),
                                ("TenNV", clean_tennv),
                                ("MatKhau", str(hash_password(clean_init_pass))),
                                ("TrangThai", bool(add_force_first_login)),
                                ("NhomQuyen", final_add_quyen),
                                ("CoSo", final_add_coso),
                                ("DonVi", final_add_donvi),
                            ]:
                                if req_col not in new_record:
                                    new_record[req_col] = req_val

                            df_save_cb = pd.concat([df_save_cb, pd.DataFrame([new_record])], ignore_index=True)
                            if "MaNV" in df_save_cb.columns:
                                df_save_cb["MaNV"] = df_save_cb["MaNV"].fillna("").astype(str).str.strip()
                            if "MatKhau" in df_save_cb.columns:
                                df_save_cb["MatKhau"] = df_save_cb["MatKhau"].fillna("").astype(str).str.strip()
                            if "TrangThai" in df_save_cb.columns:
                                df_save_cb["TrangThai"] = df_save_cb["TrangThai"].fillna(True).astype(bool)

                            df_save_cb.to_excel(path_canbo, index=False)

                            new_log = pd.DataFrame([{
                                "ThoiGian": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                                "NguoiThucHien": st.session_state.get('current_manv', 'admin'),
                                "TaiKhoanDuocReset": clean_manv,
                                "GhiChu": (
                                    f"Thêm NV mới: {clean_tennv} | NhomQuyen='{final_add_quyen}', "
                                    f"CoSo='{final_add_coso}', DonVi='{final_add_donvi}', "
                                    f"TrangThai={bool(add_force_first_login)} | {str(add_note or '').strip()}"
                                )
                            }])
                            if os.path.exists(log_path):
                                new_log = pd.concat([pd.read_excel(log_path), new_log], ignore_index=True)
                            new_log.to_excel(log_path, index=False)

                            st.session_state["admin_status_msg"] = (
                                f"🎉 Đã thêm nhân viên mới **{clean_manv} - {clean_tennv}** vào `Thamso_canbo.xlsx`."
                            )
                            st.rerun()

            st.markdown("---")
            st.markdown("#### 🧩 Cập nhật thông tin cán bộ (`CoSo`, `NhomQuyen`, `DonVi`)")
            with st.container(border=True):
                search_info_kw = st.text_input(
                    "🔍 Tìm cán bộ theo Mã NV hoặc Tên NV (để cập nhật thông tin):",
                    value="",
                    placeholder="Nhập mã NV (vd: 97474) hoặc tên nhân viên...",
                    key="admin_search_info_nv",
                )
                filtered_info_ma = _filter_ma_by_keyword(all_ma_nv, all_nv_labels, search_info_kw)
                selected_edit_nv = st.selectbox(
                    "Chọn cán bộ cần cập nhật thông tin:",
                    filtered_info_ma,
                    format_func=lambda x: all_nv_labels.get(x, x),
                    key="admin_edit_info_nv",
                )

                cur_row_match = df_cb[df_cb['MaNV'].astype(str).str.strip() == str(selected_edit_nv).strip()]
                cur_ten = str(cur_row_match.iloc[0]['TenNV']).strip() if not cur_row_match.empty else ""
                cur_coso = str(cur_row_match.iloc[0]['CoSo']).strip() if not cur_row_match.empty else ""
                cur_quyen = str(cur_row_match.iloc[0]['NhomQuyen']).strip().upper() if not cur_row_match.empty else "NV"
                if cur_quyen == "LD_HUB":
                    cur_quyen = "LĐ_HUB"
                elif cur_quyen == "THU KHO":
                    cur_quyen = "THỦ KHO"
                elif cur_quyen == "LDCN":
                    cur_quyen = "LĐCN"
                cur_donvi = str(cur_row_match.iloc[0]['DonVi']).strip() if not cur_row_match.empty else ""

                st.caption(f"Đang chọn: **{selected_edit_nv} - {cur_ten}**")

                edit_coso_choices = list(coso_choices)
                if cur_coso and cur_coso not in edit_coso_choices:
                    edit_coso_choices = [cur_coso] + edit_coso_choices

                edit_donvi_choices = list(donvi_choices)
                if cur_donvi and cur_donvi not in edit_donvi_choices:
                    edit_donvi_choices = [cur_donvi] + edit_donvi_choices

                edit_role_choices = list(role_choices)
                if cur_quyen and cur_quyen not in edit_role_choices:
                    edit_role_choices = [cur_quyen] + edit_role_choices

                with st.form("admin_update_canbo_info_form"):
                    u_c1, u_c2, u_c3 = st.columns(3)
                    with u_c1:
                        sel_coso_preset = st.selectbox("Chọn nhanh Cơ sở (Tên Hub/CN):", ["-- Nhập/giữ giá trị tùy chỉnh --"] + edit_coso_choices, index=0)
                        new_coso_text = st.text_input("Tên Cơ sở (`CoSo`) áp dụng:", value=cur_coso)
                    with u_c2:
                        default_role_idx = edit_role_choices.index(cur_quyen) if cur_quyen in edit_role_choices else 0
                        sel_quyen = st.selectbox("Nhóm quyền (`NhomQuyen`):", edit_role_choices, index=default_role_idx)
                        custom_quyen = st.text_input("Hoặc nhập tay `NhomQuyen` (nếu cần):", value="")
                    with u_c3:
                        sel_donvi_preset = st.selectbox("Chọn nhanh Mã Đơn vị (`DonVi`):", ["-- Nhập/giữ giá trị tùy chỉnh --"] + edit_donvi_choices, index=0)
                        new_donvi_text = st.text_input("Mã Đơn vị (`DonVi`, vd: 990.1 / 150 / 460):", value=cur_donvi)

                    ly_do_info = st.text_input("Ghi chú cập nhật:", value="Cập nhật CoSo / NhomQuyen / DonVi")
                    submit_info_cb = st.form_submit_button("💾 Lưu cập nhật CoSo / NhomQuyen / DonVi", type="primary", use_container_width=True)
                    if submit_info_cb:
                        final_coso = sel_coso_preset if sel_coso_preset != "-- Nhập/giữ giá trị tùy chỉnh --" else new_coso_text.strip()
                        if not final_coso:
                            final_coso = new_coso_text.strip()
                        final_quyen = custom_quyen.strip().upper() if custom_quyen.strip() else str(sel_quyen).strip().upper()
                        if final_quyen == "LD_HUB":
                            final_quyen = "LĐ_HUB"
                        elif final_quyen == "THU KHO":
                            final_quyen = "THỦ KHO"
                        elif final_quyen == "LDCN":
                            final_quyen = "LĐCN"

                        if new_donvi_text.strip() and new_donvi_text.strip() != cur_donvi:
                            final_donvi = new_donvi_text.strip()
                        elif sel_donvi_preset != "-- Nhập/giữ giá trị tùy chỉnh --":
                            final_donvi = sel_donvi_preset.strip()
                        else:
                            final_donvi = new_donvi_text.strip()

                        idx_u = df_cb[df_cb['MaNV'].astype(str).str.strip() == str(selected_edit_nv).strip()].index
                        if not idx_u.empty:
                            df_cb.loc[idx_u, 'CoSo'] = final_coso
                            df_cb.loc[idx_u, 'NhomQuyen'] = final_quyen
                            df_cb.loc[idx_u, 'DonVi'] = final_donvi
                            df_cb.to_excel(path_canbo, index=False)

                            new_log = pd.DataFrame([{
                                "ThoiGian": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                                "NguoiThucHien": st.session_state.get('current_manv', 'admin'),
                                "TaiKhoanDuocReset": str(selected_edit_nv).strip(),
                                "GhiChu": f"{ly_do_info.strip()} | CoSo='{final_coso}', NhomQuyen='{final_quyen}', DonVi='{final_donvi}'"
                            }])
                            if os.path.exists(log_path):
                                new_log = pd.concat([pd.read_excel(log_path), new_log], ignore_index=True)
                            new_log.to_excel(log_path, index=False)

                            st.session_state["admin_status_msg"] = (
                                f"🎉 Đã cập nhật thông tin thành công cho **{selected_edit_nv} - {cur_ten}**."
                            )
                            st.rerun()

            st.markdown("---")
            col_admin1, col_admin2 = st.columns(2)

            with col_admin1:
                st.markdown("#### 🔄 Cấp lại mật khẩu Nhân viên / KSV")
                search_reset_kw = st.text_input(
                    "🔍 Tìm theo Mã NV hoặc Tên NV (để reset mật khẩu):",
                    value="",
                    placeholder="Nhập mã NV hoặc tên...",
                    key="admin_search_reset_nv",
                )
                filtered_reset_ma = _filter_ma_by_keyword(nv_only_ma, nv_only_labels, search_reset_kw)

                with st.form("admin_reset_nv_form"):
                    selected_nv = st.selectbox(
                        "Chọn Cán Bộ cần reset mật khẩu:",
                        filtered_reset_ma,
                        format_func=lambda x: nv_only_labels.get(x, x),
                    )
                    new_default_pass = st.text_input("Mật khẩu cấp lại (mặc định):", value="00")
                    ly_do_nv = st.text_input("Lý do cấp lại:", value="Quên mật khẩu / Cấp lại theo yêu cầu")

                    submit_reset = st.form_submit_button("Xác nhận Reset Mật Khẩu NV", type="primary", use_container_width=True)
                    if submit_reset:
                        if 'TrangThai' in df_cb.columns:
                            df_cb['TrangThai'] = df_cb['TrangThai'].astype(bool)
                        else:
                            df_cb['TrangThai'] = False

                        idx = df_cb[df_cb['MaNV'].str.strip() == str(selected_nv).strip()].index
                        if not idx.empty:
                            df_cb.loc[idx, 'MatKhau'] = str(hash_password(new_default_pass.strip()))
                            df_cb.loc[idx, 'TrangThai'] = True
                            df_cb.to_excel(path_canbo, index=False)

                            new_log = pd.DataFrame([{
                                "ThoiGian": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                                "NguoiThucHien": st.session_state.get('current_manv', 'admin'),
                                "TaiKhoanDuocReset": str(selected_nv).strip(),
                                "GhiChu": ly_do_nv
                            }])
                            if os.path.exists(log_path):
                                new_log = pd.concat([pd.read_excel(log_path), new_log], ignore_index=True)
                            new_log.to_excel(log_path, index=False)

                            st.session_state["admin_status_msg"] = (
                                f"🎉 Đã reset mật khẩu thành công cho **{nv_only_labels.get(selected_nv, selected_nv)}**."
                            )
                            st.rerun()

            with col_admin2:
                st.markdown("#### 🔐 Đổi mật khẩu Admin & Cập nhật Mã khôi phục")
                with st.form("admin_self_reset_form"):
                    admin_new_pw = st.text_input("Mật khẩu mới của tài khoản Admin:", type="password")
                    admin_confirm_pw = st.text_input("Xác nhận mật khẩu mới của Admin:", type="password")
                    new_rec_key = st.text_input("Đổi Mã khôi phục dự phòng (Để trống nếu giữ nguyên):", type="password")

                    submit_admin_pw = st.form_submit_button("Cập nhật bảo mật Admin", type="primary", use_container_width=True)
                    if submit_admin_pw:
                        if admin_new_pw.strip() == "":
                            st.warning("⚠️ Mật khẩu Admin mới không được để trống!")
                        elif admin_new_pw.strip() != admin_confirm_pw.strip():
                            st.warning("⚠️ Mật khẩu xác nhận không khớp!")
                        else:
                            idx_adm = df_cb[df_cb['MaNV'].str.strip().str.lower() == 'admin'].index
                            if not idx_adm.empty:
                                df_cb.loc[idx_adm, 'MatKhau'] = str(hash_password(admin_new_pw.strip()))
                                df_cb.to_excel(path_canbo, index=False)

                            if new_rec_key.strip() != "":
                                with open(path_recovery, "w", encoding="utf-8") as f_rec:
                                    f_rec.write(hash_password(new_rec_key.strip()))

                            new_log = pd.DataFrame([{
                                "ThoiGian": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                                "NguoiThucHien": st.session_state.get('current_manv', 'admin'),
                                "TaiKhoanDuocReset": "admin",
                                "GhiChu": "Admin tự cập nhật mật khẩu / mã khôi phục"
                            }])
                            if os.path.exists(log_path):
                                new_log = pd.concat([pd.read_excel(log_path), new_log], ignore_index=True)
                            new_log.to_excel(log_path, index=False)

                            st.session_state["admin_status_msg"] = "🎉 Đã cập nhật mật khẩu Admin thành công!"
                            st.rerun()

            if os.path.exists(log_path):
                st.markdown("---")
                st.markdown("#### 📜 Nhật ký lịch sử cấp lại / đổi mật khẩu")
                df_logs = pd.read_excel(log_path)
                st.dataframe(df_logs.iloc[::-1], use_container_width=True)

        except Exception as e:
            st.error(f"❌ Lỗi xử lý dữ liệu quản trị: {e}")
    else:
        st.warning("⚠️ Không tìm thấy file `Thamso_canbo.xlsx` trong thư mục `parameters`.")

st.markdown("---")
st.markdown("<p style='text-align: center; color: gray;'>Hệ thống báo cáo nội bộ tự động hóa • Tích hợp hiển thị Web & Tải file</p>", unsafe_allow_html=True)