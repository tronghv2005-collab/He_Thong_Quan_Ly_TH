# ==============================================================================
# === KHỐI 1: CẤU HÌNH, ĐỌC/GHI EXCEL & GOOGLE SHEETS, CHUẨN HÓA & PHÂN QUYỀN ===
# ==============================================================================
import io
import json
import os
import re
import uuid
from datetime import date, datetime, time
import pandas as pd
import streamlit as st


MAX_KETLUAN_ITEMS = 10

_WHAT_DEFAULT_LINES = ["- ", "- ", "- ", "- "]
_WHY_DEFAULT_LINES = ["- ", "- ", "- "]
_WHERE_DEFAULT_LINES = ["- ", "- ", "- "]
_HOW_DEFAULT_LINES = ["- ", "- ", "- ", "- ", "- ", "- "]

CAP_DO_DINH_GIA_MAC_DINH = {
    "Cấp 1 - Cơ bản": 10,
    "Cấp 2 - Trung bình": 20,
    "Cấp 3 - Phức tạp / Trọng tâm": 35,
    "Cấp 4 - Đặc biệt / Đột xuất lớn": 50,
}

FINAL_APPROVER_OPTION = "-- Không chọn (Người duyệt hiện tại là người cuối cùng) --"

_SCORE_INT_COLS = [
    "ĐieminhGia",
    "DiemDinhGia",
    "TienDo_TP",
    "TienDo_PGD",
    "TienDo_GD",
    "ChatLuong_TP",
    "ChatLuong_PGD",
    "ChatLuong_GD",
    "PhoiHop_TP",
    "PhoiHop_PGD",
    "PhoiHop_GD",
]

_DV_EXTENDED_COLS = [
    "TrangThaiHuy",
    "LyDoHuy",
    "NgayHuy",
    "NguoiHuy",
    "HanGoc",
    "SoLanGiaHan",
    "LyDoGiaHan",
    "TrangThaiGiaHan",
    "CapDoDinhGia",
    "DiemDinhGia",
    "ĐieminhGia",
    "TienDo_TP",
    "TienDo_PGD",
    "TienDo_GD",
    "ChatLuong_TP",
    "ChatLuong_PGD",
    "ChatLuong_GD",
    "PhoiHop_TP",
    "PhoiHop_PGD",
    "PhoiHop_GD",
    "LinkChecklist",
]

_DV_TEXT_COLS = [
    "MaDauViecHeThong", "MaKetLuan", "MaDanhMucChuan", "NguonTao", "KieuGiao",
    "TieuDeViec", "What_Chuan", "What_CuTheHoa", "Why_Chuan", "Why_CuTheHoa",
    "Where_Chuan", "Where_CuTheHoa", "How_Chuan", "How_CuTheHoa",
    "PhongNhan", "MaNV_ChuTri", "DS_PhoiHop", "DS_TheoDoi", "LuongDuyet",
    "KieuPheDuyet", "ChuoiPheDuyetDichDanh", "NguoiDuyetHienTai", "HanHoanThanh",
    "TrangThaiViec", "NguoiDuyetGiaoViec", "ThoiGianDuyetGiaoViec",
    "NoiDungXuLy", "KetQuaThucHien", "FileDinhKemKetQua",
    "NguoiTrinhKetQua", "ThoiGianTrinhKetQua",
    "NguoiDuyetKetQua", "ThoiGianDuyetKetQua", "NgayTao",
] + _DV_EXTENDED_COLS

_KL_TEXT_COLS = [
    "MaKetLuan", "SoHieu", "NgayHop", "TieuDe", "ChuTri", "NguoiGiaoViec",
    "ThuKy", "NoiDungKetLuan", "ChiTietDauViecJSON", "FileVanBan",
    "TrangThaiDuyet", "NgayTao",
]

_MANV_CODE_COLS = {
    "MaNV_ChuTri", "DS_PhoiHop", "DS_TheoDoi",
    "ChuoiPheDuyetDichDanh", "NguoiDuyetHienTai", "NguoiDuyetGiaoViec",
    "NguoiTrinhKetQua", "NguoiDuyetKetQua", "NguoiGiaoViec", "ChuTri",
    "NguoiHuy",
}

_GENERAL_CODE_COLS = {
    "MaDauViecHeThong", "MaKetLuan", "SoHieu", "MaDanhMucChuan", "PhongNhan",
}


def _to_int_or_none(val):
    if val is None or (isinstance(val, float) and pd.isna(val)):
        return None
    s = str(val).strip()
    if not s or s.lower() in ("nan", "none", "nat", "null", "-"):
        return None
    s_clean = s.replace(",", "").strip()
    try:
        return int(round(float(s_clean)))
    except ValueError:
        return None


def _to_int_str(val):
    iv = _to_int_or_none(val)
    return str(iv) if iv is not None else ""


def _strip_dot_zero_text(val):
    if val is None or (isinstance(val, float) and pd.isna(val)):
        return ""
    s = str(val).strip()
    if not s or s.lower() in ("nan", "none", "nat"):
        return ""
    if re.fullmatch(r"\d+\.0+", s):
        return s.split(".", 1)[0]
    s = re.sub(r"(?<![\d.])(\d+)\.0(?=$|[\s;,|)\]→>-])", r"\1", s)
    return s


def _norm_manv_id(val):
    s = _strip_dot_zero_text(val)
    if not s:
        return ""
    for sep in [" - ", " – ", " — "]:
        if sep in s:
            left = s.split(sep, 1)[0].strip()
            if left:
                s = left
                break
    if " (" in s and s.endswith(")"):
        left = s.split(" (", 1)[0].strip()
        if left:
            s = left
    return s.upper()


def _extract_manv_list(raw_val):
    s = _strip_dot_zero_text(raw_val)
    if not s:
        return []
    parts = re.split(r"\s*(?:;|,|\||->|→|\r?\n)\s*", s)
    out = []
    for p in parts:
        p_c = _norm_manv_id(p)
        if p_c and p_c not in out:
            out.append(p_c)
    return out


def _tach_ma_tu_chuoi_ma_ten(raw_val):
    s = _strip_dot_zero_text(raw_val)
    if not s:
        return []
    tokens = re.split(r"\s*(?:;|,|\||\r?\n)\s*", s)
    out = []
    for tok in tokens:
        t = _strip_dot_zero_text(tok)
        if not t:
            continue
        head = re.split(r"\s*[-–—]\s*", t, maxsplit=1)[0]
        ma_c = _norm_manv_id(head)
        if ma_c and ma_c not in out:
            out.append(ma_c)
    return out


def _chuan_hoa_gach_dau_dong(raw_text, min_lines, prefix_title=""):
    lines_out = []
    if raw_text is not None and str(raw_text).strip():
        for raw_line in str(raw_text).splitlines():
            stripped_leading = raw_line.lstrip()
            if not stripped_leading:
                continue
            cleaned_line = re.sub(r"^(?:[-*•+]\s*|\d{1,2}[\.\)\-:]\s*)+", "", stripped_leading).strip()
            lines_out.append(f"- {cleaned_line}" if cleaned_line else "- ")

    if not lines_out and prefix_title:
        lines_out.append(f"- {str(prefix_title).strip()}")

    while len(lines_out) < int(min_lines):
        lines_out.append("- ")

    return "\n".join(lines_out)


def _chuan_hoa_df_chuoi(df, text_cols):
    if df is None or df.empty:
        return pd.DataFrame(columns=text_cols)
    out = df.copy()
    for c in text_cols:
        if c not in out.columns:
            out[c] = ""
        out[c] = out[c].astype(object)
        if c in _SCORE_INT_COLS:
            out[c] = out[c].apply(_to_int_str)
        elif c in _MANV_CODE_COLS or c in _GENERAL_CODE_COLS:
            out[c] = out[c].apply(_strip_dot_zero_text)
        else:
            out[c] = out[c].apply(
                lambda v: ""
                if v is None
                or (isinstance(v, float) and pd.isna(v))
                or str(v).strip().lower() in ("nan", "none", "nat")
                else str(v).strip(" \t\r")
            )
    return out


def _ensure_dirs(base_dir):
    safe_base = base_dir or os.getcwd()
    shared_data_dir = os.path.join(safe_base, "data_source")
    params_dir = os.path.join(safe_base, "parameters")
    vanban_dir = os.path.join(safe_base, "templates", "van_ban_ket_luan")
    attach_root_dir = os.path.join(safe_base, "templates", "file_dinh_kem")
    os.makedirs(shared_data_dir, exist_ok=True)
    os.makedirs(params_dir, exist_ok=True)
    os.makedirs(vanban_dir, exist_ok=True)
    os.makedirs(attach_root_dir, exist_ok=True)
    return shared_data_dir, vanban_dir


def _tim_file_thamso_giaoviec(base_dir, active_data_dir, candidates, prefer_params_first=True):
    b_dir = base_dir or os.getcwd()
    if prefer_params_first:
        search_dirs = [
            os.path.join(b_dir, "parameters"),
            os.path.join(os.getcwd(), "parameters"),
            os.path.join(b_dir, "python", "parameters"),
            os.path.join(b_dir, "python", "prameters"),
        ]
        if active_data_dir:
            search_dirs.append(active_data_dir)
        search_dirs.extend([
            os.path.join(b_dir, "data_source"),
            b_dir,
        ])
    else:
        search_dirs = []
        if active_data_dir:
            search_dirs.append(active_data_dir)
        search_dirs.extend([
            os.path.join(b_dir, "parameters"),
            os.path.join(os.getcwd(), "parameters"),
            os.path.join(b_dir, "python", "prameters"),
            os.path.join(b_dir, "python", "parameters"),
            os.path.join(b_dir, "data_source"),
            b_dir,
        ])

    for d in search_dirs:
        if not d or not os.path.exists(d):
            continue
        for fname in candidates:
            p = os.path.join(d, fname)
            if os.path.exists(p) and os.path.isfile(p):
                return p
    return None


def _chuan_hoa_url_checklist(raw_url):
    u = str(raw_url or "").strip()
    if not u or u.lower() in ("nan", "none", "nat"):
        return ""
    if re.match(r"^(https?://|file://)", u, flags=re.IGNORECASE):
        return u
    if u.startswith("www."):
        return f"https://{u}"
    return u


def _phan_tach_danh_sach_link_checklist(raw_val):
    s = str(raw_val or "").strip()
    if not s or s.lower() in ("nan", "none", "nat"):
        return []
    return [part.strip() for part in re.split(r"[;\r\n]+", s) if part.strip()]


@st.cache_data(show_spinner=False)
def _load_checklist_workbook_cached(path_str, sheet_name=""):
    if not path_str or not os.path.exists(path_str):
        return pd.DataFrame(), []
    ext = os.path.splitext(path_str)[1].lower()
    engine = "xlrd" if ext == ".xls" else "openpyxl"
    xls = pd.ExcelFile(path_str, engine=engine)
    sheet_names = list(xls.sheet_names)
    target_sheet = sheet_name if sheet_name in sheet_names else (sheet_names[0] if sheet_names else "")
    if not target_sheet:
        return pd.DataFrame(), sheet_names
    df_chk = pd.read_excel(xls, sheet_name=target_sheet)
    df_chk.columns = [str(c).strip() for c in df_chk.columns]
    df_chk = df_chk.dropna(how="all").reset_index(drop=True)
    return df_chk, sheet_names


@st.cache_data(show_spinner=False)
def _load_web_checklist_cached(url_str):
    if not url_str:
        return pd.DataFrame(), ""
    csv_url = url_str
    m_gsheet = re.search(r"https://docs\.google\.com/spreadsheets/d/([a-zA-Z0-9-_]+)", url_str)
    if m_gsheet:
        sheet_id = m_gsheet.group(1)
        m_gid = re.search(r"[?&]gid=(\d+)", url_str)
        gid = m_gid.group(1) if m_gid else "0"
        csv_url = f"https://docs.google.com/spreadsheets/d/{sheet_id}/export?format=csv&gid={gid}"

    if csv_url.lower().endswith(".csv") or "export?format=csv" in csv_url:
        df_w = pd.read_csv(csv_url)
        df_w.columns = [str(c).strip() for c in df_w.columns]
        return df_w.dropna(how="all").reset_index(drop=True), csv_url

    tables = pd.read_html(url_str)
    if tables:
        df_t = tables[0]
        df_t.columns = [str(c).strip() for c in df_t.columns]
        return df_t.dropna(how="all").reset_index(drop=True), url_str
    return pd.DataFrame(), url_str


def _doc_sheet_checklist_tu_link(link_item, base_dir="", active_data_dir=""):
    raw = str(link_item or "").strip()
    if "#" in raw:
        file_part, sheet_part = raw.split("#", 1)
        file_part = file_part.strip()
        sheet_part = sheet_part.strip()
    else:
        file_part, sheet_part = raw, ""

    b_dir = base_dir or os.getcwd()
    fname_only = os.path.basename(file_part) if file_part else "checklist_nq1.xlsx"
    search_dirs = [
        os.path.join(b_dir, "parameters"),
        os.path.join(os.getcwd(), "parameters"),
        os.path.join(os.path.dirname(os.path.abspath(__file__)), "parameters"),
    ]
    if active_data_dir:
        search_dirs.append(active_data_dir)
    search_dirs.extend([
        os.path.join(b_dir, "data_source"),
        b_dir,
        os.getcwd(),
    ])

    candidates = []
    if file_part:
        candidates.append(file_part)
        candidates.append(os.path.join(b_dir, file_part))
        candidates.append(os.path.join(os.getcwd(), file_part))
    for d in search_dirs:
        if d and fname_only:
            candidates.append(os.path.join(d, fname_only))

    resolved = next((p for p in candidates if p and os.path.exists(p) and os.path.isfile(p)), None)
    if not resolved:
        return (
            None,
            file_part,
            sheet_part,
            f"Không tìm thấy file `{fname_only}` trong thư mục `parameters/`.",
        )

    try:
        df_chk, sheet_names = _load_checklist_workbook_cached(resolved, sheet_part)
        target_sheet = sheet_part if sheet_part in sheet_names else (sheet_names[0] if sheet_names else "")
        return df_chk, resolved, target_sheet, ""
    except Exception as ex:
        return None, resolved, sheet_part, f"Không đọc được sheet `{sheet_part}` từ `{resolved}`: {ex}"


def _hien_thi_checklist_huong_dan(
    link_val, ma_viec="", prefix_key="chk", base_dir="", active_data_dir="", expanded_default=True
):
    items = _phan_tach_danh_sach_link_checklist(link_val)
    if not items:
        st.caption("📋 Checklist tham khảo trong `parameters/`: *(Chưa gắn đường link checklist cho đầu việc này)*")
        return

    safe_ma = re.sub(r"[^A-Za-z0-9_-]", "_", str(ma_viec or "item"))
    safe_prefix = re.sub(r"[^A-Za-z0-9_-]", "_", str(prefix_key or "chk"))
    with st.container(border=True):
        st.markdown(f"**📋 Checklist tham khảo khi thực hiện (`{len(items)}` liên kết)**")
        for idx, raw_item in enumerate(items, 1):
            clean_item = _chuan_hoa_url_checklist(raw_item)
            if re.match(r"^https?://", clean_item, flags=re.IGNORECASE):
                c1, c2 = st.columns([3.2, 1.3])
                c1.markdown(f"- **Checklist {idx}:** `{clean_item}`")
                c2.link_button("🔗 Mở liên kết", url=clean_item, use_container_width=True)
                with st.expander(f"📥 Đọc bảng dữ liệu từ liên kết {idx}", expanded=False):
                    try:
                        df_web, src_used = _load_web_checklist_cached(clean_item)
                        if not df_web.empty:
                            st.caption(f"Nguồn đọc: `{src_used}` ({len(df_web)} dòng)")
                            st.dataframe(df_web, use_container_width=True, hide_index=True)
                        else:
                            st.info("Liên kết không có bảng dữ liệu trực tiếp hoặc cần quyền truy cập trình duyệt.")
                    except Exception as ex_w:
                        st.caption(f"Không tự đọc bảng trực tiếp từ liên kết này ({ex_w}) — hãy dùng nút **Mở liên kết** bên cạnh.")
                continue

            with st.expander(
                f"📖 Mở đọc Checklist {idx}: `{raw_item}`",
                expanded=bool(expanded_default and len(items) == 1 and idx == 1),
            ):
                df_chk, resolved, sheet_name, err_msg = _doc_sheet_checklist_tu_link(
                    raw_item, base_dir=base_dir, active_data_dir=active_data_dir
                )
                if err_msg:
                    st.warning(err_msg)
                    continue

                st.caption(f"File tham số: `{resolved}` | Sheet: **`{sheet_name}`** ({len(df_chk)} dòng)")
                f1, f2 = st.columns(2)
                df_show = df_chk.copy()

                if "NhomTruongHop" in df_show.columns:
                    nhom_opts = ["Tất cả"] + sorted(
                        [str(x) for x in df_show["NhomTruongHop"].dropna().unique() if str(x).strip()]
                    )
                    chon_nhom = f1.selectbox(
                        "Lọc theo nhóm / trường hợp",
                        nhom_opts,
                        key=f"{safe_prefix}_nhom_{safe_ma}_{idx}",
                    )
                    if chon_nhom != "Tất cả":
                        df_show = df_show[df_show["NhomTruongHop"].astype(str) == chon_nhom]

                if "NguoiThucHien" in df_show.columns:
                    vai_tro_opts = ["Tất cả"] + sorted(
                        [str(x) for x in df_show["NguoiThucHien"].dropna().unique() if str(x).strip()]
                    )
                    chon_vt = f2.selectbox(
                        "Lọc theo người thực hiện",
                        vai_tro_opts,
                        key=f"{safe_prefix}_vt_{safe_ma}_{idx}",
                    )
                    if chon_vt != "Tất cả":
                        df_show = df_show[df_show["NguoiThucHien"].astype(str) == chon_vt]

                st.dataframe(df_show, use_container_width=True, hide_index=True)


@st.cache_data(show_spinner=False)
def _load_daumuc_giaoviec_cached(path_str):
    if not path_str or not os.path.exists(path_str):
        return pd.DataFrame(), pd.DataFrame()
    ext = os.path.splitext(path_str)[1].lower()
    engine = "xlrd" if ext == ".xls" else "openpyxl"
    xls = pd.ExcelFile(path_str, engine=engine)

    sheet_c2 = next(
        (s for s in xls.sheet_names if str(s).strip().lower() == "danhmuc_c2_webapp"),
        None,
    )
    if sheet_c2:
        sheet_dm = sheet_c2
    else:
        preferred_sheets = [
            "DanhMuc_DauViec",
            "DanhMuc_CongViec",
            "Thamso_danhmuc_congviec",
            "CongViec_ThuongXuyen",
        ]
        sheet_dm = next((s for s in preferred_sheets if s in xls.sheet_names), xls.sheet_names[0])

    df_dm = pd.read_excel(xls, sheet_name=sheet_dm, dtype=str)
    df_pc = (
        pd.read_excel(xls, sheet_name="PhanCong_MacDinh", dtype=str)
        if "PhanCong_MacDinh" in xls.sheet_names
        else pd.DataFrame()
    )
    df_dm.columns = [str(c).strip() for c in df_dm.columns]
    df_dm = df_dm.dropna(how="all")
    if "TrangThai" in df_dm.columns:
        df_dm = df_dm[
            df_dm["TrangThai"].fillna("Đang dùng").astype(str).str.strip() != "Ngưng dùng"
        ].copy()
    if not df_pc.empty:
        df_pc.columns = [str(c).strip() for c in df_pc.columns]
        df_pc = df_pc.dropna(how="all").reset_index(drop=True)
    return df_dm.reset_index(drop=True), df_pc


@st.cache_data(show_spinner=False)
def _load_phonghub_cached(path_str):
    if not path_str or not os.path.exists(path_str):
        return pd.DataFrame(columns=["Tenphonghub", "Maphonghub", "TP", "PGĐPT"])
    ext = os.path.splitext(path_str)[1].lower()
    engine = "xlrd" if ext == ".xls" else "openpyxl"
    xls = pd.ExcelFile(path_str, engine=engine)
    sheet_name = "PhongHUB" if "PhongHUB" in xls.sheet_names else xls.sheet_names[0]
    df_ph = pd.read_excel(xls, sheet_name=sheet_name, dtype=str)
    if df_ph is None or df_ph.empty:
        return pd.DataFrame(columns=["Tenphonghub", "Maphonghub", "TP", "PGĐPT"])

    out = df_ph.copy()
    out.columns = [str(c).strip() for c in out.columns]
    col_map = {c.upper().replace("_", "").replace(" ", ""): c for c in out.columns}

    def _map_col(target, aliases):
        if target in out.columns:
            return
        for al in aliases:
            k = al.upper().replace("_", "").replace(" ", "")
            if k in col_map:
                out[target] = out[col_map[k]]
                return
        out[target] = ""

    _map_col("Tenphonghub", ["Tenphonghub", "TenPhongHub", "TEN PHONG HUB", "TENPHONG", "TEN_PHONG", "PHONG", "DONVI"])
    _map_col("Maphonghub", ["Maphonghub", "MaPhongHub", "MA PHONG HUB", "MAPHONG", "MA_PHONG", "MAPH"])
    _map_col("TP", ["TP", "TRUONGPHONG", "TRUONG_PHONG", "LDPHONG"])
    _map_col("PGĐPT", ["PGĐPT", "PGDPT", "PGĐ_PT", "PGD_PT", "PGD PHU TRACH", "PGĐ PHỤ TRÁCH"])

    for col in ["Tenphonghub", "Maphonghub", "TP", "PGĐPT"]:
        out[col] = out[col].apply(_strip_dot_zero_text)

    out = out[(out["Maphonghub"] != "") | (out["Tenphonghub"] != "")].copy()
    out["Maphonghub"] = out.apply(
        lambda r: r["Maphonghub"] if r["Maphonghub"] else re.sub(r"\W+", "_", r["Tenphonghub"]).upper(),
        axis=1,
    )
    out["Tenphonghub"] = out.apply(
        lambda r: r["Tenphonghub"] if r["Tenphonghub"] else r["Maphonghub"],
        axis=1,
    )
    return out.reset_index(drop=True)


def _chuan_hoa_canbo_4cot(df_cb, df_phonghub=None):
    out = df_cb.copy()
    out.columns = [str(c).strip() for c in out.columns]
    norm_col_map = {
        re.sub(r"[^A-Z0-9À-Ỹ]", "", c.upper()): c for c in out.columns
    }

    def _find_col(candidates):
        for cand in candidates:
            key = re.sub(r"[^A-Z0-9À-Ỹ]", "", cand.upper())
            if key in norm_col_map:
                return norm_col_map[key]
        return None

    def _ensure_col(target, candidates, default_val=""):
        if target in out.columns:
            return
        found = _find_col(candidates)
        if found:
            out[target] = out[found]
        else:
            out[target] = default_val

    _ensure_col("Maphonghub", ["Maphonghub", "MaPhongHub", "MAPHONG", "MA_PHONG", "MAPH"])
    _ensure_col("PHONG", ["PHONG", "PHONGBAN", "DONVI", "DON_VI", "TENPHONGHUB", "TENPHONG"], "")
    _ensure_col("DonVi", ["DonVi", "DONVI", "DON_VI"], "")
    _ensure_col("NhomQuyen", ["NhomQuyen", "NHOMQUYEN", "NHOM_QUYEN"], "")
    _ensure_col("PGĐ PT", ["PGĐPT", "PGDPT", "PGĐ_PT", "PGD_PT", "PGDPHUTRACH"], "")
    _ensure_col("TT", ["TT", "TRUNGTAM", "TRUNG_TAM", "KHOI", "MA_TT", "MATT"], "")

    capbac_col = _find_col(["CAPBAC", "CAP_BAC", "CẤP BẬC"])
    out["_CAPBAC_GV"] = out[capbac_col].fillna("").astype(str).str.strip() if capbac_col else ""

    ma_col = _find_col(["MaNV", "MANV", "MA_NV", "Mã NV", "MaCanBo", "MACANBO"])
    ten_col = _find_col(["TenNV", "TENNV", "HoTen", "HOTEN", "Họ tên", "TenCanBo", "TENCANBO"])

    out["_MA_NV"] = out[ma_col].apply(_norm_manv_id) if ma_col else [str(i + 1) for i in range(len(out))]
    out = out[out["_MA_NV"] != ""].copy()

    def _clean_ten_nv(row_obj):
        ma_v = str(row_obj.get("_MA_NV", "") or "").strip()
        ten_v = str(row_obj.get(ten_col, "") or "").strip() if ten_col else ""
        if not ten_v or ten_v.lower() in ("nan", "none", "nat"):
            return ma_v
        for sep in [" - ", " — ", " – "]:
            prefix = f"{ma_v}{sep}"
            if ma_v and ten_v.upper().startswith(prefix.upper()):
                return ten_v[len(prefix):].strip() or ma_v
        return ten_v

    out["_TEN_NV"] = out.apply(_clean_ten_nv, axis=1)
    out = out.drop_duplicates(subset=["_MA_NV"], keep="first").copy()
    out["Maphonghub"] = out["Maphonghub"].apply(_strip_dot_zero_text)
    out["PHONG"] = out["PHONG"].fillna("").astype(str).str.strip()
    out["DonVi"] = out["DonVi"].apply(_strip_dot_zero_text)
    out["NhomQuyen"] = out["NhomQuyen"].fillna("").astype(str).str.strip()
    out["TT"] = out["TT"].apply(_strip_dot_zero_text)

    if df_phonghub is not None and not df_phonghub.empty:
        ma_to_ten = dict(zip(df_phonghub["Maphonghub"].str.upper(), df_phonghub["Tenphonghub"]))
        ten_to_ma = dict(zip(df_phonghub["Tenphonghub"].str.upper(), df_phonghub["Maphonghub"]))
        ma_to_pgd = dict(zip(df_phonghub["Maphonghub"].str.upper(), df_phonghub["PGĐPT"]))
        ten_to_pgd = dict(zip(df_phonghub["Tenphonghub"].str.upper(), df_phonghub["PGĐPT"]))

        def _resolve_ma_phong(r):
            ph = str(r.get("PHONG", "") or "").strip()
            mph = _strip_dot_zero_text(r.get("Maphonghub", ""))
            dv = _strip_dot_zero_text(r.get("DonVi", ""))
            for cand in (ph, mph, dv):
                if cand:
                    return ten_to_ma.get(cand.upper(), cand)
            return ""

        def _resolve_ten_phong(r):
            ph = str(r.get("PHONG", "") or "").strip()
            mph = _strip_dot_zero_text(r.get("Maphonghub", ""))
            dv = _strip_dot_zero_text(r.get("DonVi", ""))
            for cand in (ph, mph, dv):
                if cand and cand.upper() in ma_to_ten:
                    return ma_to_ten[cand.upper()]
            return ph or mph or dv

        out["_MA_PHONG"] = out.apply(_resolve_ma_phong, axis=1)
        out["_TEN_PHONG"] = out.apply(_resolve_ten_phong, axis=1)

        def _resolve_pgd_pt(r):
            cur_pgd = _strip_dot_zero_text(r.get("PGĐ PT", ""))
            if cur_pgd:
                return cur_pgd
            mph = str(r.get("_MA_PHONG", "") or "").strip().upper()
            tph = str(r.get("_TEN_PHONG", "") or "").strip().upper()
            return _strip_dot_zero_text(ma_to_pgd.get(mph, "") or ten_to_pgd.get(tph, ""))

        out["PGĐ PT"] = out.apply(_resolve_pgd_pt, axis=1)
    else:
        out["_MA_PHONG"] = out.apply(lambda r: r["PHONG"] or r["Maphonghub"] or r["DonVi"], axis=1)
        out["_TEN_PHONG"] = out.apply(lambda r: r["PHONG"] or r["Maphonghub"] or r["DonVi"], axis=1)

    def _build_label(r):
        don_vi_txt = r["_TEN_PHONG"] or r["_MA_PHONG"] or r.get("DonVi") or "Chưa rõ đơn vị"
        cb_txt = r.get("_CAPBAC_GV") or r.get("NhomQuyen") or ""
        suffix = f" [{cb_txt}]" if cb_txt else ""
        return f"{r['_MA_NV']} — {r['_TEN_NV']} ({don_vi_txt}){suffix}"

    out["_LABEL_GV"] = out.apply(_build_label, axis=1)
    return out.reset_index(drop=True)


def _lay_thong_tin_canbo_actor(current_manv, current_user="", df_cb_gv=None, df_phonghub=None):
    ma_actor = _lay_ma_nv_nguoi_dung(current_manv, current_user, df_cb_gv=df_cb_gv)
    capbac = ""
    phong_raw = ""
    ma_phong = ""
    ten_phong = ""
    tt_val = ""

    if ma_actor and df_cb_gv is not None and not df_cb_gv.empty:
        matched = df_cb_gv[df_cb_gv["_MA_NV"].astype(str).str.strip().str.upper() == ma_actor.upper()]
        if not matched.empty:
            r0 = matched.iloc[0]
            capbac = str(r0.get("_CAPBAC_GV", "") or "").strip()
            phong_raw = str(r0.get("PHONG", "") or "").strip()
            ma_phong, ten_phong, _ = _lay_phong_cua_canbo_duoc_phe_duyet(
                ma_actor, df_cb_gv=df_cb_gv, df_phonghub=df_phonghub
            )
            tt_val = _strip_dot_zero_text(r0.get("TT", ""))

    cb_u = re.sub(r"\s+", " ", capbac.upper())
    is_pho_phong_tro_len = any(
        kw in cb_u
        for kw in (
            "GIÁM ĐỐC", "GIAM DOC", "GĐ", "GD",
            "PGĐ", "PGD", "PHÓ GIÁM ĐỐC", "PHO GIAM DOC",
            "TRƯỞNG PHÒNG", "TRUONG PHONG", "TP",
            "PHÓ TRƯỞNG PHÒNG", "PHO TRUONG PHONG", "PTP",
        )
    )
    return {
        "ma_nv": ma_actor,
        "capbac": capbac,
        "capbac_u": cb_u,
        "phong_raw": phong_raw,
        "ma_phong": ma_phong,
        "ten_phong": ten_phong,
        "tt": tt_val,
        "is_pho_phong_tro_len": is_pho_phong_tro_len,
    }


def _lay_phong_cua_canbo_duoc_phe_duyet(ma_nv_cb, df_cb_gv=None, df_phonghub=None):
    ma_cb = _norm_manv_id(ma_nv_cb)
    phong_raw = ""

    if ma_cb and df_cb_gv is not None and not df_cb_gv.empty:
        ma_col = "_MA_NV" if "_MA_NV" in df_cb_gv.columns else ("MaNV" if "MaNV" in df_cb_gv.columns else None)
        if ma_col:
            matched_cb = df_cb_gv[df_cb_gv[ma_col].apply(_norm_manv_id) == ma_cb]
            if not matched_cb.empty:
                r_cb = matched_cb.iloc[0]
                for col_p in ["PHONG", "_MA_PHONG", "Maphonghub", "DonVi", "_TEN_PHONG"]:
                    if col_p in matched_cb.columns:
                        val_p = _strip_dot_zero_text(r_cb.get(col_p, ""))
                        if val_p:
                            phong_raw = val_p
                            break

    phong_raw_u = phong_raw.strip().upper()
    ma_phong_hub = phong_raw
    ten_phong_hub = phong_raw

    if phong_raw_u and df_phonghub is not None and not df_phonghub.empty:
        matched_ph = df_phonghub[
            (df_phonghub["Maphonghub"].astype(str).str.strip().str.upper() == phong_raw_u)
            | (df_phonghub["Tenphonghub"].astype(str).str.strip().str.upper() == phong_raw_u)
        ]
        if not matched_ph.empty:
            r_ph = matched_ph.iloc[0]
            ma_phong_hub = _strip_dot_zero_text(r_ph.get("Maphonghub", "")) or phong_raw
            ten_phong_hub = str(r_ph.get("Tenphonghub", "") or ma_phong_hub).strip()

    return ma_phong_hub, ten_phong_hub, phong_raw


def _lay_lanh_dao_theo_phonghub(df_phonghub, df_cb_gv, ma_phong_chon):
    ma_p = _strip_dot_zero_text(ma_phong_chon)
    if not ma_p:
        return [], [], ""

    tp_list = []
    pgd_list = []
    ten_phong = ma_p
    ma_phong_chuan = ma_p

    if df_phonghub is not None and not df_phonghub.empty:
        matched = df_phonghub[
            (df_phonghub["Maphonghub"].astype(str).str.strip().str.upper() == ma_p.upper())
            | (df_phonghub["Tenphonghub"].astype(str).str.strip().str.upper() == ma_p.upper())
        ]
        if not matched.empty:
            r0 = matched.iloc[0]
            ma_phong_chuan = _strip_dot_zero_text(r0.get("Maphonghub", "")) or ma_p
            ten_phong = str(r0.get("Tenphonghub", "") or ma_phong_chuan).strip()
            for ma_tp in _tach_ma_tu_chuoi_ma_ten(r0.get("TP", "")):
                if ma_tp and ma_tp not in tp_list:
                    tp_list.append(ma_tp)
            for ma_pgd in _tach_ma_tu_chuoi_ma_ten(r0.get("PGĐPT", "")):
                if ma_pgd and ma_pgd not in pgd_list:
                    pgd_list.append(ma_pgd)

    return tp_list, pgd_list, ten_phong


def _goi_y_nhom_canbo_theo_capbac(df_cb_gv, keywords):
    if df_cb_gv is None or df_cb_gv.empty:
        return []
    kw_set = {re.sub(r"\s+", " ", k.strip().upper()) for k in keywords if k and k.strip()}
    matched = []
    for _, r in df_cb_gv.iterrows():
        ma = _norm_manv_id(r.get("_MA_NV", ""))
        cb = re.sub(r"\s+", " ", str(r.get("_CAPBAC_GV", "") or "").strip().upper())
        if not ma or not cb:
            continue
        is_hit = cb in kw_set
        if not is_hit:
            for k in kw_set:
                if k in {"GIÁM ĐỐC", "GIAM DOC", "GĐ", "GD"} and ("PHÓ" in cb or "PHO" in cb):
                    continue
                if k in {"TRƯỞNG PHÒNG", "TRUONG PHONG", "TP"} and ("PHÓ" in cb or "PHO" in cb):
                    continue
                if k in cb:
                    is_hit = True
                    break
        if is_hit and ma not in matched:
            matched.append(ma)
    return matched


def _la_giao_viec_thuong_xuyen(row_v):
    nguon = str(row_v.get("NguonTao", "") or "").strip().lower()
    ma_dm = _strip_dot_zero_text(row_v.get("MaDanhMucChuan", ""))
    if nguon.startswith("2") or "thường xuyên" in nguon or "công việc cấp 2" in nguon:
        return True
    if ma_dm and not _strip_dot_zero_text(row_v.get("MaKetLuan", "")):
        return True
    return False


def _phan_loai_cap_cong_viec(row_v):
    nguon = str(row_v.get("NguonTao", "") or "").strip().lower()
    ma_kl = _strip_dot_zero_text(row_v.get("MaKetLuan", ""))
    ma_dm = _strip_dot_zero_text(row_v.get("MaDanhMucChuan", ""))
    if "công việc tt" in nguon or nguon.startswith("tt") or "trung tâm" in nguon and "phát sinh" in nguon:
        return "Công việc TT"
    if nguon.startswith("3") or "phát sinh" in nguon:
        return "Công việc TT"
    if nguon.startswith("2") or "thường xuyên" in nguon or "cấp 2" in nguon or (ma_dm and not ma_kl):
        return "Cấp 2"
    return "Cấp 1"


def _suy_ra_tt_tu_phong(phong_val, df_cb_gv=None, df_phonghub=None):
    p_clean = _strip_dot_zero_text(phong_val)
    p_up = p_clean.upper()
    if df_cb_gv is not None and not df_cb_gv.empty and "TT" in df_cb_gv.columns and p_up:
        sub = df_cb_gv[
            (df_cb_gv["_MA_PHONG"].astype(str).str.strip().str.upper() == p_up)
            | (df_cb_gv["PHONG"].astype(str).str.strip().str.upper() == p_up)
            | (df_cb_gv["_TEN_PHONG"].astype(str).str.strip().str.upper() == p_up)
        ]
        if not sub.empty:
            tts = [str(x).strip() for x in sub["TT"].dropna().tolist() if str(x).strip()]
            if tts:
                return tts[0]
    if p_up.startswith("990."):
        return "990"
    if p_up in {"990", "TT", "TRUNGTAM", "TRUNG TÂM"}:
        return "990"
    return p_clean or "CHUA_RO_TT"


def _co_quyen_chot_hoan_thanh_thuong_xuyen(ma_nv, current_role="", df_cb_gv=None):
    role_u = str(current_role or "").strip().upper()
    ma_c = _norm_manv_id(ma_nv)
    ptp_ids = set(_goi_y_nhom_canbo_theo_capbac(df_cb_gv, ["PHÓ TRƯỞNG PHÒNG", "PHO TRUONG PHONG", "PTP"]))
    if ma_c and ma_c in ptp_ids:
        return False
    if role_u in {"PTP", "PHÓ TRƯỞNG PHÒNG", "PHO TRUONG PHONG"}:
        return False
    if role_u in {"ADMIN", "TP", "TRƯỞNG PHÒNG", "TRUONG PHONG", "PGD", "PGĐ", "PGĐPT", "PGĐ PT", "GD", "GĐ", "GIÁM ĐỐC", "GIAM DOC"}:
        return True
    allowed_ids = set(
        _goi_y_nhom_canbo_theo_capbac(
            df_cb_gv,
            ["TRƯỞNG PHÒNG", "TRUONG PHONG", "TP", "PHÓ GIÁM ĐỐC", "PHO GIAM DOC", "PGĐ", "PGD", "GIÁM ĐỐC", "GIAM DOC", "GĐ", "GD"],
        )
    )
    return bool(ma_c and ma_c in allowed_ids)


def _xac_dinh_chuc_danh_va_quyen_cham_diem(
    row_dv, target_manv, current_user="", current_role="", df_cb_gv=None, df_phonghub=None
):
    ma_nguoi_phe_duyet = _lay_ma_nv_nguoi_dung(target_manv, current_user, df_cb_gv=df_cb_gv)
    role_u = str(current_role or "").strip().upper()

    ma_cb_duoc_phe_duyet = _norm_manv_id(row_dv.get("MaNV_ChuTri", ""))
    ma_phong_hub, ten_phong_hub, phong_raw = _lay_phong_cua_canbo_duoc_phe_duyet(
        ma_cb_duoc_phe_duyet, df_cb_gv=df_cb_gv, df_phonghub=df_phonghub
    )
    phong_label = ten_phong_hub or ma_phong_hub or phong_raw or "—"

    gd_ids = set(_goi_y_nhom_canbo_theo_capbac(df_cb_gv, ["GIÁM ĐỐC", "GIAM DOC", "GĐ", "GD"]))
    is_gd = (role_u in {"GD", "GĐ", "GIÁM ĐỐC", "GIAM DOC"}) or (
        ma_nguoi_phe_duyet and ma_nguoi_phe_duyet in gd_ids
    )

    if is_gd:
        return {
            "can_score": True,
            "tag": "GD",
            "label_chuc_danh": "Giám đốc (GD)",
            "ly_do": (
                f"Giám đốc duyệt hoàn thành cho CB {ma_cb_duoc_phe_duyet or '—'} (Phòng: {phong_label}) "
                "-> cập nhật TienDo_GD, ChatLuong_GD, PhoiHop_GD."
            ),
            "phong_canbo": ma_phong_hub,
        }

    tp_phong, pgd_phong, _ = _lay_lanh_dao_theo_phonghub(
        df_phonghub, df_cb_gv, ma_phong_hub or phong_raw
    )
    tp_phong_set = {_norm_manv_id(x) for x in tp_phong if _norm_manv_id(x)}
    pgd_phong_set = {_norm_manv_id(x) for x in pgd_phong if _norm_manv_id(x)}

    if ma_nguoi_phe_duyet and ma_nguoi_phe_duyet in tp_phong_set:
        return {
            "can_score": True,
            "tag": "TP",
            "label_chuc_danh": f"Trưởng phòng ({phong_label})",
            "ly_do": (
                f"Người phê duyệt ({ma_nguoi_phe_duyet}) là TP của phòng {phong_label} "
                f"(CB được phê duyệt: {ma_cb_duoc_phe_duyet or '—'}) -> cập nhật TienDo_TP, ChatLuong_TP, PhoiHop_TP."
            ),
            "phong_canbo": ma_phong_hub,
        }

    if ma_nguoi_phe_duyet and ma_nguoi_phe_duyet in pgd_phong_set:
        return {
            "can_score": True,
            "tag": "PGD",
            "label_chuc_danh": f"PGĐ Phụ trách ({phong_label})",
            "ly_do": (
                f"Người phê duyệt ({ma_nguoi_phe_duyet}) là PGĐPT của phòng {phong_label} "
                f"(CB được phê duyệt: {ma_cb_duoc_phe_duyet or '—'}) -> cập nhật TienDo_PGD, ChatLuong_PGD, PhoiHop_PGD."
            ),
            "phong_canbo": ma_phong_hub,
        }

    return {
        "can_score": False,
        "tag": "",
        "label_chuc_danh": "Chỉ phê duyệt (Không chấm điểm)",
        "ly_do": (
            f"Người phê duyệt ({ma_nguoi_phe_duyet or '—'}) không phải TP/PGĐPT của phòng `{phong_label}` "
            f"(CB được phê duyệt: `{ma_cb_duoc_phe_duyet or '—'}`) — 3 ô chấm điểm khóa mờ, không cho nhập."
        ),
        "phong_canbo": ma_phong_hub,
    }


def _goi_y_theo_doi_4cot(df_cb_gv, ma_nv_chu_tri, ma_phong_chon="", df_phonghub=None):
    goi_y = []
    ma_ct_clean = _norm_manv_id(ma_nv_chu_tri)
    ma_ph_cb, _, _ = _lay_phong_cua_canbo_duoc_phe_duyet(
        ma_ct_clean, df_cb_gv=df_cb_gv, df_phonghub=df_phonghub
    )
    phong_target = _strip_dot_zero_text(ma_ph_cb or ma_phong_chon)

    tp_phong, pgd_phong, _ = _lay_lanh_dao_theo_phonghub(df_phonghub, df_cb_gv, phong_target)
    for nv in (tp_phong + pgd_phong):
        if nv and nv != ma_ct_clean and nv not in goi_y:
            goi_y.append(nv)

    return goi_y


def _parse_ketluan_items(row_kl):
    raw_json = str(row_kl.get("ChiTietDauViecJSON", "") or "").strip()
    if raw_json:
        try:
            data = json.loads(raw_json)
            if isinstance(data, list) and data:
                out = []
                for idx, it in enumerate(data, start=1):
                    out.append({
                        "stt": _to_int_or_none(it.get("stt")) or idx,
                        "noi_dung": str(it.get("noi_dung", "") or "").strip(),
                        "what": str(it.get("what", "") or "").strip(),
                        "why": str(it.get("why", "") or "").strip(),
                        "where": str(it.get("where", "") or "").strip(),
                        "how": str(it.get("how", "") or "").strip(),
                        "nguoi_dv": _strip_dot_zero_text(it.get("nguoi_dv", "")),
                        "thoi_han": str(it.get("thoi_han", "") or "").strip(),
                    })
                return out
        except Exception:
            pass

    noi_dung_text = str(row_kl.get("NoiDungKetLuan", "") or "")
    items = []
    for line in noi_dung_text.splitlines():
        cleaned = line.strip()
        if not cleaned:
            continue
        cleaned = re.sub(r"^(?:[-*•+]\s*|\d{1,2}[\.\)\-:]\s*)+", "", cleaned).strip()
        if len(cleaned) >= 2:
            items.append({
                "stt": len(items) + 1,
                "noi_dung": cleaned,
                "what": "",
                "why": "",
                "where": "",
                "how": "",
                "nguoi_dv": "",
                "thoi_han": "",
            })
        if len(items) >= MAX_KETLUAN_ITEMS:
            break
    return items


def _format_ketluan_items_text(items_list):
    if not items_list:
        return "(Chưa có đầu việc kết luận nào được nhập)"
    lines = []
    for idx, it in enumerate(items_list, start=1):
        stt = it.get("stt", idx)
        nd = str(it.get("noi_dung", "") or "").strip()
        nguoi = _strip_dot_zero_text(it.get("nguoi_dv", ""))
        han = str(it.get("thoi_han", "") or "").strip()
        meta = []
        if nguoi:
            meta.append(f"Người/ĐV thực hiện: {nguoi}")
        if han:
            meta.append(f"Hạn hoàn thành: {han}")
        meta_str = f" — {' | '.join(meta)}" if meta else ""
        lines.append(f"{stt}. {nd}{meta_str}")
    return "\n".join(lines)


def _lay_ten_can_bo(ma_nv, df_cb_gv=None, nv_labels=None):
    ma_c = _norm_manv_id(ma_nv) or _strip_dot_zero_text(ma_nv)
    if not ma_c:
        return ""
    if df_cb_gv is not None and not df_cb_gv.empty:
        matched = df_cb_gv[df_cb_gv["_MA_NV"].astype(str).str.strip().str.upper() == ma_c.upper()]
        if not matched.empty:
            ten = str(matched.iloc[0].get("_TEN_NV", "") or "").strip()
            if ten:
                return ten
    if nv_labels and ma_c in nv_labels:
        lbl = str(nv_labels[ma_c]).strip()
        return lbl.split(" — ", 1)[1].split(" (", 1)[0].strip() if " — " in lbl else lbl
    return ma_c


def _ma_sang_ten_hien_thi(raw_val, df_cb_gv=None, nv_labels=None, sep=", "):
    s = _strip_dot_zero_text(raw_val)
    if not s:
        return ""
    codes = _extract_manv_list(s)
    if codes:
        names = []
        for c in codes:
            t = _lay_ten_can_bo(c, df_cb_gv=df_cb_gv, nv_labels=nv_labels)
            if t and t not in names:
                names.append(t)
        if names:
            return sep.join(names)

    parts = [p.strip() for p in re.split(r"[;,|]|->|→", s) if p.strip()]
    out_parts = []
    for p in parts:
        m_id = _lay_ma_nv_nguoi_dung(p, p, df_cb_gv=df_cb_gv)
        t = _lay_ten_can_bo(m_id, df_cb_gv=df_cb_gv, nv_labels=nv_labels) if m_id else p
        if t and t not in out_parts:
            out_parts.append(t)
    return sep.join(out_parts) if out_parts else s


def _lay_ma_nv_nguoi_dung(current_manv, current_user=None, df_cb_gv=None):
    ma_truc_tiep = _norm_manv_id(current_manv)
    if ma_truc_tiep and ma_truc_tiep != "SYSTEM":
        return ma_truc_tiep

    user_str = _strip_dot_zero_text(current_user)
    if not user_str or user_str.lower() == "system":
        return ""

    for sep in [" - ", " – ", " — "]:
        if sep in user_str:
            head_ma = _norm_manv_id(user_str.split(sep, 1)[0])
            if head_ma:
                return head_ma

    if df_cb_gv is not None and not df_cb_gv.empty:
        u_up = user_str.upper()
        matched_ma = df_cb_gv[df_cb_gv["_MA_NV"].astype(str).str.strip().str.upper() == u_up]
        if not matched_ma.empty:
            return _norm_manv_id(matched_ma.iloc[0].get("_MA_NV", ""))

    return ""


def _khop_manv_o(raw_val, target_manv):
    ma_target = _norm_manv_id(target_manv)
    if not ma_target:
        return False
    codes_in_cell = _extract_manv_list(raw_val)
    return ma_target in codes_in_cell


def _phan_giai_chuoi_phe_duyet(row_v, df_cb_gv=None, df_phonghub=None):
    raw_chuoi = _strip_dot_zero_text(row_v.get("ChuoiPheDuyetDichDanh", ""))
    if not raw_chuoi:
        return []

    steps_out = []
    for part in re.split(r"\s*(?:->|→|[;,|])\s*", raw_chuoi):
        p_clean = _norm_manv_id(part)
        if not p_clean:
            continue
        ma_res = _lay_ma_nv_nguoi_dung(p_clean, p_clean, df_cb_gv=df_cb_gv) or p_clean
        if not any(s["ma_nv"] == ma_res for s in steps_out):
            steps_out.append({"ma_nv": ma_res, "raw": p_clean})
    return steps_out


def _xac_dinh_nguoi_duyet_buoc_hien_tai(row_v, df_cb_gv=None, df_phonghub=None):
    steps = _phan_giai_chuoi_phe_duyet(row_v, df_cb_gv=df_cb_gv, df_phonghub=df_phonghub)
    cur_raw = _strip_dot_zero_text(row_v.get("NguoiDuyetHienTai", ""))
    cur_id = _lay_ma_nv_nguoi_dung(cur_raw, cur_raw, df_cb_gv=df_cb_gv) if cur_raw else _norm_manv_id(cur_raw)
    tt = str(row_v.get("TrangThaiViec", "") or "").strip()

    if steps:
        if cur_raw:
            for idx, st_obj in enumerate(steps):
                if (cur_id and st_obj["ma_nv"] == cur_id) or (
                    _norm_manv_id(st_obj["raw"]) == _norm_manv_id(cur_raw)
                ):
                    return idx, st_obj["ma_nv"], steps

        if tt == "Chờ phê duyệt giao việc":
            last_raw = _strip_dot_zero_text(row_v.get("NguoiDuyetGiaoViec", ""))
            last_id = _lay_ma_nv_nguoi_dung(last_raw, last_raw, df_cb_gv=df_cb_gv) if last_raw else _norm_manv_id(last_raw)
            if last_id:
                for idx, st_obj in enumerate(steps):
                    if st_obj["ma_nv"] == last_id:
                        next_idx = min(idx + 1, len(steps) - 1)
                        return next_idx, steps[next_idx]["ma_nv"], steps

        elif tt == "Chờ phê duyệt kết quả":
            nhat_ky = str(row_v.get("NoiDungXuLy", "") or "")
            thoi_gian_trinh = str(row_v.get("ThoiGianTrinhKetQua", "") or "").strip()
            segment = nhat_ky
            if thoi_gian_trinh and thoi_gian_trinh in nhat_ky:
                segment = nhat_ky.split(thoi_gian_trinh)[-1]
            matches_buoc = re.findall(r"Duyệt kết quả Bước\s+(\d+)/\d+", segment)
            if matches_buoc:
                highest_done = max(int(x) for x in matches_buoc)
                if highest_done < len(steps):
                    return highest_done, steps[highest_done]["ma_nv"], steps

        return 0, steps[0]["ma_nv"], steps

    fallback_id = cur_id or _norm_manv_id(cur_raw)
    if not fallback_id:
        if tt == "Chờ phê duyệt giao việc":
            raw_g = _strip_dot_zero_text(row_v.get("NguoiDuyetGiaoViec", ""))
            fallback_id = _lay_ma_nv_nguoi_dung(raw_g, raw_g, df_cb_gv=df_cb_gv) or _norm_manv_id(raw_g)
        elif tt == "Chờ phê duyệt kết quả":
            raw_k = _strip_dot_zero_text(row_v.get("NguoiDuyetKetQua", "") or row_v.get("NguoiDuyetGiaoViec", ""))
            fallback_id = _lay_ma_nv_nguoi_dung(raw_k, raw_k, df_cb_gv=df_cb_gv) or _norm_manv_id(raw_k)

    return 0, fallback_id, []


def _xac_dinh_vai_tro_tren_dau_viec(row_dv, target_manv, current_role="", df_cb_gv=None, df_phonghub=None):
    ma_nv = _norm_manv_id(target_manv)
    vai_tro = []
    if not ma_nv:
        if str(current_role or "").strip().upper() == "ADMIN":
            vai_tro.append("Quản trị (ADMIN)")
        return vai_tro

    if _khop_manv_o(row_dv.get("MaNV_ChuTri", ""), ma_nv):
        vai_tro.append("Chủ trì thực hiện")

    steps = _phan_giai_chuoi_phe_duyet(row_dv, df_cb_gv=df_cb_gv, df_phonghub=df_phonghub)
    in_chain = any(s["ma_nv"] == ma_nv or _norm_manv_id(s["raw"]) == ma_nv for s in steps)
    duyet_fields = [
        row_dv.get("NguoiDuyetHienTai", ""),
        row_dv.get("NguoiDuyetGiaoViec", ""),
        row_dv.get("NguoiDuyetKetQua", ""),
    ]
    if in_chain or any(_khop_manv_o(val, ma_nv) for val in duyet_fields):
        vai_tro.append("Nhiệm vụ Phê duyệt")

    if _khop_manv_o(row_dv.get("DS_TheoDoi", ""), ma_nv):
        vai_tro.append("Theo dõi")

    if _khop_manv_o(row_dv.get("DS_PhoiHop", ""), ma_nv):
        vai_tro.append("Phối hợp")

    if not vai_tro and str(current_role or "").strip().upper() == "ADMIN":
        vai_tro.append("Quản trị (ADMIN)")

    return vai_tro


def _co_quyen_xem_dau_viec(row_dv, target_manv, current_role="", df_cb_gv=None, df_phonghub=None):
    if str(current_role or "").strip().upper() == "ADMIN":
        return True
    return len(
        _xac_dinh_vai_tro_tren_dau_viec(
            row_dv, target_manv, current_role=current_role, df_cb_gv=df_cb_gv, df_phonghub=df_phonghub
        )
    ) > 0


def _co_quyen_xu_ly_dau_viec(row_dv, target_manv, current_role=""):
    if str(current_role or "").strip().upper() == "ADMIN":
        return True
    ma_nv = _norm_manv_id(target_manv)
    if not ma_nv:
        return False
    if _khop_manv_o(row_dv.get("MaNV_ChuTri", ""), ma_nv):
        return True
    if _khop_manv_o(row_dv.get("DS_PhoiHop", ""), ma_nv):
        return True
    trang_thai = str(row_dv.get("TrangThaiViec", "") or "").strip()
    if trang_thai in ["Đã giao (Chờ thực hiện)", "Đang xử lý", "Trả lại kết quả"] and _khop_manv_o(
        row_dv.get("NguoiDuyetHienTai", ""), ma_nv
    ):
        return True
    return False


def _co_quyen_phe_duyet_hien_tai(row_v, target_manv, current_role="", df_cb_gv=None, df_phonghub=None):
    if str(current_role or "").strip().upper() == "ADMIN":
        return True
    ma_nv = _norm_manv_id(target_manv)
    if not ma_nv:
        return False
    _, cur_approver_id, _ = _xac_dinh_nguoi_duyet_buoc_hien_tai(
        row_v, df_cb_gv=df_cb_gv, df_phonghub=df_phonghub
    )
    return bool(cur_approver_id and _norm_manv_id(cur_approver_id) == ma_nv)


def _luu_danh_sach_file_dinh_kem(base_dir, ma_dv, uploaded_files, existing_paths_str=""):
    saved_paths = []
    for p in str(existing_paths_str or "").split("|"):
        p_clean = p.strip()
        if p_clean and p_clean not in saved_paths:
            saved_paths.append(p_clean)

    if uploaded_files:
        safe_ma_dv = re.sub(r"[^A-Za-z0-9._-]", "_", str(ma_dv or "DV").strip())
        attach_dir = os.path.join(base_dir or os.getcwd(), "templates", "file_dinh_kem", safe_ma_dv)
        os.makedirs(attach_dir, exist_ok=True)
        ts_prefix = datetime.now().strftime("%Y%m%d_%H%M%S")
        for idx, uf in enumerate(uploaded_files, start=1):
            raw_name = os.path.basename(str(getattr(uf, "name", "") or f"file_{idx}"))
            safe_name = re.sub(r"[^A-Za-z0-9._-]", "_", raw_name)
            target_p = os.path.join(attach_dir, f"{ts_prefix}_{idx}_{safe_name}")
            with open(target_p, "wb") as f:
                f.write(uf.getbuffer())
            if target_p not in saved_paths:
                saved_paths.append(target_p)

    return " | ".join(saved_paths)


def _hien_thi_va_doc_file_dinh_kem(file_paths_str, prefix_key="att"):
    paths = [p.strip() for p in str(file_paths_str or "").split("|") if p.strip()]
    if not paths:
        st.caption("📎 Chưa có file sản phẩm đính kèm.")
        return

    safe_prefix = re.sub(r"[^A-Za-z0-9_-]", "_", str(prefix_key or "att"))
    st.markdown("**📎 File sản phẩm đính kèm (mở đọc/kiểm tra trước khi duyệt):**")
    for idx, fp in enumerate(paths):
        fname = os.path.basename(fp)
        safe_fname = re.sub(r"[^A-Za-z0-9_-]", "_", fname)
        ext = os.path.splitext(fname)[1].lower()
        with st.container(border=True):
            c_info, c_dl = st.columns([3.5, 1.2])
            exists_ok = os.path.exists(fp) and os.path.isfile(fp)
            c_info.write(f"**{idx + 1}. {fname}**" + ("" if exists_ok else " *(File không còn trên ổ đĩa hiện tại)*"))

            if not exists_ok:
                c_info.caption(f"Đường dẫn lưu: `{fp}`")
                continue

            with open(fp, "rb") as f_bin:
                file_bytes = f_bin.read()

            c_dl.download_button(
                label="⬇️ Tải file",
                data=file_bytes,
                file_name=fname,
                key=f"{safe_prefix}_dl_{idx}_{safe_fname}",
                use_container_width=True,
            )

            if ext in [".txt", ".csv", ".md", ".json", ".log", ".py"]:
                try:
                    text_content = file_bytes.decode("utf-8", errors="replace")
                    st.text_area(
                        f"Nội dung {fname}",
                        value=text_content,
                        height=180,
                        disabled=True,
                        key=f"{safe_prefix}_txt_{idx}_{safe_fname}",
                    )
                except Exception as ex:
                    st.warning(f"Không đọc được nội dung văn bản: {ex}")
            elif ext in [".xlsx", ".xls"]:
                try:
                    engine_x = "xlrd" if ext == ".xls" else "openpyxl"
                    xls = pd.ExcelFile(fp, engine=engine_x)
                    for s_name in xls.sheet_names:
                        st.caption(f"Sheet: **{s_name}**")
                        df_prev = pd.read_excel(xls, sheet_name=s_name)
                        st.dataframe(df_prev, use_container_width=True, hide_index=True)
                except Exception as ex:
                    st.warning(f"Không mở đọc được file Excel: {ex}")
            elif ext in [".png", ".jpg", ".jpeg", ".webp"]:
                st.image(file_bytes, caption=fname, use_container_width=True)
            else:
                st.caption(f"Định dạng `{ext or 'file'}` — bấm **Tải file** để mở đọc trực tiếp trên máy.")


def _get_gsheet_client_and_id():
    try:
        secrets = st.secrets
        sheet_id = str(secrets.get("SHEET_ID_KETLUANGIAOVIEC", "") or "").strip()
        sa_info = secrets.get("gcp_service_account", None)
        if not sheet_id or not sa_info:
            return None, ""
        import gspread
        from google.oauth2.service_account import Credentials

        scopes = [
            "https://www.googleapis.com/auth/spreadsheets",
            "https://www.googleapis.com/auth/drive",
        ]
        creds_dict = dict(sa_info)
        if "private_key" in creds_dict and isinstance(creds_dict["private_key"], str):
            creds_dict["private_key"] = creds_dict["private_key"].replace("\\n", "\n")
        creds = Credentials.from_service_account_info(creds_dict, scopes=scopes)
        client = gspread.authorize(creds)
        return client, sheet_id
    except Exception as exc:
        st.session_state["gv_gsheet_init_err"] = str(exc)
        return None, ""


def _read_sheet_df(spreadsheet, sheet_name, text_cols):
    try:
        ws = spreadsheet.worksheet(sheet_name)
        records = ws.get_all_records()
        if not records:
            return pd.DataFrame(columns=text_cols)
        return _chuan_hoa_df_chuoi(pd.DataFrame(records), text_cols)
    except Exception:
        return pd.DataFrame(columns=text_cols)


def _write_sheet_df(spreadsheet, sheet_name, df, text_cols):
    import gspread

    df_clean = _chuan_hoa_df_chuoi(df, text_cols)
    try:
        ws = spreadsheet.worksheet(sheet_name)
    except gspread.WorksheetNotFound:
        ws = spreadsheet.add_worksheet(
            title=sheet_name,
            rows=max(len(df_clean) + 50, 200),
            cols=max(len(text_cols) + 5, 60),
        )

    headers = list(text_cols)
    rows_out = [headers]
    for _, r in df_clean.iterrows():
        row_vals = []
        for col in headers:
            v = r.get(col, "")
            if col in _SCORE_INT_COLS:
                iv = _to_int_or_none(v)
                v = iv if iv is not None else ""
            elif col in _MANV_CODE_COLS or col in _GENERAL_CODE_COLS:
                v = _strip_dot_zero_text(v)
            else:
                v = str(v or "")
            row_vals.append(v)
        rows_out.append(row_vals)

    needed_rows = max(len(rows_out) + 20, 100)
    needed_cols = max(len(headers) + 2, 58)
    if ws.row_count < needed_rows:
        ws.resize(rows=needed_rows)
    if ws.col_count < needed_cols:
        ws.resize(cols=needed_cols)

    ws.clear()
    ws.update("A1", rows_out, value_input_option="RAW")


def _init_storage_giaoviec(path_luu):
    parent_dir = os.path.dirname(path_luu)
    if parent_dir:
        os.makedirs(parent_dir, exist_ok=True)
    if not os.path.exists(path_luu):
        with pd.ExcelWriter(path_luu, engine="openpyxl") as writer:
            pd.DataFrame(columns=_KL_TEXT_COLS).to_excel(writer, sheet_name="KetLuan", index=False)
            pd.DataFrame(columns=_DV_TEXT_COLS).to_excel(writer, sheet_name="DauViec", index=False)


def _load_luu_giaoviec(path_luu):
    client, gsheet_id = _get_gsheet_client_and_id()
    if client and gsheet_id:
        try:
            sh = client.open_by_key(gsheet_id)
            df_kl = _read_sheet_df(sh, "KetLuan", _KL_TEXT_COLS)
            df_dv = _read_sheet_df(sh, "DauViec", _DV_TEXT_COLS)
            try:
                _write_excel_sheets(path_luu, df_kl, df_dv)
            except Exception:
                pass
            return df_kl, df_dv
        except Exception as exc:
            st.session_state["gv_gsheet_read_err"] = str(exc)

    _init_storage_giaoviec(path_luu)
    xls = pd.ExcelFile(path_luu, engine="openpyxl")
    df_kl = pd.read_excel(xls, sheet_name="KetLuan", dtype=str) if "KetLuan" in xls.sheet_names else pd.DataFrame()
    df_dv = pd.read_excel(xls, sheet_name="DauViec", dtype=str) if "DauViec" in xls.sheet_names else pd.DataFrame()
    return _chuan_hoa_df_chuoi(df_kl, _KL_TEXT_COLS), _chuan_hoa_df_chuoi(df_dv, _DV_TEXT_COLS)


def _write_excel_sheets(target_path, df_kl, df_dv):
    parent_dir = os.path.dirname(target_path)
    if parent_dir:
        os.makedirs(parent_dir, exist_ok=True)
    df_kl_out = _chuan_hoa_df_chuoi(df_kl, _KL_TEXT_COLS)
    df_dv_out = _chuan_hoa_df_chuoi(df_dv, _DV_TEXT_COLS)
    with pd.ExcelWriter(target_path, engine="openpyxl") as writer:
        df_kl_out.to_excel(writer, sheet_name="KetLuan", index=False)
        df_dv_out.to_excel(writer, sheet_name="DauViec", index=False)
    return True, target_path, None


def _save_luu_giaoviec(path_luu, df_kl, df_dv):
    xlsx_ok = False
    xlsx_err = ""
    try:
        _write_excel_sheets(path_luu, df_kl, df_dv)
        xlsx_ok = True
    except Exception as exc:
        xlsx_err = str(exc)

    gs_ok = False
    gs_err = ""
    client, gsheet_id = _get_gsheet_client_and_id()
    if client and gsheet_id:
        try:
            sh = client.open_by_key(gsheet_id)
            _write_sheet_df(sh, "KetLuan", df_kl, _KL_TEXT_COLS)
            _write_sheet_df(sh, "DauViec", df_dv, _DV_TEXT_COLS)
            gs_ok = True
        except Exception as exc:
            gs_err = str(exc)

    st.session_state["gv_last_excel_save"] = {
        "ok": xlsx_ok or gs_ok,
        "xlsx_ok": xlsx_ok,
        "gs_ok": gs_ok,
        "gs_error": gs_err,
        "saved_path": path_luu,
        "target_path": path_luu,
        "error": xlsx_err,
    }
    return bool(xlsx_ok or gs_ok), path_luu


def _build_vanban_text(so_hieu, ngay_hop, tieu_de, nguoi_giao, thu_ky, items_list):
    noi_dung = _format_ketluan_items_text(items_list)
    ngay_str = ngay_hop.strftime("%d/%m/%Y") if hasattr(ngay_hop, "strftime") else str(ngay_hop or "")
    return "\n".join([
        "CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM",
        "Độc lập - Tự do - Hạnh phúc",
        "--------------------------------------------------",
        f"Số/Ký hiệu: {so_hieu or '(Chưa cấp số)'} | Ngày: {ngay_str}",
        f"KẾT LUẬN / CHỈ ĐẠO: {(tieu_de or '').upper()}",
        f"• Người chủ trì / Chỉ đạo: {nguoi_giao or '—'}",
        f"• Thư ký soạn thảo: {thu_ky or '—'}",
        "",
        "NỘI DUNG KẾT LUẬN:",
        noi_dung,
    ])


def _build_vanban_text_from_row(row_kl, nv_labels=None, df_cb_gv=None):
    nv_labels = nv_labels or {}
    ma_kl = _strip_dot_zero_text(row_kl.get("MaKetLuan", ""))
    so_hieu = _strip_dot_zero_text(row_kl.get("SoHieu", "")) or ma_kl
    raw_ngay = str(row_kl.get("NgayHop", "") or date.today().strftime("%Y-%m-%d"))[:10]
    try:
        ngay_obj = datetime.strptime(raw_ngay, "%Y-%m-%d").date()
    except ValueError:
        ngay_obj = date.today()

    nguoi_giao_id = _norm_manv_id(row_kl.get("NguoiGiaoViec", "") or row_kl.get("ChuTri", ""))
    nguoi_giao = _lay_ten_can_bo(nguoi_giao_id, df_cb_gv=df_cb_gv, nv_labels=nv_labels) or nguoi_giao_id
    thu_ky_raw = str(row_kl.get("ThuKy", "") or "")
    thu_ky = _ma_sang_ten_hien_thi(thu_ky_raw, df_cb_gv=df_cb_gv, nv_labels=nv_labels) or thu_ky_raw
    tieu_de = str(row_kl.get("TieuDe", "") or "")
    items_list = _parse_ketluan_items(row_kl)

    if items_list:
        return _build_vanban_text(so_hieu, ngay_obj, tieu_de, nguoi_giao, thu_ky, items_list)

    noi_dung_raw = str(row_kl.get("NoiDungKetLuan", "") or "").strip() or "(Chưa có nội dung kết luận)"
    return "\n".join([
        "CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM",
        "Độc lập - Tự do - Hạnh phúc",
        "--------------------------------------------------",
        f"Số/Ký hiệu: {so_hieu or '(Chưa cấp số)'} | Ngày: {ngay_obj.strftime('%d/%m/%Y')}",
        f"KẾT LUẬN / CHỈ ĐẠO: {tieu_de.upper()}",
        f"• Người chủ trì / Chỉ đạo: {nguoi_giao or '—'}",
        f"• Thư ký soạn thảo: {thu_ky or '—'}",
        "",
        "NỘI DUNG KẾT LUẬN:",
        noi_dung_raw,
    ])


def _luu_file_vanban_ketluan(vanban_dir, ma_kl, vanban_text):
    os.makedirs(vanban_dir, exist_ok=True)
    safe_ma = "".join(ch if ch.isalnum() or ch in "-_" else "_" for ch in str(ma_kl or "KL"))
    fpath = os.path.join(vanban_dir, f"{safe_ma}.txt")
    with open(fpath, "w", encoding="utf-8") as f:
        f.write(vanban_text)
    return fpath


# ==============================================================================
# === KHỐI 2: CHẾ ĐỘ 1 - SOẠN THẢO KẾT LUẬN (4 TRƯỜNG & WHAT/WHY/WHERE/HOW) ===
# ==============================================================================
def _mo_khoi_dinh_huong_5w1h():
    st.session_state["kl_show_5w1h_box"] = True
    if not str(st.session_state.get("kl_inp_noidung", "") or "").strip():
        st.session_state["kl_soan_warn"] = "Đã mở khối What / Why / Where / How — bạn nhớ nhập 2 - Nội dung công việc nhé."
    else:
        st.session_state["kl_soan_warn"] = ""


def _set_soan_form_values(
    stt_val=1,
    noi_dung="",
    what="",
    why="",
    where="",
    how="",
    nguoi_dv="",
    thoihan="",
    show_5w1h=False,
):
    st.session_state["kl_pending_form_values"] = {
        "kl_inp_stt": max(1, int(stt_val or 1)),
        "kl_inp_noidung": str(noi_dung or ""),
        "kl_inp_what": _chuan_hoa_gach_dau_dong(what, 4) if (what or show_5w1h) else "\n".join(_WHAT_DEFAULT_LINES),
        "kl_inp_why": _chuan_hoa_gach_dau_dong(why, 3) if (why or show_5w1h) else "\n".join(_WHY_DEFAULT_LINES),
        "kl_inp_where": _chuan_hoa_gach_dau_dong(where, 3) if (where or show_5w1h) else "\n".join(_WHERE_DEFAULT_LINES),
        "kl_inp_how": _chuan_hoa_gach_dau_dong(how, 6) if (how or show_5w1h) else "\n".join(_HOW_DEFAULT_LINES),
        "kl_inp_nguoi_dv": _strip_dot_zero_text(nguoi_dv),
        "kl_inp_thoihan": str(thoihan or ""),
        "kl_show_5w1h_box": bool(show_5w1h),
    }


def _apply_pending_soan_form_fields():
    st.session_state.setdefault("kl_soan_items", [])
    st.session_state.setdefault("kl_inp_stt", 1)
    st.session_state.setdefault("kl_inp_noidung", "")
    st.session_state.setdefault("kl_inp_what", "\n".join(_WHAT_DEFAULT_LINES))
    st.session_state.setdefault("kl_inp_why", "\n".join(_WHY_DEFAULT_LINES))
    st.session_state.setdefault("kl_inp_where", "\n".join(_WHERE_DEFAULT_LINES))
    st.session_state.setdefault("kl_inp_how", "\n".join(_HOW_DEFAULT_LINES))
    st.session_state.setdefault("kl_inp_nguoi_dv", "")
    st.session_state.setdefault("kl_inp_thoihan", "")
    st.session_state.setdefault("kl_show_5w1h_box", False)
    st.session_state.setdefault("kl_soan_warn", "")

    pending = st.session_state.pop("kl_pending_form_values", None)
    if isinstance(pending, dict):
        for k, v in pending.items():
            st.session_state[k] = v


def _push_soan_item_to_preview():
    nd = str(st.session_state.get("kl_inp_noidung", "") or "").strip()
    if not nd:
        st.session_state["kl_soan_warn"] = "Vui lòng nhập 2 - Nội dung trước khi chốt sang bản xem trước."
        return

    st.session_state["kl_soan_warn"] = ""
    stt_cur = max(1, int(st.session_state.get("kl_inp_stt", 1) or 1))
    has_5w1h = bool(st.session_state.get("kl_show_5w1h_box")) or any(
        re.sub(r"^(?:[-*•+]\s*|\d{1,2}[\.\)\-:]\s*)+", "", line).strip()
        for k in ("kl_inp_what", "kl_inp_why", "kl_inp_where", "kl_inp_how")
        for line in str(st.session_state.get(k, "") or "").splitlines()
    )

    item_obj = {
        "stt": stt_cur,
        "noi_dung": nd,
        "what": _chuan_hoa_gach_dau_dong(st.session_state.get("kl_inp_what", ""), 4) if has_5w1h else "",
        "why": _chuan_hoa_gach_dau_dong(st.session_state.get("kl_inp_why", ""), 3) if has_5w1h else "",
        "where": _chuan_hoa_gach_dau_dong(st.session_state.get("kl_inp_where", ""), 3) if has_5w1h else "",
        "how": _chuan_hoa_gach_dau_dong(st.session_state.get("kl_inp_how", ""), 6) if has_5w1h else "",
        "nguoi_dv": _strip_dot_zero_text(st.session_state.get("kl_inp_nguoi_dv", "")),
        "thoi_han": str(st.session_state.get("kl_inp_thoihan", "") or "").strip(),
    }

    items = [dict(x) for x in st.session_state.get("kl_soan_items", [])]
    replaced = False
    for idx, existing in enumerate(items):
        if int(existing.get("stt", 0)) == stt_cur:
            items[idx] = item_obj
            replaced = True
            break
    if not replaced:
        items.append(item_obj)
    items.sort(key=lambda x: int(x.get("stt", 0)))
    st.session_state["kl_soan_items"] = items

    next_stt = max([int(x.get("stt", 0)) for x in items] + [stt_cur]) + 1
    _set_soan_form_values(
        stt_val=next_stt,
        noi_dung="",
        what="",
        why="",
        where="",
        how="",
        nguoi_dv="",
        thoihan="",
        show_5w1h=False,
    )


def _render_che_do_soan_ket_luan(
    df_kl, p_luu, vanban_dir, nv_opts, nv_labels, current_user, phong_opts=None, phong_labels=None, df_cb_gv=None
):
    _apply_pending_soan_form_fields()
    phong_choices = list(phong_opts or [])
    phong_lbl_map = dict(phong_labels or {p: p for p in phong_choices})

    col_left, col_right = st.columns([1.35, 0.65], gap="large")

    with col_left:
        st.markdown("#### Thông tin chung biên bản / kết luận")
        c1, c2 = st.columns([1.4, 1])
        loai_vb = c1.selectbox(
            "Loại văn bản",
            ["Biên bản cuộc họp / Kết luận", "Văn bản xin ý kiến"],
            key="kl_soan_loai_vb",
        )
        ngay_hop = c2.date_input("Ngày họp / ban hành", value=date.today(), key="kl_soan_ngay")

        c3, c4 = st.columns([1, 1.4])
        so_hieu = c3.text_input(
            "Số / Ký hiệu kết luận",
            value=f"KL-{datetime.now().strftime('%Y%m%d-%H%M')}",
            key="kl_soan_sohieu",
        )
        tieu_de = c4.text_input(
            "Tiêu đề cuộc họp / kết luận",
            placeholder="VD: Kết luận giao ban công tác kho quỹ",
            key="kl_soan_tieude",
        )

        thu_ky_ten = _lay_ten_can_bo(current_user, df_cb_gv=df_cb_gv, nv_labels=nv_labels) or str(current_user or "")
        st.session_state.setdefault("kl_soan_thuky", thu_ky_ten)
        c5, c6 = st.columns(2)
        chu_tri_hop = c5.selectbox(
            "Người chủ trì cuộc họp",
            options=nv_opts,
            format_func=lambda x: nv_labels.get(x, x),
            key="kl_soan_chutri",
        )
        thu_ky = c6.text_input("Thư ký ghi biên bản", key="kl_soan_thuky")

        st.markdown("---")
        st.markdown("#### Nội dung biên bản / kết luận (4 trường trên cùng 1 dòng)")
        st.caption(
            "⌨️ Luồng nhập: **1 - STT** → **2 - Nội dung** (nhấn `Enter` mở **What / Why / Where / How** dạng gạch đầu dòng) "
            "→ **3 - Người/ĐV thực hiện** (lấy từ bảng tham số hoặc nhập tay) → **4 - Thời hạn** (nhấn `Enter` chốt ý & nhảy **STT + 1**)."
        )

        with st.container(border=True):
            q_c1, q_c2 = st.columns(2)
            with q_c1:
                picked_nv = st.selectbox(
                    "📋 Chọn Cán bộ thực hiện (từ Thamso_canbo):",
                    options=[""] + list(nv_opts),
                    format_func=lambda x: "-- Chọn cán bộ từ tham số --" if x == "" else nv_labels.get(x, x),
                    key="kl_quick_pick_nv",
                )
            with q_c2:
                picked_phong = st.selectbox(
                    "🏢 Chọn Phòng / HUB thực hiện (từ thamso_phonghub):",
                    options=[""] + phong_choices,
                    format_func=lambda x: "-- Chọn phòng / HUB từ tham số --" if x == "" else phong_lbl_map.get(x, x),
                    key="kl_quick_pick_phong",
                )

            pick_sig = f"{picked_nv}||{picked_phong}"
            if pick_sig != "||" and st.session_state.get("kl_last_pick_sig") != pick_sig:
                st.session_state["kl_last_pick_sig"] = pick_sig
                parts_p = []
                if picked_nv:
                    parts_p.append(_lay_ten_can_bo(picked_nv, df_cb_gv=df_cb_gv, nv_labels=nv_labels))
                if picked_phong:
                    p_txt = phong_lbl_map.get(picked_phong, picked_phong)
                    if p_txt not in " ".join(parts_p):
                        parts_p.append(p_txt)
                if parts_p:
                    st.session_state["kl_inp_nguoi_dv"] = " - ".join(parts_p)

            col_stt, col_nd, col_ng, col_han = st.columns([0.65, 2.75, 1.45, 1.15], gap="small")
            with col_stt:
                st.number_input("1 - STT", min_value=1, step=1, key="kl_inp_stt")
            with col_nd:
                st.text_input(
                    "2 - Nội dung",
                    placeholder="Nhập nội dung kết luận rồi nhấn Enter để xuống What/Why/Where/How...",
                    key="kl_inp_noidung",
                    on_change=_mo_khoi_dinh_huong_5w1h,
                )
            with col_ng:
                st.text_input(
                    "3 - Người/ĐV thực hiện",
                    placeholder="Chọn từ tham số hoặc nhập tay...",
                    key="kl_inp_nguoi_dv",
                )
            with col_han:
                st.text_input(
                    "4 - Thời hạn",
                    placeholder="VD: 15/12/2026...",
                    key="kl_inp_thoihan",
                    on_change=_push_soan_item_to_preview,
                )

            has_5w1h_content = any(
                re.sub(r"^(?:[-*•+]\s*|\d{1,2}[\.\)\-:]\s*)+", "", line).strip()
                for k in ("kl_inp_what", "kl_inp_why", "kl_inp_where", "kl_inp_how")
                for line in str(st.session_state.get(k, "") or "").splitlines()
            )
            if st.session_state.get("kl_show_5w1h_box") or has_5w1h_content:
                with st.container(border=True):
                    st.markdown("**Khối định hướng sơ bộ của Người chủ trì (giống giao việc phát sinh — dùng gạch đầu dòng `- `):**")
                    st.text_area("What (4 ý — Đầu ra / Nội dung định hướng)", height=110, key="kl_inp_what")
                    st.text_area("Why (3 ý — Căn cứ / Mục tiêu định hướng)", height=90, key="kl_inp_why")
                    st.text_area("Where (3 ý — Phạm vi / Địa điểm / Đơn vị / Hệ thống)", height=90, key="kl_inp_where")
                    st.text_area("How (6 ý — Cách thức / Bước triển khai sơ bộ)", height=150, key="kl_inp_how")
            else:
                if st.button("📝 Mở khối định hướng What / Why / Where / How cho ý này", key="kl_btn_open_5w1h"):
                    _set_soan_form_values(
                        stt_val=st.session_state.get("kl_inp_stt", 1),
                        noi_dung=st.session_state.get("kl_inp_noidung", ""),
                        what=st.session_state.get("kl_inp_what", "") or "\n".join(_WHAT_DEFAULT_LINES),
                        why=st.session_state.get("kl_inp_why", "") or "\n".join(_WHY_DEFAULT_LINES),
                        where=st.session_state.get("kl_inp_where", "") or "\n".join(_WHERE_DEFAULT_LINES),
                        how=st.session_state.get("kl_inp_how", "") or "\n".join(_HOW_DEFAULT_LINES),
                        nguoi_dv=st.session_state.get("kl_inp_nguoi_dv", ""),
                        thoihan=st.session_state.get("kl_inp_thoihan", ""),
                        show_5w1h=True,
                    )
                    st.rerun()

            if st.session_state.get("kl_soan_warn"):
                st.warning(st.session_state["kl_soan_warn"])

            st.markdown("")
            b_push, b_reset_form = st.columns([1.45, 1])
            if b_push.button("✅ Chốt ý sang Xem trước (Nhảy STT + 1)", type="primary", use_container_width=True, key="kl_btn_push"):
                _push_soan_item_to_preview()
                st.rerun()

            if b_reset_form.button("🧹 Làm mới toàn bộ kết luận", use_container_width=True, key="kl_btn_reset_all"):
                st.session_state["kl_soan_items"] = []
                st.session_state["kl_soan_warn"] = ""
                st.session_state["kl_last_pick_sig"] = ""
                _set_soan_form_values(
                    stt_val=1,
                    noi_dung="",
                    what="",
                    why="",
                    where="",
                    how="",
                    nguoi_dv="",
                    thoihan="",
                    show_5w1h=False,
                )
                st.rerun()

    with col_right:
        st.markdown("#### Xem trước trình bày văn bản & Lưu kết luận")
        items_soan = st.session_state.get("kl_soan_items", [])
        chu_tri_ten = _lay_ten_can_bo(chu_tri_hop, df_cb_gv=df_cb_gv, nv_labels=nv_labels)
        tieu_de_full = f"[{loai_vb}] {tieu_de.strip()}" if tieu_de.strip() else f"[{loai_vb}]"
        vb_text = _build_vanban_text(
            so_hieu=so_hieu,
            ngay_hop=ngay_hop,
            tieu_de=tieu_de_full,
            nguoi_giao=chu_tri_ten,
            thu_ky=thu_ky,
            items_list=items_soan,
        )
        st.text_area(
            "Bản trình bày văn bản kết luận (tự cập nhật từ 1 đến hết)",
            value=vb_text,
            height=320,
            disabled=True,
            key="kl_soan_preview_area",
        )

        if items_soan:
            st.caption("Chọn STT bên dưới nếu cần nạp ngược lại để sửa:")
            edit_cols = st.columns(min(len(items_soan), 5))
            for idx_b, it_b in enumerate(items_soan):
                col_target = edit_cols[idx_b % len(edit_cols)]
                if col_target.button(f"✏️ Sửa STT {it_b['stt']}", key=f"kl_edit_stt_{it_b['stt']}_{idx_b}"):
                    has_w = bool(it_b.get("what") or it_b.get("why") or it_b.get("where") or it_b.get("how"))
                    _set_soan_form_values(
                        stt_val=int(it_b["stt"]),
                        noi_dung=it_b.get("noi_dung", ""),
                        what=it_b.get("what", ""),
                        why=it_b.get("why", ""),
                        where=it_b.get("where", ""),
                        how=it_b.get("how", ""),
                        nguoi_dv=it_b.get("nguoi_dv", ""),
                        thoihan=it_b.get("thoi_han", ""),
                        show_5w1h=has_w,
                    )
                    st.rerun()

        if st.button("💾 Lưu văn bản Kết luận", type="primary", use_container_width=True, key="kl_btn_save_doc"):
            if not items_soan:
                st.warning("Chưa có đầu việc nào trong bản xem trước để lưu kết luận.")
            else:
                ma_kl = _strip_dot_zero_text(so_hieu) or f"KL-{uuid.uuid4().hex[:6].upper()}"
                now_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                fpath_vb = _luu_file_vanban_ketluan(vanban_dir, ma_kl, vb_text)
                chu_tri_id = _norm_manv_id(chu_tri_hop)
                kl_row = {
                    "MaKetLuan": ma_kl,
                    "SoHieu": _strip_dot_zero_text(so_hieu),
                    "NgayHop": ngay_hop.strftime("%Y-%m-%d"),
                    "TieuDe": f"[{loai_vb}] {tieu_de.strip() or ma_kl}",
                    "ChuTri": chu_tri_id,
                    "NguoiGiaoViec": chu_tri_id,
                    "ThuKy": thu_ky.strip(),
                    "NoiDungKetLuan": _format_ketluan_items_text(items_soan),
                    "ChiTietDauViecJSON": json.dumps(items_soan, ensure_ascii=False),
                    "FileVanBan": fpath_vb,
                    "TrangThaiDuyet": "Đã ban hành kết luận",
                    "NgayTao": now_str,
                }
                df_kl_cur, df_dv_cur = _load_luu_giaoviec(p_luu)
                df_kl_save = _chuan_hoa_df_chuoi(df_kl_cur if not df_kl_cur.empty else df_kl, _KL_TEXT_COLS)
                if df_kl_save.empty:
                    df_kl_save = pd.DataFrame([kl_row])
                elif ma_kl in df_kl_save["MaKetLuan"].astype(str).values:
                    m_kl = df_kl_save["MaKetLuan"].astype(str) == ma_kl
                    for ck, vk in kl_row.items():
                        df_kl_save.loc[m_kl, ck] = str(vk)
                else:
                    df_kl_save = pd.concat([df_kl_save, pd.DataFrame([kl_row])], ignore_index=True)

                ok, saved_p = _save_luu_giaoviec(p_luu, df_kl_save, df_dv_cur)
                save_meta = st.session_state.get("gv_last_excel_save", {})
                if not ok:
                    st.session_state["kl_soan_saved_msg"] = f"❌ Không ghi được file `{saved_p}`: {save_meta.get('error', '')}"
                elif save_meta.get("gs_ok"):
                    st.session_state["kl_soan_saved_msg"] = (
                        f"✅ Đã lưu Kết luận **{ma_kl}** ({len(items_soan)} đầu việc) vào `{saved_p}` & **Google Sheets**."
                    )
                else:
                    err_txt = f" (Google Sheets chưa ghi được: {save_meta.get('gs_error', '')})" if save_meta.get("gs_error") else ""
                    st.session_state["kl_soan_saved_msg"] = (
                        f"✅ Đã lưu Kết luận **{ma_kl}** ({len(items_soan)} đầu việc) trực tiếp vào `{saved_p}`{err_txt}."
                    )
                st.rerun()

        if st.session_state.get("kl_soan_saved_msg"):
            st.success(st.session_state["kl_soan_saved_msg"])


# ==============================================================================
# === KHỐI 3: CHẾ ĐỘ 2 - GIAO VIỆC (3 LOẠI NGUỒN, ĐỊNH GIÁ & 5W1H) =========
# ==============================================================================
def _set_gv_form_values(
    selected_stt=1,
    tieu_de="",
    what_text="",
    why_text="",
    where_text="",
    how_text="",
    han_text="T+1 17:00",
    nguoi_dv_hint="",
    chu_tri_viec=None,
    phong_nhan=None,
    ma_dm_chuan="",
    nguon_tao="",
    cap_do_dinh_gia="Cấp 2 - Trung bình",
    diem_dinh_gia=None,
    link_checklist="",
):
    cap_do_clean = cap_do_dinh_gia if cap_do_dinh_gia in CAP_DO_DINH_GIA_MAC_DINH else "Cấp 2 - Trung bình"
    diem_val = int(
        CAP_DO_DINH_GIA_MAC_DINH.get(cap_do_clean, 20)
        if _to_int_or_none(diem_dinh_gia) is None
        else _to_int_or_none(diem_dinh_gia)
    )
    pending_dict = {
        "gv_selected_stt": max(1, int(selected_stt or 1)),
        "gv_td_chot": str(tieu_de or "")[:160],
        "gv_what_edit": _chuan_hoa_gach_dau_dong(what_text, 4),
        "gv_why_edit": _chuan_hoa_gach_dau_dong(why_text, 3),
        "gv_where_edit": _chuan_hoa_gach_dau_dong(where_text, 3),
        "gv_how_edit": _chuan_hoa_gach_dau_dong(how_text, 6),
        "gv_han": str(han_text or "T+1 17:00"),
        "gv_nguoi_dv_goi_y": _strip_dot_zero_text(nguoi_dv_hint),
        "gv_ma_dm_chuan": _strip_dot_zero_text(ma_dm_chuan),
        "gv_nguon_tao": str(nguon_tao or ""),
        "gv_cap_do_dinh_gia": cap_do_clean,
        "gv_diem_dinh_gia": diem_val,
        "gv_link_checklist": str(link_checklist or "").strip(),
    }
    if chu_tri_viec is not None and str(chu_tri_viec).strip():
        pending_dict["gv_chutri_viec"] = _norm_manv_id(chu_tri_viec)
    if phong_nhan is not None and str(phong_nhan).strip():
        pending_dict["gv_phong_nhan"] = _strip_dot_zero_text(phong_nhan)
    st.session_state["gv_pending_form_values"] = pending_dict


def _apply_pending_gv_form_values(nv_opts, phong_opts):
    st.session_state.setdefault("gv_selected_stt", 1)
    st.session_state.setdefault("gv_td_chot", "")
    st.session_state.setdefault("gv_what_edit", "\n".join(_WHAT_DEFAULT_LINES))
    st.session_state.setdefault("gv_why_edit", "\n".join(_WHY_DEFAULT_LINES))
    st.session_state.setdefault("gv_where_edit", "\n".join(_WHERE_DEFAULT_LINES))
    st.session_state.setdefault("gv_how_edit", "\n".join(_HOW_DEFAULT_LINES))
    st.session_state.setdefault("gv_han", "T+1 17:00")
    st.session_state.setdefault("gv_nguoi_dv_goi_y", "")
    st.session_state.setdefault("gv_ma_dm_chuan", "")
    st.session_state.setdefault("gv_nguon_tao", "")
    st.session_state.setdefault("gv_cap_do_dinh_gia", "Cấp 2 - Trung bình")
    st.session_state.setdefault("gv_diem_dinh_gia", 20)
    st.session_state.setdefault("gv_link_checklist", "")

    pending = st.session_state.pop("gv_pending_form_values", None)
    if isinstance(pending, dict):
        for k, v in pending.items():
            if k == "gv_diem_dinh_gia":
                v = int(_to_int_or_none(v) if _to_int_or_none(v) is not None else 20)
            st.session_state[k] = v

    if nv_opts and st.session_state.get("gv_chutri_viec") not in nv_opts:
        st.session_state["gv_chutri_viec"] = nv_opts[0]
    if phong_opts and st.session_state.get("gv_phong_nhan") not in phong_opts:
        st.session_state["gv_phong_nhan"] = phong_opts[0]


def _nap_dau_viec_tu_kl_sang_khoi1(item_obj, kl_row, nv_opts, phong_opts):
    stt = int(item_obj.get("stt", 1) or 1)
    nd = str(item_obj.get("noi_dung", "") or "").strip()
    what_co_san = str(item_obj.get("what", "") or "").strip()
    why_co_san = str(item_obj.get("why", "") or "").strip()
    where_co_san = str(item_obj.get("where", "") or "").strip()
    how_co_san = str(item_obj.get("how", "") or "").strip()
    nguoi_dv_co_san = _strip_dot_zero_text(item_obj.get("nguoi_dv", ""))
    han_co_san = str(item_obj.get("thoi_han", "") or "").strip()
    ma_kl = _strip_dot_zero_text(kl_row.get("MaKetLuan", ""))
    tieu_de_kl = str(kl_row.get("TieuDe", "") or "").strip()

    what_seed = what_co_san or "\n".join([
        f"Thực hiện đầu việc kết luận (STT {stt}): {nd}",
        "Hoàn thiện đầu ra / sản phẩm bàn giao theo yêu cầu chỉ đạo",
        "Tổng hợp số liệu / hồ sơ minh chứng phục vụ báo cáo",
        "Báo cáo kết quả hoàn thành cho người giao việc",
    ])
    why_seed = why_co_san or "\n".join([
        f"Căn cứ kết luận / biên bản {ma_kl} — {tieu_de_kl}".strip(" —"),
        "Triển khai kịp thời chỉ đạo của người chủ trì cuộc họp",
        "Đảm bảo tính thống nhất, đúng quy định và tiến độ chung",
    ])
    where_seed = where_co_san or "\n".join([
        nguoi_dv_co_san or "Đơn vị / Đầu mối thực hiện được phân công",
        "Các phòng ban / Hub / Chi nhánh / PGD liên quan (nếu có)",
        "Hệ thống quản trị kết luận & giao việc / hồ sơ lưu trữ",
    ])
    how_seed = how_co_san or "\n".join([
        "Tiếp nhận và rà soát phạm vi, dữ liệu, quy định liên quan",
        "Xác định đầu mối phối hợp và phân công nhiệm vụ cụ thể",
        "Triển khai thực hiện từng phần việc theo mốc thời gian",
        "Kiểm tra, đối soát chất lượng và xử lý vướng mắc phát sinh",
        "Tổng hợp dự thảo / sản phẩm hoàn chỉnh để rà soát",
        "Trình duyệt / bàn giao kết quả đúng hạn quy định",
    ])

    matched_nv = None
    matched_phong = None
    for ma_cand in _extract_manv_list(nguoi_dv_co_san):
        if ma_cand in nv_opts:
            matched_nv = ma_cand
            break
    if nguoi_dv_co_san:
        low_hint = nguoi_dv_co_san.lower()
        for ph in phong_opts:
            if ph.lower() in low_hint:
                matched_phong = ph
                break

    _set_gv_form_values(
        selected_stt=stt,
        tieu_de=nd[:160],
        what_text=what_seed,
        why_text=why_seed,
        where_text=where_seed,
        how_text=how_seed,
        han_text=han_co_san or "T+1 17:00",
        nguoi_dv_hint=nguoi_dv_co_san,
        chu_tri_viec=matched_nv,
        phong_nhan=matched_phong,
        ma_dm_chuan="",
        nguon_tao=f"1 - Từ kết luận {ma_kl} — STT {stt}",
        cap_do_dinh_gia="Cấp 2 - Trung bình",
        diem_dinh_gia=20,
        link_checklist="",
    )


def _lay_gia_tri_dong_thamso(row_dm, keys, default=""):
    if row_dm is None:
        return default
    norm_lookup = {
        re.sub(r"[^A-Z0-9À-Ỹ]", "", str(k).upper()): v
        for k, v in row_dm.items()
    }
    for cand in keys:
        if cand in row_dm and row_dm.get(cand) not in (None, ""):
            val_str = str(row_dm.get(cand) or "").strip()
            if val_str and val_str.lower() not in ("nan", "none", "nat"):
                return val_str
        ck = re.sub(r"[^A-Z0-9À-Ỹ]", "", str(cand).upper())
        if ck in norm_lookup and norm_lookup[ck] not in (None, ""):
            val_str = str(norm_lookup[ck] or "").strip()
            if val_str and val_str.lower() not in ("nan", "none", "nat"):
                return val_str
    return default


def _xay_dung_ma_ten_va_phongql_c2(row_dm, fallback_key):
    ma_cv = _strip_dot_zero_text(
        _lay_gia_tri_dong_thamso(
            row_dm,
            [
                "MaCV", "MaDanhMucChuan", "MaDanhMucC2", "MaDanhMuc_C2", "MaCongViecC2",
                "MaCV_C2", "MaDanhMuc", "MaCongViec", "MaDauViec", "Ma_DM", "Ma",
            ],
            "",
        )
    )
    ten_cv = _lay_gia_tri_dong_thamso(
        row_dm,
        [
            "TenCV", "TenCongViecC2", "TenDanhMucC2", "CongViecCap2", "DanhMucCap2",
            "TieuDeViec", "TenDanhMuc", "TenCongViec", "TenDauViec",
            "ChucNangNhiemVu", "NoiDungCongViec", "NoiDung", "MoTa", "Ten",
        ],
        "",
    )
    phong_ql = _strip_dot_zero_text(
        _lay_gia_tri_dong_thamso(
            row_dm,
            [
                "Phongql", "PhongQL", "Phong_QL", "PhongQuanLy", "Phong_Quan_Ly",
                "PhongNhan", "Maphonghub", "MaPhongHub", "MaPhong", "Phong",
                "PhongBan", "DonVi", "DonViThucHien", "TenPhong", "Tenphonghub",
            ],
            "",
        )
    )

    if not ten_cv:
        ignored_norm = {
            "MACV", "MADANHMUCCHUAN", "MADANHMUCC2", "MADANHMUC_C2", "MACONGVIECC2", "MACV_C2",
            "MADANHMUC", "MACONGVIEC", "MADAUVIEC", "MADM", "MA", "STT",
            "TRANGTHAI", "PHONGQL", "PHONGQUANLY", "PHONGNHAN", "MAPHONGHUB", "MANVCHUTRI",
            "CAPDODINHGIA", "DIEMDINHGIA", "ĐIEMINHGIA", "HANHOANTHANH", "WHAT_CHUAN",
            "WHY_CHUAN", "WHERE_CHUAN", "HOW_CHUAN",
        }
        for k_col, v_col in (row_dm.items() if hasattr(row_dm, "items") else []):
            kn = re.sub(r"[^A-Z0-9À-Ỹ]", "", str(k_col).upper())
            vs = _strip_dot_zero_text(v_col)
            if kn not in ignored_norm and vs and not re.fullmatch(r"\d+(\.\d+)?", vs):
                ten_cv = vs
                break
    if not ma_cv:
        ma_cv = f"C2_{fallback_key}"
    if not ten_cv:
        ten_cv = ma_cv
    return ma_cv, ten_cv, phong_ql


def _giai_ma_phong_va_canbo_c2(row_dm, df_pc, df_cb_gv, df_phonghub, nv_opts, phong_opts):
    ma_cv_check, _, phong_raw = _xay_dung_ma_ten_va_phongql_c2(row_dm, fallback_key="")
    nv_raw = _strip_dot_zero_text(
        _lay_gia_tri_dong_thamso(
            row_dm,
            [
                "MaNV_ChuTri", "ChuTri", "CanBoChuTri", "NguoiChuTri",
                "MaNV", "CanBoThucHien", "NguoiThucHien", "TenNV", "HoTen",
            ],
            "",
        )
    )

    if df_pc is not None and not df_pc.empty:
        dm_col_pc = next(
            (
                c
                for c in df_pc.columns
                if re.sub(r"[^A-Z0-9]", "", str(c).upper())
                in {"MACV", "MADANHMUCCHUAN", "MADANHMUCC2", "MADANHMUC", "MACONGVIEC", "MADAUVIEC", "MA"}
            ),
            None,
        )
        if dm_col_pc and ma_cv_check:
            pc_match = df_pc[df_pc[dm_col_pc].apply(_strip_dot_zero_text).str.upper() == ma_cv_check.upper()]
            if not pc_match.empty:
                r_pc = pc_match.iloc[0]
                if not phong_raw:
                    phong_raw = _strip_dot_zero_text(
                        _lay_gia_tri_dong_thamso(r_pc, ["Phongql", "PhongQL", "PhongNhan", "Maphonghub", "MaPhong", "Phong", "DonVi"], "")
                    )
                if not nv_raw:
                    nv_raw = _strip_dot_zero_text(
                        _lay_gia_tri_dong_thamso(r_pc, ["MaNV_ChuTri", "ChuTri", "CanBoChuTri", "MaNV"], "")
                    )

    matched_nv = None
    for cand_code in _extract_manv_list(nv_raw):
        if cand_code in nv_opts:
            matched_nv = cand_code
            break
    if not matched_nv and nv_raw and df_cb_gv is not None and not df_cb_gv.empty:
        nv_low = nv_raw.lower()
        for _, r_cb in df_cb_gv.iterrows():
            ma_cb = _norm_manv_id(r_cb.get("_MA_NV", ""))
            ten_cb = str(r_cb.get("_TEN_NV", "") or "").strip().lower()
            if ma_cb in nv_opts and ten_cb and (ten_cb == nv_low or ten_cb in nv_low or nv_low in ten_cb):
                matched_nv = ma_cb
                break

    matched_phong = None
    if phong_raw:
        p_up = phong_raw.strip().upper()
        p_low = phong_raw.strip().lower()
        p_no_dot = _strip_dot_zero_text(phong_raw).upper()

        if df_phonghub is not None and not df_phonghub.empty:
            for _, r_ph in df_phonghub.iterrows():
                m_ph = _strip_dot_zero_text(r_ph.get("Maphonghub", ""))
                t_ph = str(r_ph.get("Tenphonghub", "") or "").strip()
                if (
                    m_ph.upper() in {p_up, p_no_dot}
                    or t_ph.upper() in {p_up, p_no_dot}
                    or (t_ph and (p_low in t_ph.lower() or t_ph.lower() in p_low))
                ):
                    if m_ph in phong_opts:
                        matched_phong = m_ph
                        break

        if not matched_phong:
            for ph in phong_opts:
                ph_s = str(ph).strip()
                ph_u = ph_s.upper()
                ph_no_dot = _strip_dot_zero_text(ph_s).upper()
                if ph_u in {p_up, p_no_dot} or ph_no_dot in {p_up, p_no_dot}:
                    matched_phong = ph
                    break

        if not matched_phong:
            for ph in phong_opts:
                ph_s = str(ph).strip()
                if ph_s and (p_low in ph_s.lower() or ph_s.lower() in p_low):
                    matched_phong = ph
                    break

    return matched_phong, matched_nv, phong_raw, nv_raw


def _nap_dau_viec_tu_thamso_sang_khoi1(
    row_dm, df_pc, df_cb_gv, df_phonghub, nv_opts, phong_opts, fallback_key="1"
):
    ma_dm, ten_viec, phong_ql = _xay_dung_ma_ten_va_phongql_c2(row_dm, fallback_key=fallback_key)

    what_raw = _lay_gia_tri_dong_thamso(
        row_dm,
        ["What_Chuan", "What", "What_CuTheHoa", "What_C2", "DauRa", "SanPham", "MucTieu"],
        "",
    )
    why_raw = _lay_gia_tri_dong_thamso(
        row_dm,
        ["Why_Chuan", "Why", "Why_CuTheHoa", "Why_C2", "CanCu", "MucDich", "LyDo"],
        "",
    )
    where_raw = _lay_gia_tri_dong_thamso(
        row_dm,
        ["Where_Chuan", "Where", "Where_CuTheHoa", "Where_C2", "PhamVi", "DiaDiem", "DonViApDung"],
        "",
    )
    how_raw = _lay_gia_tri_dong_thamso(
        row_dm,
        ["How_Chuan", "How", "How_CuTheHoa", "How_C2", "CachThuc", "QuyTrinh", "CacBuoc"],
        "",
    )
    han_raw = _lay_gia_tri_dong_thamso(
        row_dm,
        ["HanHoanThanh", "ThoiHan", "ThoiHanHoanThanh", "TanSuat", "HanMacDinh"],
        "T+1 17:00",
    )
    cap_do_raw = _lay_gia_tri_dong_thamso(
        row_dm,
        ["CapDoDinhGia", "CapDo", "MucDo", "CapDoCongViec"],
        "Cấp 2 - Trung bình",
    )
    diem_raw = _lay_gia_tri_dong_thamso(
        row_dm,
        ["ĐieminhGia", "DiemDinhGia", "Diem", "SoDiem", "DiemChuan"],
        "",
    )
    link_raw = _lay_gia_tri_dong_thamso(
        row_dm,
        [
            "LinkChecklist", "Link_Checklist", "ChecklistLink", "Checklist_Link",
            "LinkHuongDan", "Link_Huong_Dan", "TenSheetChecklist", "Checklist", "Link",
        ],
        "",
    )
    if link_raw and "#" not in link_raw and not re.match(r"^(https?://|www\.)", link_raw, flags=re.IGNORECASE):
        sheets_tmp = [s.strip() for s in re.split(r"[;\r\n]+", link_raw) if s.strip()]
        link_raw = "; ".join(
            s if "#" in s else f"parameters/checklist_nq1.xlsx#{s}"
            for s in sheets_tmp
        )

    matched_phong, matched_nv, phong_raw, nv_raw = _giai_ma_phong_va_canbo_c2(
        row_dm=row_dm,
        df_pc=df_pc,
        df_cb_gv=df_cb_gv,
        df_phonghub=df_phonghub,
        nv_opts=nv_opts,
        phong_opts=phong_opts,
    )

    phong_disp = matched_phong or phong_ql or phong_raw
    what_seed = what_raw if what_raw else "\n".join([
        f"Thực hiện công việc cấp 2 ({ma_dm}): {ten_viec}",
        "- ",
        "- ",
        "- ",
    ])
    why_seed = why_raw if why_raw else "\n".join([
        f"Thực hiện chức năng nhiệm vụ cấp 2 ({ma_dm}) — Phòng quản lý: {phong_disp or '—'}",
        "- ",
        "- ",
    ])
    where_seed = where_raw if where_raw else "\n".join([
        phong_disp or "- ",
        "- ",
        "- ",
    ])
    how_seed = how_raw if how_raw else "\n".join([
        "- ",
        "- ",
        "- ",
        "- ",
        "- ",
        "- ",
    ])

    diem_val = _to_int_or_none(diem_raw)
    cap_do_matched = cap_do_raw
    if cap_do_matched not in CAP_DO_DINH_GIA_MAC_DINH:
        for cd_key in CAP_DO_DINH_GIA_MAC_DINH:
            if cap_do_raw and (cap_do_raw.lower() in cd_key.lower() or cd_key.lower() in cap_do_raw.lower()):
                cap_do_matched = cd_key
                break

    hint_parts = [f"MaCV: {ma_dm}", f"TenCV: {ten_viec}", f"Phongql: {phong_disp or '—'}"]
    if matched_nv or nv_raw:
        hint_parts.append(f"CB: {matched_nv or nv_raw}")
    if link_raw:
        hint_parts.append(f"Checklist: {link_raw}")

    _set_gv_form_values(
        selected_stt=1,
        tieu_de=ten_viec[:160],
        what_text=what_seed,
        why_text=why_seed,
        where_text=where_seed,
        how_text=how_seed,
        han_text=han_raw or "T+1 17:00",
        nguoi_dv_hint=" | ".join(hint_parts),
        chu_tri_viec=matched_nv,
        phong_nhan=matched_phong or (phong_opts[0] if phong_opts else None),
        ma_dm_chuan=ma_dm,
        nguon_tao=f"2 - Công việc cấp 2 ({ma_dm} | {phong_disp or '—'})",
        cap_do_dinh_gia=cap_do_matched,
        diem_dinh_gia=diem_val,
        link_checklist=link_raw,
    )


def _khoi_tao_nhap_moi_phat_sinh(nv_opts, phong_opts):
    _set_gv_form_values(
        selected_stt=1,
        tieu_de="",
        what_text="\n".join(_WHAT_DEFAULT_LINES),
        why_text="\n".join(_WHY_DEFAULT_LINES),
        where_text="\n".join(_WHERE_DEFAULT_LINES),
        how_text="\n".join(_HOW_DEFAULT_LINES),
        han_text="T+1 17:00",
        nguoi_dv_hint="Công việc phát sinh (TT) — chuyển thẳng Đã giao (Chờ thực hiện) và thiết lập luồng phê duyệt hoàn thành công việc.",
        chu_tri_viec=nv_opts[0] if nv_opts else None,
        phong_nhan=phong_opts[0] if phong_opts else None,
        ma_dm_chuan="",
        nguon_tao="3 - Nhập mới công việc phát sinh (Công việc TT)",
        cap_do_dinh_gia="Cấp 2 - Trung bình",
        diem_dinh_gia=20,
        link_checklist="",
    )


def _render_che_do_giao_viec(
    df_kl, df_dv, p_luu, nv_opts, nv_labels, phong_opts, phong_labels,
    df_cb_gv, df_phonghub, goi_y_ptp, goi_y_tp, goi_y_pgd, goi_y_gd,
    df_dm=None, df_pc=None, dm_source_path="",
    current_manv="", current_user="", current_role="",
):
    loai_giao_viec = st.radio(
        "Chọn loại giao việc:",
        [
            "1 - Từ kết luận",
            "2 - Từ công việc thường xuyên (Chức năng nhiệm vụ)",
            "3 - Từ nhập mới (Công việc phát sinh)",
        ],
        horizontal=True,
        key="gv_loai_nguon_radio_v2",
    )
    st.markdown("---")

    is_thuong_xuyen = loai_giao_viec.startswith("2")
    is_phat_sinh = loai_giao_viec.startswith("3")
    uses_completion_flow = is_thuong_xuyen or is_phat_sinh

    actor_info = _lay_thong_tin_canbo_actor(
        current_manv, current_user=current_user, df_cb_gv=df_cb_gv, df_phonghub=df_phonghub
    )
    role_u = str(current_role or "").strip().upper()
    # Yêu cầu 1: Chỉ người từ Phó phòng trở lên mới được giao việc trong "Giao việc từ công việc thường xuyên"
    can_giao_thuong_xuyen = (role_u == "ADMIN") or bool(actor_info["is_pho_phong_tro_len"])
    actor_phong_set = {
        str(x).strip().upper()
        for x in (actor_info["phong_raw"], actor_info["ma_phong"], actor_info["ten_phong"])
        if str(x).strip()
    }

    if is_thuong_xuyen:
        if not can_giao_thuong_xuyen:
            st.error(
                f"🚫 **Chưa đủ cấp bậc giao việc thường xuyên:** Tài khoản **{actor_info['ma_nv'] or current_user or '—'}** "
                f"(CAPBAC: `{actor_info['capbac'] or 'Chưa rõ'}`) không thuộc nhóm **Phó phòng trở lên** "
                "(GIÁM ĐỐC, PGĐ, Trưởng Phòng, Phó Trưởng Phòng). Bạn vẫn có thể dùng **1 - Từ kết luận** hoặc **3 - Từ nhập mới**."
            )
            return
        if role_u != "ADMIN" and actor_info["capbac_u"] in {"TRƯỞNG PHÒNG", "TRUONG PHONG", "TP", "PHÓ TRƯỞNG PHÒNG", "PHO TRUONG PHONG", "PTP"}:
            st.info(
                f"🔒 **Phạm vi phòng (`PHONG`):** Cấp bậc `{actor_info['capbac']}` chỉ được giao việc cho người chủ trì thuộc phòng mình "
                f"(`{actor_info['ten_phong'] or actor_info['phong_raw'] or '—'}`)."
            )

    ma_kl_cur = ""
    chu_tri_hop_kl = nv_opts[0] if nv_opts else ""
    items_kl = []
    row_kl_selected = pd.Series(dtype=object)

    if uses_completion_flow and st.session_state.get("gv_active_source_mode") not in ("THUONG_XUYEN", "PHAT_SINH"):
        st.session_state["gv_duyet_ngay"] = True

    if loai_giao_viec.startswith("1"):
        if df_kl is None or df_kl.empty:
            st.warning(
                "Chưa có Kết luận nào được lưu. Bạn có thể chuyển sang chế độ **1 - Soạn thảo kết luận**, "
                "hoặc chọn **2 - Từ công việc thường xuyên** / **3 - Từ nhập mới (Công việc phát sinh)**."
            )
            return

        st.markdown("#### Chọn Kết luận đã lưu để triển khai giao việc")
        f1, f2 = st.columns([1.4, 1])
        kw_kl = f1.text_input(
            "🔍 Tìm kết luận (mã, tiêu đề, nội dung):",
            value="",
            placeholder="Nhập từ khóa lọc kết luận...",
            key="gv_mode2_search_kl_v2",
        ).strip().lower()

        df_kl_view = df_kl.copy()
        if kw_kl:
            mask_k = (
                df_kl_view["MaKetLuan"].astype(str).str.lower().str.contains(kw_kl, na=False)
                | df_kl_view["SoHieu"].astype(str).str.lower().str.contains(kw_kl, na=False)
                | df_kl_view["TieuDe"].astype(str).str.lower().str.contains(kw_kl, na=False)
                | df_kl_view["NoiDungKetLuan"].astype(str).str.lower().str.contains(kw_kl, na=False)
            )
            df_kl_view = df_kl_view[mask_k]

        if df_kl_view.empty:
            st.warning("Không tìm thấy kết luận phù hợp.")
            return

        kl_opts = [
            (idx, f"{r.get('MaKetLuan', '')} | {r.get('NgayHop', '')} — {r.get('TieuDe', '')}")
            for idx, r in df_kl_view.iterrows()
        ]
        picked_idx = f2.selectbox(
            "Kết luận cần giao việc",
            options=[x[0] for x in kl_opts],
            format_func=lambda i: dict(kl_opts)[i],
            key="gv_mode2_pick_kl_v2",
        )
        row_kl_selected = df_kl.loc[picked_idx]
        ma_kl_cur = _strip_dot_zero_text(row_kl_selected.get("MaKetLuan", ""))
        chu_tri_hop_kl = _norm_manv_id(row_kl_selected.get("NguoiGiaoViec", "") or row_kl_selected.get("ChuTri", ""))
        if chu_tri_hop_kl not in nv_opts and nv_opts:
            chu_tri_hop_kl = nv_opts[0]

        items_kl = _parse_ketluan_items(row_kl_selected)
        if not items_kl:
            st.warning("Kết luận này chưa có danh sách đầu việc chi tiết.")
            return

        if st.session_state.get("gv_active_source_mode") != "KL" or st.session_state.get("gv_active_ma_kl") != ma_kl_cur:
            st.session_state["gv_active_source_mode"] = "KL"
            st.session_state["gv_active_ma_kl"] = ma_kl_cur
            _nap_dau_viec_tu_kl_sang_khoi1(items_kl[0], row_kl_selected, nv_opts, phong_opts)

    elif is_thuong_xuyen:
        st.markdown("#### Chọn Công việc cấp 2 (`MaCV` | `TenCV` | `Phongql`)")
        if dm_source_path:
            st.caption(f"📁 Nguồn tham số: `{dm_source_path}` — Hiển thị đồng thời **MaCV**, **TenCV**, **Phongql**")
        if df_dm is None or df_dm.empty:
            st.warning(
                "Chưa tìm thấy dữ liệu công việc cấp 2. "
                "Bạn có thể chọn **3 - Từ nhập mới (Công việc phát sinh)** để nhập trực tiếp."
            )
            return

        dm_search_col1, dm_search_col2 = st.columns([1.1, 1.9])
        kw_dm = dm_search_col1.text_input(
            "🔍 Lọc theo MaCV / TenCV / Phongql:",
            value="",
            placeholder="Nhập mã CV, tên CV hoặc phòng QL...",
            key="gv_mode2_search_dm_v2",
        ).strip().lower()

        df_dm_view = df_dm.copy()
        if kw_dm:
            mask_dm = pd.Series(False, index=df_dm_view.index)
            for c in df_dm_view.columns:
                mask_dm = mask_dm | df_dm_view[c].astype(str).str.lower().str.contains(kw_dm, na=False)
            df_dm_view = df_dm_view[mask_dm]

        if df_dm_view.empty:
            st.warning("Không tìm thấy công việc cấp 2 phù hợp với từ khóa.")
            return

        dm_label_map = {}
        dm_choice_keys = []
        for pos_i, (idx_d, r_d) in enumerate(df_dm_view.iterrows()):
            ma_cv_i, ten_cv_i, phong_ql_i = _xay_dung_ma_ten_va_phongql_c2(r_d, fallback_key=str(idx_d + 1))
            phong_ql_lbl = phong_labels.get(phong_ql_i, phong_ql_i) if phong_ql_i else "Chưa rõ phòng"
            opt_key = f"{idx_d}::{pos_i}"
            dm_choice_keys.append(opt_key)
            dm_label_map[opt_key] = f"{ma_cv_i} | {ten_cv_i} | {phong_ql_lbl}"

        picked_dm_key = dm_search_col2.selectbox(
            "Chọn công việc cấp 2 (MaCV | TenCV | Phongql)",
            options=dm_choice_keys,
            format_func=lambda k: dm_label_map.get(k, k),
            key="gv_mode2_pick_dm_key_v2",
        )
        picked_dm_idx = int(str(picked_dm_key).split("::", 1)[0])
        row_dm_sel = df_dm.loc[picked_dm_idx]
        ma_dm_sel, _, _ = _xay_dung_ma_ten_va_phongql_c2(row_dm_sel, fallback_key=str(picked_dm_idx + 1))

        if (
            st.session_state.get("gv_active_source_mode") != "THUONG_XUYEN"
            or st.session_state.get("gv_active_dm_key") != picked_dm_key
        ):
            st.session_state["gv_active_source_mode"] = "THUONG_XUYEN"
            st.session_state["gv_active_ma_dm"] = ma_dm_sel
            st.session_state["gv_active_dm_key"] = picked_dm_key
            st.session_state["gv_duyet_ngay"] = True
            _nap_dau_viec_tu_thamso_sang_khoi1(
                row_dm=row_dm_sel,
                df_pc=df_pc,
                df_cb_gv=df_cb_gv,
                df_phonghub=df_phonghub,
                nv_opts=nv_opts,
                phong_opts=phong_opts,
                fallback_key=str(picked_dm_idx + 1),
            )

    else:
        st.markdown("#### Nhập mới Công việc phát sinh (Công việc TT)")
        if st.session_state.get("gv_active_source_mode") != "PHAT_SINH":
            st.session_state["gv_active_source_mode"] = "PHAT_SINH"
            st.session_state["gv_duyet_ngay"] = True
            _khoi_tao_nhap_moi_phat_sinh(nv_opts, phong_opts)

        if st.button("🧹 Xóa trắng khung nhập công việc phát sinh mới", key="gv_btn_clear_new_task_v2"):
            st.session_state["gv_duyet_ngay"] = True
            _khoi_tao_nhap_moi_phat_sinh(nv_opts, phong_opts)
            st.rerun()

    _apply_pending_gv_form_values(nv_opts, phong_opts)

    col_k1, col_k2 = st.columns([1.15, 0.85], gap="large")

    with col_k2:
        if loai_giao_viec.startswith("1"):
            st.markdown("#### Khối 2: Văn bản kết luận (Từ 1 đến hết — Bấm chọn đầu việc để giao)")
            vb_full_text = _build_vanban_text_from_row(row_kl_selected, nv_labels=nv_labels, df_cb_gv=df_cb_gv)
            st.text_area(
                "Nội dung văn bản kết luận",
                value=vb_full_text,
                height=260,
                disabled=True,
                key="gv_mode2_preview_vb_v2",
            )

            st.markdown("**Chọn đầu việc bên dưới để chuyển sang Khối 1 nhập bổ sung What / Why / Where / How:**")
            da_giao_titles = set()
            if df_dv is not None and not df_dv.empty and "MaKetLuan" in df_dv.columns:
                dv_of_kl = df_dv[df_dv["MaKetLuan"].astype(str) == ma_kl_cur]
                da_giao_titles = {
                    str(t).strip().lower()
                    for t in dv_of_kl["TieuDeViec"].tolist()
                    if str(t).strip()
                }

            for it in items_kl:
                stt_i = int(it.get("stt", 1))
                nd_i = str(it.get("noi_dung", "") or "")
                is_active = int(st.session_state.get("gv_selected_stt", 1)) == stt_i
                is_done = nd_i[:160].strip().lower() in da_giao_titles
                badge = "✅ Đã giao" if is_done else ("👉 Đang chọn" if is_active else "⏳ Chờ giao")
                btn_label = f"[{badge}] STT {stt_i}: {nd_i[:75]}{'...' if len(nd_i) > 75 else ''}"
                if st.button(
                    btn_label,
                    type="primary" if is_active else "secondary",
                    use_container_width=True,
                    key=f"gv_pick_item_btn_v2_{ma_kl_cur}_{stt_i}",
                ):
                    _nap_dau_viec_tu_kl_sang_khoi1(it, row_kl_selected, nv_opts, phong_opts)
                    st.rerun()

        elif is_thuong_xuyen:
            st.markdown("#### Khối 2: Danh mục Công việc cấp 2 (`MaCV`, `TenCV`, `Phongql`)")
            if df_dm is not None and not df_dm.empty:
                c2_preview_rows = []
                for idx_r, r_row in df_dm.iterrows():
                    m_c2, t_c2, p_c2 = _xay_dung_ma_ten_va_phongql_c2(r_row, fallback_key=str(idx_r + 1))
                    c2_preview_rows.append({
                        "MaCV": m_c2,
                        "TenCV": t_c2,
                        "Phongql": phong_labels.get(p_c2, p_c2) if p_c2 else "",
                    })
                st.dataframe(pd.DataFrame(c2_preview_rows), use_container_width=True, hide_index=True, height=340)
            else:
                st.info("Chưa có dữ liệu công việc cấp 2.")

        else:
            st.markdown("#### Khối 2: Tóm tắt cấu trúc giao việc phát sinh (Công việc TT)")
            st.info(
                "• **What**: 4 gạch đầu dòng\n"
                "• **Why**: 3 gạch đầu dòng\n"
                "• **Where**: 3 gạch đầu dòng\n"
                "• **How**: 6 gạch đầu dòng\n"
                "• **Phê duyệt**: Chuyển thẳng **Đã giao (Chờ thực hiện)** & thiết lập **Luồng phê duyệt hoàn thành công việc**."
            )
            diem_prev = int(_to_int_or_none(st.session_state.get("gv_diem_dinh_gia", 20)) or 20)
            st.text_area(
                "Xem nhanh nội dung đang soạn",
                value=(
                    f"Tên đầu việc: {st.session_state.get('gv_td_chot', '') or '—'}\n"
                    f"Cấp độ & Điểm định giá: {st.session_state.get('gv_cap_do_dinh_gia', '')} ({diem_prev} điểm)\n"
                    f"Link Checklist: {st.session_state.get('gv_link_checklist', '') or '—'}\n"
                    f"Hạn hoàn thành: {st.session_state.get('gv_han', '') or '—'}\n\n"
                    f"[What - 4 ý]\n{st.session_state.get('gv_what_edit', '')}\n\n"
                    f"[Why - 3 ý]\n{st.session_state.get('gv_why_edit', '')}\n\n"
                    f"[Where - 3 ý]\n{st.session_state.get('gv_where_edit', '')}\n\n"
                    f"[How - 6 ý]\n{st.session_state.get('gv_how_edit', '')}"
                ),
                height=340,
                disabled=True,
                key="gv_mode2_preview_new_task_v2",
            )

    with col_k1:
        st.markdown(f"#### Khối 1: Chi tiết giao việc ({st.session_state.get('gv_nguon_tao') or loai_giao_viec})")
        if st.session_state.get("gv_nguoi_dv_goi_y"):
            st.info(f"📌 Thông tin nguồn: **{st.session_state['gv_nguoi_dv_goi_y']}** | **Hạn:** `{st.session_state.get('gv_han', '')}`")

        tieu_de_viec = st.text_input("Tên đầu việc giao", key="gv_td_chot")
        link_checklist_inp = st.text_input(
            "Đường link Checklist hướng dẫn trong `parameters/` hoặc URL (`LinkChecklist`)",
            placeholder="VD: parameters/checklist_nq1.xlsx#TCTD_linhtien (nhiều link cách nhau dấu ';')",
            key="gv_link_checklist",
        )

        st.markdown("**Định giá công việc theo Cấp độ & Điểm (`CapDoDinhGia`, `ĐieminhGia` / `DiemDinhGia` — số nguyên):**")
        dg1, dg2 = st.columns(2)
        cap_do_opts = list(CAP_DO_DINH_GIA_MAC_DINH.keys())
        cap_do_cur = st.session_state.get("gv_cap_do_dinh_gia", "Cấp 2 - Trung bình")
        if cap_do_cur not in cap_do_opts:
            cap_do_cur = "Cấp 2 - Trung bình"
            st.session_state["gv_cap_do_dinh_gia"] = cap_do_cur

        def _on_change_cap_do_gv():
            cd_new = st.session_state.get("gv_cap_do_dinh_gia", "Cấp 2 - Trung bình")
            st.session_state["gv_diem_dinh_gia"] = int(CAP_DO_DINH_GIA_MAC_DINH.get(cd_new, 20))

        dg1.selectbox(
            "Cấp độ định giá (`CapDoDinhGia`)",
            options=cap_do_opts,
            key="gv_cap_do_dinh_gia",
            on_change=_on_change_cap_do_gv,
        )
        diem_chon = int(
            dg2.number_input(
                "Điểm định giá (số nguyên)",
                min_value=0,
                max_value=1000,
                step=1,
                key="gv_diem_dinh_gia",
            )
        )

        st.caption("Mỗi dòng bắt đầu bằng `- ` (xuống dòng bình thường bằng `Enter`): **What (4 ý)**, **Why (3 ý)**, **Where (3 ý)**, **How (6 ý)**.")
        what_chuan = st.text_area("What (4 ý — Nội dung / Đầu ra cần đạt)", height=115, key="gv_what_edit")
        why_chuan = st.text_area("Why (3 ý — Căn cứ / Mục tiêu / Lý do)", height=95, key="gv_why_edit")
        where_chuan = st.text_area("Where (3 ý — Phạm vi / Địa điểm / Đơn vị / Hệ thống áp dụng)", height=95, key="gv_where_edit")
        how_chuan = st.text_area("How (6 ý — Các bước triển khai thực hiện)", height=155, key="gv_how_edit")

        kieu_giao = st.selectbox(
            "Kiểu giao việc",
            ["Giao PGĐ / Phòng", "Giao thẳng Cá nhân"],
            key="gv_kieu_giao",
        )
        cg1, cg2 = st.columns(2)

        phong_choices_gv = list(phong_opts)
        if is_thuong_xuyen and role_u != "ADMIN" and actor_info["capbac_u"] in {
            "TRƯỞNG PHÒNG", "TRUONG PHONG", "TP", "PHÓ TRƯỞNG PHÒNG", "PHO TRUONG PHONG", "PTP"
        } and actor_phong_set:
            filtered_ph = [p for p in phong_opts if str(p).strip().upper() in actor_phong_set]
            if filtered_ph:
                phong_choices_gv = filtered_ph
                if st.session_state.get("gv_phong_nhan") not in phong_choices_gv:
                    st.session_state["gv_phong_nhan"] = phong_choices_gv[0]

        phong_nhan = cg1.selectbox(
            "Phòng / HUB nhận việc (`Phongql`)",
            options=phong_choices_gv,
            format_func=lambda x: phong_labels.get(x, x) if phong_labels else x,
            key="gv_phong_nhan",
        )

        nv_theo_phong = []
        if df_cb_gv is not None and not df_cb_gv.empty and phong_nhan:
            p_sel_u = str(phong_nhan).strip().upper()
            for _, r_cb in df_cb_gv.iterrows():
                m_cb = _norm_manv_id(r_cb.get("_MA_NV", ""))
                if not m_cb or m_cb not in nv_opts:
                    continue
                ma_ph_row, ten_ph_row, raw_ph_row = _lay_phong_cua_canbo_duoc_phe_duyet(
                    m_cb, df_cb_gv=df_cb_gv, df_phonghub=df_phonghub
                )
                if p_sel_u in {
                    str(ma_ph_row or "").strip().upper(),
                    str(ten_ph_row or "").strip().upper(),
                    str(raw_ph_row or "").strip().upper(),
                }:
                    nv_theo_phong.append(m_cb)

        # Yêu cầu 1: Từ Trưởng phòng trở xuống chỉ được giao việc cho người chủ trì là cán bộ của phòng mình (cột PHONG)
        restrict_chutri_to_own_phong = (
            is_thuong_xuyen
            and role_u != "ADMIN"
            and actor_info["capbac_u"] in {
                "TRƯỞNG PHÒNG", "TRUONG PHONG", "TP",
                "PHÓ TRƯỞNG PHÒNG", "PHO TRUONG PHONG", "PTP",
            }
        )

        if restrict_chutri_to_own_phong:
            own_phong_nv = []
            if df_cb_gv is not None and not df_cb_gv.empty and actor_phong_set:
                for _, r_cb in df_cb_gv.iterrows():
                    m_cb = _norm_manv_id(r_cb.get("_MA_NV", ""))
                    if not m_cb or m_cb not in nv_opts:
                        continue
                    ma_ph_row, ten_ph_row, raw_ph_row = _lay_phong_cua_canbo_duoc_phe_duyet(
                        m_cb, df_cb_gv=df_cb_gv, df_phonghub=df_phonghub
                    )
                    row_ph_set = {
                        str(x).strip().upper()
                        for x in (ma_ph_row, ten_ph_row, raw_ph_row)
                        if str(x).strip()
                    }
                    if row_ph_set & actor_phong_set:
                        own_phong_nv.append(m_cb)
            nv_chutri_choices = own_phong_nv or (nv_theo_phong if nv_theo_phong else nv_opts)
        else:
            if is_thuong_xuyen and st.session_state.get("gv_last_synced_dm_key") != st.session_state.get("gv_active_dm_key"):
                st.session_state["gv_last_synced_dm_key"] = st.session_state.get("gv_active_dm_key")
                if nv_theo_phong:
                    st.session_state["gv_chutri_viec"] = nv_theo_phong[0]

            cur_chutri_ss = st.session_state.get("gv_chutri_viec")
            if cur_chutri_ss in nv_opts and cur_chutri_ss not in nv_theo_phong:
                nv_chutri_choices = [cur_chutri_ss] + [m for m in nv_theo_phong if m != cur_chutri_ss] + [
                    m for m in nv_opts if m != cur_chutri_ss and m not in nv_theo_phong
                ]
            elif kieu_giao == "Giao PGĐ / Phòng" and nv_theo_phong:
                nv_chutri_choices = nv_theo_phong + [m for m in nv_opts if m not in nv_theo_phong]
            else:
                nv_chutri_choices = nv_opts

        if st.session_state.get("gv_chutri_viec") not in nv_chutri_choices and nv_chutri_choices:
            st.session_state["gv_chutri_viec"] = nv_chutri_choices[0]

        chu_tri_viec = cg2.selectbox(
            "Cán bộ Chủ trì thực hiện",
            options=nv_chutri_choices,
            format_func=lambda x: nv_labels.get(x, x),
            key="gv_chutri_viec",
        )

        phong_map_target = phong_nhan or (phong_choices_gv[0] if phong_choices_gv else "")

        tp_phong, pgd_phong, ten_phong_hien_thi = _lay_lanh_dao_theo_phonghub(
            df_phonghub, df_cb_gv, phong_map_target
        )
        goi_y_td = _goi_y_theo_doi_4cot(df_cb_gv, chu_tri_viec, phong_map_target, df_phonghub=df_phonghub)

        phong_watch_sig = f"{kieu_giao}||{phong_map_target}||{chu_tri_viec}||{','.join(tp_phong)}||{','.join(pgd_phong)}"
        if kieu_giao == "Giao PGĐ / Phòng" and st.session_state.get("gv_last_phong_watch_sig") != phong_watch_sig:
            st.session_state["gv_last_phong_watch_sig"] = phong_watch_sig
            auto_td = [m for m in (tp_phong + pgd_phong) if m and m != chu_tri_viec and m in nv_opts]
            st.session_state["gv_theo_doi"] = auto_td

        tp_txt = ", ".join(_lay_ten_can_bo(m, df_cb_gv=df_cb_gv, nv_labels=nv_labels) for m in tp_phong) if tp_phong else "—"
        pgd_txt = ", ".join(_lay_ten_can_bo(m, df_cb_gv=df_cb_gv, nv_labels=nv_labels) for m in pgd_phong) if pgd_phong else "—"
        st.caption(
            f"🏢 Phòng / HUB: **{ten_phong_hien_thi or phong_map_target}** (`{phong_map_target}`) — "
            f"**TP:** {tp_txt} | **PGĐPT:** {pgd_txt}"
        )

        st.multiselect(
            "Cán bộ Phối hợp",
            options=nv_opts,
            default=[],
            format_func=lambda x: nv_labels.get(x, x),
            key="gv_phoi_hop",
        )
        theo_doi_options = sorted(list(set(nv_opts + goi_y_td + tp_phong + pgd_phong)))
        default_td_init = [m for m in goi_y_td if m in theo_doi_options]
        theo_doi_chon = st.multiselect(
            "Cán bộ Theo dõi (tự động gắn TP & PGĐPT của Phòng/HUB khi giao đơn vị)",
            options=theo_doi_options,
            default=default_td_init,
            format_func=lambda x: nv_labels.get(x, x),
            key="gv_theo_doi",
        )

        def _render_regular_flexible_chain(prefix_chain):
            st.caption(
                "📌 **Giao việc thường xuyên:** Không gán cứng chuỗi mặc định. Có thể chọn người rà soát/duyệt (như **PTP**, **TP**, **PGĐPT**, **GĐ**); "
                "nếu để trống thì người duyệt cuối ở luồng là người được chọn sau cùng (theo quy định TT, **cấp duyệt hoàn thành thấp nhất là TP**, **PTP không duyệt hoàn thành**)."
            )
            c1, c2, c3 = st.columns(3)
            ptp_sel = c1.multiselect(
                "PTP rà soát/chuyển tiếp (tùy chọn)",
                options=nv_opts,
                default=[],
                format_func=lambda x: nv_labels.get(x, x),
                key=f"{prefix_chain}_ptp_flex",
            )
            tp_sel = c2.multiselect(
                "TP duyệt/chuyển tiếp (tùy chọn)",
                options=nv_opts,
                default=[],
                format_func=lambda x: nv_labels.get(x, x),
                key=f"{prefix_chain}_tp_flex",
            )
            pgd_sel = c3.multiselect(
                "PGĐ PT duyệt/chuyển tiếp (tùy chọn)",
                options=nv_opts,
                default=[],
                format_func=lambda x: nv_labels.get(x, x),
                key=f"{prefix_chain}_pgd_flex",
            )

            gd_choices = [""] + list(nv_opts)
            gd_sel = st.selectbox(
                "GĐ duyệt cuối (tùy chọn — để trống nếu chốt tại TP/PGĐPT)",
                options=gd_choices,
                index=0,
                format_func=lambda x: FINAL_APPROVER_OPTION if x == "" else nv_labels.get(x, x),
                key=f"{prefix_chain}_gd_flex",
            )
            extra_sel = st.multiselect(
                "Bổ sung người duyệt khác (tùy chọn)",
                options=nv_opts,
                default=[],
                format_func=lambda x: nv_labels.get(x, x),
                key=f"{prefix_chain}_extra_flex",
            )

            steps_out = []
            for m in (ptp_sel + tp_sel + pgd_sel + extra_sel):
                m_c = _norm_manv_id(m)
                if m_c and m_c not in steps_out:
                    steps_out.append(m_c)
            gd_c = _norm_manv_id(gd_sel)
            if gd_c:
                if gd_c in steps_out:
                    steps_out.remove(gd_c)
                steps_out.append(gd_c)
            return steps_out

        def _render_chain_picker(prefix_chain):
            def_tp_list = [m for m in tp_phong if m in nv_opts][:1]
            def_pgd_list = [m for m in pgd_phong if m in nv_opts][:1]
            c1, c2, c3, c4 = st.columns(4)
            ptp_sel = c1.multiselect(
                "1. PTP (Duyệt HT)",
                options=nv_opts,
                default=[m for m in goi_y_ptp if m in nv_opts][:1],
                format_func=lambda x: nv_labels.get(x, x),
                key=f"{prefix_chain}_ptp_v2",
            )
            tp_sel = c2.multiselect(
                "2. TP (Duyệt HT)",
                options=nv_opts,
                default=def_tp_list,
                format_func=lambda x: nv_labels.get(x, x),
                key=f"{prefix_chain}_tp_v2",
            )
            pgd_sel = c3.multiselect(
                "3. PGĐ PT (Duyệt HT)",
                options=nv_opts,
                default=def_pgd_list,
                format_func=lambda x: nv_labels.get(x, x),
                key=f"{prefix_chain}_pgd_v2",
            )
            def_gd = goi_y_gd[0] if (goi_y_gd and goi_y_gd[0] in nv_opts) else nv_opts[-1]
            gd_sel = c4.selectbox(
                "Nấc cuối — GĐ (Duyệt HT)",
                options=nv_opts,
                index=nv_opts.index(def_gd),
                format_func=lambda x: nv_labels.get(x, x),
                key=f"{prefix_chain}_gd_v2",
            )
            extra_sel = st.multiselect(
                "Bổ sung người duyệt hoàn thành công việc trước GĐ",
                options=nv_opts,
                default=[],
                format_func=lambda x: nv_labels.get(x, x),
                key=f"{prefix_chain}_extra_v2",
            )
            steps_out = []
            for m in (ptp_sel + tp_sel + pgd_sel + extra_sel):
                m_c = _norm_manv_id(m)
                if m_c and m_c not in steps_out:
                    steps_out.append(m_c)
            gd_c = _norm_manv_id(gd_sel)
            if gd_c in steps_out:
                steps_out.remove(gd_c)
            if gd_c:
                steps_out.append(gd_c)
            return steps_out

        chuoi_dich_danh = []
        if is_thuong_xuyen:
            st.markdown("**Luồng phê duyệt hoàn thành công việc thường xuyên:**")
            chuoi_dich_danh = _render_regular_flexible_chain("gv_tx_ht")
            default_tp_fallback = next((m for m in tp_phong if _norm_manv_id(m)), "") or (
                _norm_manv_id(nv_opts[-1]) if nv_opts else ""
            )
            nguoi_duyet_dau = chuoi_dich_danh[0] if chuoi_dich_danh else default_tp_fallback
            if chuoi_dich_danh:
                st.caption(
                    "Luồng phê duyệt hoàn thành công việc: "
                    + " → ".join(_lay_ten_can_bo(m, df_cb_gv=df_cb_gv, nv_labels=nv_labels) for m in chuoi_dich_danh)
                    + " *(Người cuối cùng trong chuỗi sẽ chốt khi không chọn bước tiếp theo)*"
                )
            else:
                st.caption(
                    "Chưa chọn bước trước — mặc định trình thẳng cấp **TP** của đơn vị: "
                    f"**{_lay_ten_can_bo(nguoi_duyet_dau, df_cb_gv=df_cb_gv, nv_labels=nv_labels)}** "
                    "(nếu không chọn người duyệt kế tiếp thì cấp TP này là người duyệt cuối cùng)."
                )
            kieu_phe_duyet = "Luồng phê duyệt hoàn thành thường xuyên"
        elif is_phat_sinh:
            st.markdown("**Luồng phê duyệt hoàn thành công việc:**")
            st.info(
                "Đầu việc sẽ chuyển thẳng **Đã giao (Chờ thực hiện)**; chuỗi dưới đây là **Luồng phê duyệt hoàn thành công việc** khi trình kết quả."
            )
            chuoi_dich_danh = _render_chain_picker("gv_ps_ht")
            nguoi_duyet_dau = chuoi_dich_danh[0] if chuoi_dich_danh else (_norm_manv_id(nv_opts[-1]) if nv_opts else "")
            st.caption(
                "Luồng phê duyệt hoàn thành công việc: "
                + " → ".join(_lay_ten_can_bo(m, df_cb_gv=df_cb_gv, nv_labels=nv_labels) for m in chuoi_dich_danh)
            )
            kieu_phe_duyet = "Luồng phê duyệt hoàn thành công việc"
        else:
            st.markdown("**Luồng phê duyệt hoàn thành công việc:**")
            kieu_phe_duyet = st.radio(
                "Hình thức phê duyệt hoàn thành công việc",
                ["Trình thẳng (Chủ trì cuộc họp duyệt)", "Trình theo chuỗi (PTP → TP → PGĐ PT → ... → GĐ)"],
                horizontal=True,
                key="gv_kieu_phe_duyet_v2",
            )

            if kieu_phe_duyet.startswith("Trình thẳng"):
                nguoi_duyet_dau = _norm_manv_id(chu_tri_hop_kl)
                st.caption(f"➡️ Người phê duyệt hoàn thành công việc: **{_lay_ten_can_bo(nguoi_duyet_dau, df_cb_gv=df_cb_gv, nv_labels=nv_labels)}**")
            else:
                chuoi_dich_danh = _render_chain_picker("gv_c")
                nguoi_duyet_dau = chuoi_dich_danh[0] if chuoi_dich_danh else (_norm_manv_id(nv_opts[-1]) if nv_opts else "")
                st.caption(
                    "Luồng phê duyệt hoàn thành công việc: "
                    + " → ".join(_lay_ten_can_bo(m, df_cb_gv=df_cb_gv, nv_labels=nv_labels) for m in chuoi_dich_danh)
                )

        han_hoan_thanh = st.text_input("Hạn hoàn thành", key="gv_han")
        if uses_completion_flow:
            duyet_ngay = st.checkbox(
                "Chuyển thẳng 'Đã giao (Chờ thực hiện)' & áp dụng Luồng phê duyệt hoàn thành công việc",
                value=True,
                key="gv_duyet_ngay",
            )
        else:
            duyet_ngay = st.checkbox("Chuyển thẳng 'Đã giao (Chờ thực hiện)'", value=False, key="gv_duyet_ngay")

        btn_save_label = (
            "💾 Lưu giao việc (Đã giao - Chờ thực hiện)"
            if uses_completion_flow
            else "💾 Lưu giao việc & Chuyển cấp phê duyệt"
        )
        if st.button(btn_save_label, type="primary", use_container_width=True, key="gv_btn_save_single_task_v2"):
            cap_do_chon = str(
                st.session_state.get("gv_cap_do_dinh_gia") or "Cấp 2 - Trung bình"
            ).strip()
            if cap_do_chon not in CAP_DO_DINH_GIA_MAC_DINH:
                cap_do_chon = "Cấp 2 - Trung bình"

            diem_raw_ss = _to_int_or_none(st.session_state.get("gv_diem_dinh_gia"))
            diem_chon = int(
                diem_raw_ss
                if diem_raw_ss is not None
                else CAP_DO_DINH_GIA_MAC_DINH.get(cap_do_chon, 20)
            )

            chu_tri_clean = _norm_manv_id(chu_tri_viec)
            if is_thuong_xuyen and not can_giao_thuong_xuyen:
                st.error("Bạn không có quyền giao việc từ công việc thường xuyên (yêu cầu từ Phó phòng trở lên).")
            elif restrict_chutri_to_own_phong and actor_phong_set:
                ma_ph_ct, ten_ph_ct, raw_ph_ct = _lay_phong_cua_canbo_duoc_phe_duyet(
                    chu_tri_clean, df_cb_gv=df_cb_gv, df_phonghub=df_phonghub
                )
                ct_ph_set = {str(x).strip().upper() for x in (ma_ph_ct, ten_ph_ct, raw_ph_ct) if str(x).strip()}
                if not (ct_ph_set & actor_phong_set):
                    st.error("Cấp bậc từ Trưởng phòng trở xuống chỉ được giao việc cho cán bộ chủ trì thuộc phòng mình (PHONG).")
                else:
                    pass
            if not tieu_de_viec.strip():
                st.warning("Vui lòng nhập Tên đầu việc giao.")
            elif not (is_thuong_xuyen and not can_giao_thuong_xuyen) and not (
                restrict_chutri_to_own_phong
                and actor_phong_set
                and not (
                    {
                        str(x).strip().upper()
                        for x in _lay_phong_cua_canbo_duoc_phe_duyet(
                            chu_tri_clean, df_cb_gv=df_cb_gv, df_phonghub=df_phonghub
                        )
                        if str(x).strip()
                    }
                    & actor_phong_set
                )
            ):
                now_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                is_ca_nhan = kieu_giao == "Giao thẳng Cá nhân"
                if uses_completion_flow:
                    chuoi_str = " -> ".join(_norm_manv_id(x) for x in chuoi_dich_danh if _norm_manv_id(x))
                else:
                    is_straight = kieu_phe_duyet.startswith("Trình thẳng")
                    chuoi_str = (
                        _norm_manv_id(chu_tri_hop_kl)
                        if is_straight
                        else " -> ".join(_norm_manv_id(x) for x in chuoi_dich_danh if _norm_manv_id(x))
                    )
                kieu_pd_val = kieu_phe_duyet

                what_clean = _chuan_hoa_gach_dau_dong(what_chuan, 4)
                why_clean = _chuan_hoa_gach_dau_dong(why_chuan, 3)
                where_clean = _chuan_hoa_gach_dau_dong(where_chuan, 3)
                how_clean = _chuan_hoa_gach_dau_dong(how_chuan, 6)

                theo_doi_final = [_norm_manv_id(x) for x in theo_doi_chon if _norm_manv_id(x)]
                if not is_ca_nhan:
                    for m_ld in (tp_phong + pgd_phong):
                        m_ld_c = _norm_manv_id(m_ld)
                        if m_ld_c and m_ld_c != chu_tri_clean and m_ld_c not in theo_doi_final:
                            theo_doi_final.append(m_ld_c)

                nguoi_duyet_dau_c = _norm_manv_id(nguoi_duyet_dau)
                han_clean = han_hoan_thanh.strip()
                diem_int_str = str(int(diem_chon))
                new_dv_row = {
                    "MaDauViecHeThong": f"DV-{datetime.now().strftime('%y%m%d')}-{uuid.uuid4().hex[:4].upper()}",
                    "MaKetLuan": _strip_dot_zero_text(ma_kl_cur),
                    "MaDanhMucChuan": _strip_dot_zero_text(st.session_state.get("gv_ma_dm_chuan", "")),
                    "NguonTao": str(st.session_state.get("gv_nguon_tao", "") or loai_giao_viec),
                    "KieuGiao": kieu_giao,
                    "TieuDeViec": tieu_de_viec.strip(),
                    "What_Chuan": what_clean,
                    "What_CuTheHoa": what_clean if is_ca_nhan else "",
                    "Why_Chuan": why_clean,
                    "Why_CuTheHoa": why_clean if is_ca_nhan else "",
                    "Where_Chuan": where_clean,
                    "Where_CuTheHoa": where_clean if is_ca_nhan else "",
                    "How_Chuan": how_clean,
                    "How_CuTheHoa": how_clean if is_ca_nhan else "",
                    "PhongNhan": _strip_dot_zero_text(phong_map_target),
                    "MaNV_ChuTri": chu_tri_clean,
                    "DS_PhoiHop": ";".join(_norm_manv_id(x) for x in st.session_state.get("gv_phoi_hop", []) if _norm_manv_id(x)),
                    "DS_TheoDoi": ";".join(theo_doi_final),
                    "LuongDuyet": chuoi_str,
                    "KieuPheDuyet": kieu_pd_val,
                    "ChuoiPheDuyetDichDanh": chuoi_str,
                    "NguoiDuyetHienTai": "" if duyet_ngay else nguoi_duyet_dau_c,
                    "HanHoanThanh": han_clean,
                    "TrangThaiViec": "Đã giao (Chờ thực hiện)" if duyet_ngay else "Chờ phê duyệt giao việc",
                    "NguoiDuyetGiaoViec": nguoi_duyet_dau_c if duyet_ngay else "",
                    "ThoiGianDuyetGiaoViec": now_str if duyet_ngay else "",
                    "NoiDungXuLy": (
                        f"[{now_str}] Giao việc ({cap_do_chon}, {int(diem_chon)} điểm) — "
                        f"Đã giao (Chờ thực hiện), Luồng duyệt hoàn thành: {chuoi_str or ('Mặc định cấp TP (' + nguoi_duyet_dau_c + ')')}, Hạn gốc: {han_clean}"
                        if uses_completion_flow
                        else f"[{now_str}] Giao việc ({cap_do_chon}, {int(diem_chon)} điểm), Hạn gốc: {han_clean}"
                    ),
                    "KetQuaThucHien": "",
                    "FileDinhKemKetQua": "",
                    "NguoiTrinhKetQua": "",
                    "ThoiGianTrinhKetQua": "",
                    "NguoiDuyetKetQua": "",
                    "ThoiGianDuyetKetQua": "",
                    "NgayTao": now_str,
                    "TrangThaiHuy": "Không",
                    "LyDoHuy": "",
                    "NgayHuy": "",
                    "NguoiHuy": "",
                    "HanGoc": han_clean,
                    "SoLanGiaHan": "0",
                    "LyDoGiaHan": "",
                    "TrangThaiGiaHan": "",
                    "CapDoDinhGia": cap_do_chon,
                    "DiemDinhGia": diem_int_str,
                    "ĐieminhGia": diem_int_str,
                    "TienDo_TP": "",
                    "TienDo_PGD": "",
                    "TienDo_GD": "",
                    "ChatLuong_TP": "",
                    "ChatLuong_PGD": "",
                    "ChatLuong_GD": "",
                    "PhoiHop_TP": "",
                    "PhoiHop_PGD": "",
                    "PhoiHop_GD": "",
                    "LinkChecklist": str(link_checklist_inp or "").strip(),
                }

                df_kl_latest, df_dv_latest = _load_luu_giaoviec(p_luu)
                df_dv_base = df_dv_latest if not df_dv_latest.empty else df_dv
                df_dv_updated = pd.concat(
                    [
                        _chuan_hoa_df_chuoi(df_dv_base, _DV_TEXT_COLS),
                        _chuan_hoa_df_chuoi(pd.DataFrame([new_dv_row]), _DV_TEXT_COLS),
                    ],
                    ignore_index=True,
                )
                ok, saved_p = _save_luu_giaoviec(p_luu, df_kl_latest if not df_kl_latest.empty else df_kl, df_dv_updated)

                if loai_giao_viec.startswith("1"):
                    cur_stt = int(st.session_state.get("gv_selected_stt", 1))
                    next_items = [x for x in items_kl if int(x.get("stt", 0)) > cur_stt]
                    if next_items:
                        _nap_dau_viec_tu_kl_sang_khoi1(next_items[0], row_kl_selected, nv_opts, phong_opts)
                elif is_phat_sinh:
                    st.session_state["gv_duyet_ngay"] = True
                    _khoi_tao_nhap_moi_phat_sinh(nv_opts, phong_opts)

                save_meta = st.session_state.get("gv_last_excel_save", {})
                nguoi_duyet_ten = _lay_ten_can_bo(nguoi_duyet_dau_c, df_cb_gv=df_cb_gv, nv_labels=nv_labels)
                trang_thai_ket_qua = "Đã giao (Chờ thực hiện)" if duyet_ngay else f"Chờ phê duyệt giao việc bởi {nguoi_duyet_ten}"
                if not ok:
                    st.session_state["gv_mode2_saved_msg"] = f"❌ Không ghi được file `{saved_p}`: {save_meta.get('error', '')}"
                elif save_meta.get("gs_ok"):
                    st.session_state["gv_mode2_saved_msg"] = (
                        f"✅ Đã lưu giao việc (`{new_dv_row['MaDauViecHeThong']}`, {cap_do_chon} / {int(diem_chon)} điểm) "
                        f"vào `{saved_p}` & **Google Sheets** -> **{trang_thai_ket_qua}**."
                    )
                else:
                    err_txt = f" (Google Sheets chưa ghi được: {save_meta.get('gs_error', '')})" if save_meta.get("gs_error") else ""
                    st.session_state["gv_mode2_saved_msg"] = (
                        f"✅ Đã lưu giao việc (`{new_dv_row['MaDauViecHeThong']}`, {cap_do_chon} / {int(diem_chon)} điểm) "
                        f"trực tiếp vào `{saved_p}` -> **{trang_thai_ket_qua}**{err_txt}."
                    )
                st.rerun()

        if st.session_state.get("gv_mode2_saved_msg"):
            st.success(st.session_state["gv_mode2_saved_msg"])


# ==============================================================================
# === KHỐI 4: XEM, GIAO TIẾP, GIA HẠN, HỦY, XỬ LÝ, PHÊ DUYỆT & CHẤM ĐIỂM ===
# ==============================================================================
def _render_danh_sach_va_duyet_viec(
    df_kl, df_dv, p_luu, base_dir, nv_opts, nv_labels, phong_opts, phong_labels,
    current_manv, current_user, current_role, df_cb_gv=None, df_phonghub=None, active_data_dir="",
):
    # Giữ nguyên toàn bộ logic Khối 4 từ bản gốc của bạn
    st.markdown("#### Xem giao việc, Giao tiếp việc, Gia hạn / Hủy bỏ, Xử lý & Phê duyệt")
    if df_dv is None or df_dv.empty:
        st.info("Chưa có đầu việc nào.")
        return

    df_dv_clean = _chuan_hoa_df_chuoi(df_dv, _DV_TEXT_COLS)
    df_kl_clean = _chuan_hoa_df_chuoi(df_kl, _KL_TEXT_COLS)

    active_manv = _lay_ma_nv_nguoi_dung(current_manv, current_user, df_cb_gv=df_cb_gv)
    my_ten_nv = _lay_ten_can_bo(active_manv or current_user or current_manv, df_cb_gv=df_cb_gv, nv_labels=nv_labels)
    role_u = str(current_role or "").strip().upper()
    is_giam_doc = (
        role_u in {"GD", "GĐ", "GIÁM ĐỐC", "GIAM DOC"}
        or (active_manv in set(_goi_y_nhom_canbo_theo_capbac(df_cb_gv, ["GIÁM ĐỐC", "GIAM DOC", "GĐ", "GD"])))
    )
    xem_tat_ca_admin = False
    if role_u == "ADMIN" or is_giam_doc:
        xem_tat_ca_admin = st.checkbox(
            "Xem toàn bộ đầu việc (mặc định lọc theo Mã NV)",
            value=bool(is_giam_doc),
            key="gv_admin_view_all_v2",
        )

    df_dv_visible = df_dv_clean.copy()
    df_dv_visible["_VAI_TRO_CUA_TOI"] = df_dv_visible.apply(
        lambda r: ", ".join(
            _xac_dinh_vai_tro_tren_dau_viec(
                r, active_manv, current_role=current_role, df_cb_gv=df_cb_gv, df_phonghub=df_phonghub
            )
        ),
        axis=1,
    )

    if not xem_tat_ca_admin:
        mask_vis = df_dv_visible.apply(
            lambda r: _co_quyen_xem_dau_viec(
                r, active_manv, current_role=current_role, df_cb_gv=df_cb_gv, df_phonghub=df_phonghub
            ),
            axis=1,
        )
        df_dv_visible = df_dv_visible[mask_vis].copy()

    if df_dv_visible.empty:
        hien_thi_user = my_ten_nv or active_manv or current_user or current_manv or "—"
        st.warning(
            f"Cán bộ **{hien_thi_user}** (Mã NV: `{active_manv or '—'}`) hiện không có bản ghi Chủ trì thực hiện / "
            "Nhiệm vụ Phê duyệt / Theo dõi / Phối hợp nào trên `DauViec`."
        )
        return

    f_col1, f_col2, f_col3, f_col4 = st.columns([1.1, 1.1, 1.1, 1.2])
    loc_vai_tro = f_col1.selectbox(
        "Lọc theo vai trò của tôi:",
        ["Tất cả vai trò", "Chủ trì thực hiện", "Nhiệm vụ Phê duyệt", "Theo dõi", "Phối hợp"],
        key="gv_filter_role_mine_v2",
    )
    nhom_loc = f_col2.selectbox(
        "Lọc theo trạng thái:",
        [
            "Tất cả trạng thái", "Chờ phê duyệt giao việc", "Đã giao / Đang xử lý",
            "Chờ phê duyệt kết quả", "Hoàn thành kết quả", "Trả lại chỉnh sửa", "Đã hủy",
        ],
        key="gv_filter_status_group_v2",
    )
    loc_phong = f_col3.selectbox(
        "Lọc theo Phòng / HUB:",
        options=["Tất cả"] + sorted([p for p in df_dv_visible["PhongNhan"].tolist() if p]),
        key="gv_filter_phong_v2",
    )
    kw_dv = f_col4.text_input(
        "🔍 Tìm mã / tên đầu việc / chủ trì:",
        value="",
        placeholder="Nhập từ khóa...",
        key="gv_filter_kw_v2",
    ).strip().lower()

    df_filtered = df_dv_visible.copy()
    if loc_vai_tro != "Tất cả vai trò":
        df_filtered = df_filtered[df_filtered["_VAI_TRO_CUA_TOI"].astype(str).str.contains(loc_vai_tro, case=False, na=False)]
    if nhom_loc == "Chờ phê duyệt giao việc":
        df_filtered = df_filtered[df_filtered["TrangThaiViec"] == "Chờ phê duyệt giao việc"]
    elif nhom_loc == "Đã giao / Đang xử lý":
        df_filtered = df_filtered[df_filtered["TrangThaiViec"].isin(["Đã giao (Chờ thực hiện)", "Đang xử lý"])]
    elif nhom_loc == "Chờ phê duyệt kết quả":
        df_filtered = df_filtered[df_filtered["TrangThaiViec"] == "Chờ phê duyệt kết quả"]
    elif nhom_loc == "Hoàn thành kết quả":
        df_filtered = df_filtered[df_filtered["TrangThaiViec"] == "Hoàn thành"]
    elif nhom_loc == "Trả lại chỉnh sửa":
        df_filtered = df_filtered[df_filtered["TrangThaiViec"].isin(["Trả lại chỉnh sửa giao việc", "Trả lại kết quả"])]
    elif nhom_loc == "Đã hủy":
        df_filtered = df_filtered[(df_filtered["TrangThaiViec"] == "Đã hủy") | (df_filtered["TrangThaiHuy"] == "Có")]
    if loc_phong != "Tất cả":
        df_filtered = df_filtered[df_filtered["PhongNhan"] == loc_phong]
    if kw_dv:
        mask_kw = (
            df_filtered["MaDauViecHeThong"].astype(str).str.lower().str.contains(kw_dv, na=False)
            | df_filtered["TieuDeViec"].astype(str).str.lower().str.contains(kw_dv, na=False)
            | df_filtered["MaNV_ChuTri"].astype(str).str.lower().str.contains(kw_dv, na=False)
            | df_filtered["MaNV_ChuTri"].apply(lambda v: _ma_sang_ten_hien_thi(v, df_cb_gv=df_cb_gv, nv_labels=nv_labels).lower()).str.contains(kw_dv, na=False)
        )
        df_filtered = df_filtered[mask_kw]
    if df_filtered.empty:
        st.info("Không có đầu việc nào khớp với bộ lọc hiện tại.")
        return

    df_tbl = df_filtered[[
        c for c in [
            "_VAI_TRO_CUA_TOI", "MaDauViecHeThong", "MaKetLuan", "TieuDeViec", "PhongNhan",
            "MaNV_ChuTri", "CapDoDinhGia", "ĐieminhGia", "DiemDinhGia", "HanGoc", "HanHoanThanh", "SoLanGiaHan",
            "NguoiDuyetHienTai", "TrangThaiViec", "TrangThaiHuy",
        ] if c in df_filtered.columns
    ]].copy()
    for col_nv_disp in ["MaNV_ChuTri", "DS_PhoiHop", "DS_TheoDoi", "NguoiDuyetHienTai", "NguoiDuyetGiaoViec", "NguoiDuyetKetQua"]:
        if col_nv_disp in df_tbl.columns:
            df_tbl[col_nv_disp] = df_tbl[col_nv_disp].apply(lambda v: _ma_sang_ten_hien_thi(v, df_cb_gv=df_cb_gv, nv_labels=nv_labels))
    df_tbl = df_tbl.rename(columns={"_VAI_TRO_CUA_TOI": "VaiTroCuaToi"})
    st.dataframe(df_tbl, use_container_width=True, hide_index=True)

    ma_list = df_filtered["MaDauViecHeThong"].astype(str).tolist()
    if st.session_state.get("gv_detail_ma_v2") not in ma_list:
        st.session_state["gv_detail_ma_v2"] = ma_list[0]
    ma_chon = st.selectbox("Chọn mã đầu việc để Xem chi tiết / Xử lý / Phê duyệt:", options=ma_list, key="gv_detail_ma_v2")
    row_v = df_filtered[df_filtered["MaDauViecHeThong"].astype(str) == ma_chon].iloc[0]
    safe_ma = re.sub(r"[^A-Za-z0-9_-]", "_", str(ma_chon))
    trang_thai_cur = str(row_v.get("TrangThaiViec", "") or "")
    vai_tro_cur = str(row_v.get("_VAI_TRO_CUA_TOI", "") or "Theo dõi")
    step_idx_cur, nguoi_duyet_hien_tai_ma, chuoi_steps_resolved = _xac_dinh_nguoi_duyet_buoc_hien_tai(
        row_v, df_cb_gv=df_cb_gv, df_phonghub=df_phonghub
    )
    co_quyen_duyet_nc = _co_quyen_phe_duyet_hien_tai(
        row_v, active_manv, current_role=current_role, df_cb_gv=df_cb_gv, df_phonghub=df_phonghub
    )
    actor_id = active_manv or _norm_manv_id(current_manv) or "System"

    with st.container(border=True):
        st.markdown(f"### 📌 Xem giao việc: {row_v.get('TieuDeViec', '')} (`{ma_chon}`)")
        st.write(f"**Trạng thái:** `{trang_thai_cur}` | **Chủ trì:** `{_ma_sang_ten_hien_thi(row_v.get('MaNV_ChuTri', ''), df_cb_gv=df_cb_gv, nv_labels=nv_labels)}` | **Người duyệt hiện tại:** `{_lay_ten_can_bo(nguoi_duyet_hien_tai_ma, df_cb_gv=df_cb_gv, nv_labels=nv_labels) or '—'}`")
        if row_v.get("NoiDungXuLy"):
            st.info(row_v.get("NoiDungXuLy"))
        _hien_thi_va_doc_file_dinh_kem(row_v.get("FileDinhKemKetQua", ""), prefix_key=f"view_{safe_ma}")

    if trang_thai_cur == "Chờ phê duyệt giao việc" and co_quyen_duyet_nc:
        b1, b2 = st.columns(2)
        if b1.button("✅ Duyệt giao việc", type="primary", use_container_width=True, key=f"gv_app_gv_{safe_ma}"):
            now_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
            mask = df_dv_clean["MaDauViecHeThong"].astype(str) == ma_chon
            df_dv_clean.loc[mask, "TrangThaiViec"] = "Đã giao (Chờ thực hiện)"
            df_dv_clean.loc[mask, "NguoiDuyetHienTai"] = ""
            df_dv_clean.loc[mask, "NguoiDuyetGiaoViec"] = actor_id
            df_dv_clean.loc[mask, "ThoiGianDuyetGiaoViec"] = now_str
            _save_luu_giaoviec(p_luu, df_kl_clean, df_dv_clean)
            st.rerun()
        if b2.button("↩️ Trả lại chỉnh sửa giao việc", use_container_width=True, key=f"gv_rej_gv_{safe_ma}"):
            mask = df_dv_clean["MaDauViecHeThong"].astype(str) == ma_chon
            df_dv_clean.loc[mask, "TrangThaiViec"] = "Trả lại chỉnh sửa giao việc"
            df_dv_clean.loc[mask, "NguoiDuyetHienTai"] = _strip_dot_zero_text(row_v.get("MaNV_ChuTri", ""))
            _save_luu_giaoviec(p_luu, df_kl_clean, df_dv_clean)
            st.rerun()


# ==============================================================================
# === KHỐI 5: DASHBOARD ĐIỀU HÀNH & BÁO CÁO KẾT LUẬN - GIAO VIỆC ===========
# ==============================================================================
def _phan_tich_han_canh_bao(han_str, ngay_tao_str="", trang_thai="", ref_dt=None):
    if str(trang_thai or "").strip() in ("Hoàn thành", "Đã hủy"):
        return str(trang_thai or "").strip(), None, None

    now_dt = ref_dt or datetime.now()
    raw_h = str(han_str or "").strip()
    if not raw_h:
        return "🟢 Bình thường", None, None

    han_dt = None
    fmts = [
        "%Y-%m-%d %H:%M:%S", "%Y-%m-%d %H:%M", "%d/%m/%Y %H:%M:%S",
        "%d/%m/%Y %H:%M", "%d-%m-%Y %H:%M", "%Y-%m-%d", "%d/%m/%Y", "%d-%m-%Y",
    ]
    for fmt in fmts:
        try:
            parsed = datetime.strptime(raw_h, fmt)
            if fmt in ("%Y-%m-%d", "%d/%m/%Y", "%d-%m-%Y"):
                parsed = parsed.replace(hour=17, minute=0, second=0)
            han_dt = parsed
            break
        except ValueError:
            continue

    if han_dt is None:
        m_rel = re.search(r"T\s*\+\s*(\d+)(?:\s+(\d{1,2}):(\d{2}))?", raw_h, re.IGNORECASE)
        if m_rel and str(ngay_tao_str or "").strip():
            base_dt = None
            for b_fmt in ("%Y-%m-%d %H:%M:%S", "%Y-%m-%d", "%d/%m/%Y %H:%M:%S", "%d/%m/%Y"):
                try:
                    base_dt = datetime.strptime(str(ngay_tao_str).strip()[:19], b_fmt)
                    break
                except ValueError:
                    continue
            if base_dt:
                days_add = int(m_rel.group(1))
                hh = int(m_rel.group(2)) if m_rel.group(2) else 17
                mm = int(m_rel.group(3)) if m_rel.group(3) else 0
                han_dt = (base_dt + pd.Timedelta(days=days_add)).replace(hour=hh, minute=mm, second=0)

    if han_dt is None:
        return "🟢 Bình thường", None, None

    diff_days = (han_dt - now_dt).total_seconds() / 86400.0
    so_ngay_round = round(diff_days, 1)
    if diff_days < 0:
        return "🟥 Đỏ đậm (Quá hạn)", so_ngay_round, han_dt
    if diff_days <= 1.0:
        return "🔴 Đỏ vừa (Còn 1 ngày)", so_ngay_round, han_dt
    if diff_days <= 3.0:
        return "🟡 Vàng (Còn 3 ngày)", so_ngay_round, han_dt
    return "🟢 Bình thường", so_ngay_round, han_dt


def _parse_dt_safe(raw_val):
    s = str(raw_val or "").strip()
    if not s or s.lower() in ("nan", "none", "nat", "-"):
        return None
    for fmt in ("%Y-%m-%d %H:%M:%S", "%Y-%m-%d %H:%M", "%d/%m/%Y %H:%M:%S", "%d/%m/%Y %H:%M", "%Y-%m-%d", "%d/%m/%Y"):
        try:
            return datetime.strptime(s[:19], fmt)
        except ValueError:
            continue
    return None


def _style_canh_bao_row(row):
    muc = str(row.get("CanhBaoHan", "") or "")
    has_quahan = int(row.get("DoDam_QuaHan", 0) or 0) > 0
    has_do1n = int(row.get("DoVua_Con1Ngay", 0) or 0) > 0
    has_vang3n = int(row.get("Vang_Con3Ngay", 0) or 0) > 0

    if "Đỏ đậm" in muc or has_quahan:
        bg, fg = "#7F1D1D", "#FFFFFF"
    elif "Đỏ vừa" in muc or has_do1n:
        bg, fg = "#FEE2E2", "#991B1B"
    elif "Vàng" in muc or has_vang3n:
        bg, fg = "#FEF3C7", "#92400E"
    else:
        bg, fg = "", ""

    return [
        f"background-color: {bg}; color: {fg}; font-weight: 600;"
        if (bg and col in ("CanhBaoHan", "SoNgayConLai", "DoDam_QuaHan", "DoVua_Con1Ngay", "Vang_Con3Ngay"))
        else ""
        for col in row.index
    ]


def _tong_hop_bao_cao_2_tang(df_bc, phong_labels, df_cb_gv, nv_labels):
    cols_t1 = [
        "TT", "PhongNhan", "Phòng / HUB", "ChoDuyetGiaoViec", "DangXuLy", "ChoDuyetHoanThanh",
        "HoanThanh", "DaHuy", "TongDauViec", "Cap1", "Cap2", "CongViec_TT",
        "TongDiemDinhGia", "TyLeHoanThanh_%", "DoDam_QuaHan", "DoVua_Con1Ngay", "Vang_Con3Ngay",
    ]
    cols_t2 = [
        "TT", "PhongNhan", "Phòng / HUB", "MaNV_ChuTri", "Cán bộ chủ trì",
        "ChoDuyetGiaoViec", "DangXuLy", "ChoDuyetHoanThanh", "HoanThanh", "DaHuy",
        "TongDauViec", "Cap1", "Cap2", "CongViec_TT",
        "TongDiemDinhGia", "TyLeHoanThanh_%", "DoDam_QuaHan", "DoVua_Con1Ngay", "Vang_Con3Ngay",
    ]
    if df_bc is None or df_bc.empty:
        return pd.DataFrame(columns=cols_t1), pd.DataFrame(columns=cols_t2)

    w = df_bc.copy()
    w["_TT_BC"] = w["PhongNhan"].apply(lambda x: _suy_ra_tt_tu_phong(x, df_cb_gv=df_cb_gv))
    w["_MA_PHONG_BC"] = w["PhongNhan"].apply(lambda x: _strip_dot_zero_text(x) or "CHUA_RO")
    w["_TEN_PHONG_BC"] = w["_MA_PHONG_BC"].apply(
        lambda p: "Chưa rõ phòng/HUB" if p == "CHUA_RO" else ((phong_labels or {}).get(p, p) or p)
    )
    w["_MA_CB_BC"] = w["MaNV_ChuTri"].apply(lambda x: _norm_manv_id(x) or "CHUA_GAN")
    w["_TEN_CB_BC"] = w["_MA_CB_BC"].apply(
        lambda m: "Chưa gán chủ trì" if m == "CHUA_GAN" else (_lay_ten_can_bo(m, df_cb_gv=df_cb_gv, nv_labels=nv_labels) or m)
    )
    w["_CAP_LOAI"] = w.apply(_phan_loai_cap_cong_viec, axis=1)
    w["_IS_C1"] = (w["_CAP_LOAI"] == "Cấp 1").astype(int)
    w["_IS_C2"] = (w["_CAP_LOAI"] == "Cấp 2").astype(int)
    w["_IS_TT"] = (w["_CAP_LOAI"] == "Công việc TT").astype(int)

    w["_IS_CHO_GV"] = (w["TrangThaiViec"] == "Chờ phê duyệt giao việc").astype(int)
    w["_IS_DANG_XL"] = w["TrangThaiViec"].isin(["Đã giao (Chờ thực hiện)", "Đang xử lý", "Trả lại kết quả", "Trả lại chỉnh sửa giao việc"]).astype(int)
    w["_IS_CHO_HT"] = (w["TrangThaiViec"] == "Chờ phê duyệt kết quả").astype(int)
    w["_IS_HOAN_THANH"] = (w["TrangThaiViec"] == "Hoàn thành").astype(int)
    w["_IS_HUY"] = ((w["TrangThaiViec"] == "Đã hủy") | (w["TrangThaiHuy"] == "Có")).astype(int)
    w["_DIEM_DG"] = w.apply(
        lambda r: int(
            _to_int_or_none(r.get("ĐieminhGia"))
            if _to_int_or_none(r.get("ĐieminhGia")) is not None
            else (_to_int_or_none(r.get("DiemDinhGia")) or 0)
        ),
        axis=1,
    )
    w["_IS_DO_DAM"] = w["_CANH_BAO"].astype(str).str.contains("Đỏ đậm", na=False).astype(int)
    w["_IS_DO_VUA"] = w["_CANH_BAO"].astype(str).str.contains("Đỏ vừa", na=False).astype(int)
    w["_IS_VANG"] = w["_CANH_BAO"].astype(str).str.contains("Vàng", na=False).astype(int)

    rows_t1 = []
    for (tt_v, ma_p, ten_p), grp in w.groupby(["_TT_BC", "_MA_PHONG_BC", "_TEN_PHONG_BC"], dropna=False):
        tong_dv = int(len(grp))
        ht_dv = int(grp["_IS_HOAN_THANH"].sum())
        rows_t1.append({
            "TT": tt_v,
            "PhongNhan": ma_p,
            "Phòng / HUB": ten_p,
            "ChoDuyetGiaoViec": int(grp["_IS_CHO_GV"].sum()),
            "DangXuLy": int(grp["_IS_DANG_XL"].sum()),
            "ChoDuyetHoanThanh": int(grp["_IS_CHO_HT"].sum()),
            "HoanThanh": ht_dv,
            "DaHuy": int(grp["_IS_HUY"].sum()),
            "TongDauViec": tong_dv,
            "Cap1": int(grp["_IS_C1"].sum()),
            "Cap2": int(grp["_IS_C2"].sum()),
            "CongViec_TT": int(grp["_IS_TT"].sum()),
            "TongDiemDinhGia": int(grp["_DIEM_DG"].sum()),
            "TyLeHoanThanh_%": round((ht_dv / tong_dv) * 100.0, 1) if tong_dv > 0 else 0.0,
            "DoDam_QuaHan": int(grp["_IS_DO_DAM"].sum()),
            "DoVua_Con1Ngay": int(grp["_IS_DO_VUA"].sum()),
            "Vang_Con3Ngay": int(grp["_IS_VANG"].sum()),
        })
    df_t1 = pd.DataFrame(rows_t1, columns=cols_t1)
    if not df_t1.empty:
        df_t1 = df_t1.sort_values(by=["TT", "DoDam_QuaHan", "TongDauViec", "Phòng / HUB"], ascending=[True, False, False, True]).reset_index(drop=True)

    rows_t2 = []
    for (tt_v, ma_p, ten_p, ma_cb, ten_cb), grp in w.groupby(["_TT_BC", "_MA_PHONG_BC", "_TEN_PHONG_BC", "_MA_CB_BC", "_TEN_CB_BC"], dropna=False):
        tong_dv = int(len(grp))
        ht_dv = int(grp["_IS_HOAN_THANH"].sum())
        rows_t2.append({
            "TT": tt_v,
            "PhongNhan": ma_p,
            "Phòng / HUB": ten_p,
            "MaNV_ChuTri": ma_cb,
            "Cán bộ chủ trì": ten_cb,
            "ChoDuyetGiaoViec": int(grp["_IS_CHO_GV"].sum()),
            "DangXuLy": int(grp["_IS_DANG_XL"].sum()),
            "ChoDuyetHoanThanh": int(grp["_IS_CHO_HT"].sum()),
            "HoanThanh": ht_dv,
            "DaHuy": int(grp["_IS_HUY"].sum()),
            "TongDauViec": tong_dv,
            "Cap1": int(grp["_IS_C1"].sum()),
            "Cap2": int(grp["_IS_C2"].sum()),
            "CongViec_TT": int(grp["_IS_TT"].sum()),
            "TongDiemDinhGia": int(grp["_DIEM_DG"].sum()),
            "TyLeHoanThanh_%": round((ht_dv / tong_dv) * 100.0, 1) if tong_dv > 0 else 0.0,
            "DoDam_QuaHan": int(grp["_IS_DO_DAM"].sum()),
            "DoVua_Con1Ngay": int(grp["_IS_DO_VUA"].sum()),
            "Vang_Con3Ngay": int(grp["_IS_VANG"].sum()),
        })
    df_t2 = pd.DataFrame(rows_t2, columns=cols_t2)
    if not df_t2.empty:
        df_t2 = df_t2.sort_values(by=["TT", "Phòng / HUB", "DoDam_QuaHan", "TongDauViec", "Cán bộ chủ trì"], ascending=[True, True, False, False, True]).reset_index(drop=True)

    return df_t1, df_t2


def _tong_hop_bao_cao_cap_tt_phong(df_bc, phong_labels, df_cb_gv):
    cols = [
        "TT", "PhongNhan", "Phòng / HUB",
        "Cap1_Tong", "Cap1_HoanThanh",
        "Cap2_Tong", "Cap2_HoanThanh",
        "CongViec_TT_Tong", "CongViec_TT_HoanThanh",
        "TongDauViec", "TongDiemDinhGia",
    ]
    if df_bc is None or df_bc.empty:
        return pd.DataFrame(columns=cols)
    w = df_bc.copy()
    w["_TT_BC"] = w["PhongNhan"].apply(lambda x: _suy_ra_tt_tu_phong(x, df_cb_gv=df_cb_gv))
    w["_MA_PHONG_BC"] = w["PhongNhan"].apply(lambda x: _strip_dot_zero_text(x) or "CHUA_RO")
    w["_TEN_PHONG_BC"] = w["_MA_PHONG_BC"].apply(
        lambda p: "Chưa rõ phòng/HUB" if p == "CHUA_RO" else ((phong_labels or {}).get(p, p) or p)
    )
    w["_CAP_LOAI"] = w.apply(_phan_loai_cap_cong_viec, axis=1)
    w["_IS_HT"] = (w["TrangThaiViec"] == "Hoàn thành").astype(int)
    w["_DIEM_DG"] = w.apply(
        lambda r: int(
            _to_int_or_none(r.get("ĐieminhGia"))
            if _to_int_or_none(r.get("ĐieminhGia")) is not None
            else (_to_int_or_none(r.get("DiemDinhGia")) or 0)
        ),
        axis=1,
    )
    rows = []
    for (tt_v, ma_p, ten_p), grp in w.groupby(["_TT_BC", "_MA_PHONG_BC", "_TEN_PHONG_BC"], dropna=False):
        c1 = grp[grp["_CAP_LOAI"] == "Cấp 1"]
        c2 = grp[grp["_CAP_LOAI"] == "Cấp 2"]
        ctt = grp[grp["_CAP_LOAI"] == "Công việc TT"]
        rows.append({
            "TT": tt_v,
            "PhongNhan": ma_p,
            "Phòng / HUB": ten_p,
            "Cap1_Tong": int(len(c1)),
            "Cap1_HoanThanh": int(c1["_IS_HT"].sum()),
            "Cap2_Tong": int(len(c2)),
            "Cap2_HoanThanh": int(c2["_IS_HT"].sum()),
            "CongViec_TT_Tong": int(len(ctt)),
            "CongViec_TT_HoanThanh": int(ctt["_IS_HT"].sum()),
            "TongDauViec": int(len(grp)),
            "TongDiemDinhGia": int(grp["_DIEM_DG"].sum()),
        })
    return pd.DataFrame(rows, columns=cols).sort_values(by=["TT", "TongDauViec", "Phòng / HUB"], ascending=[True, False, True]).reset_index(drop=True)


def _render_dashboard_va_bao_cao(df_kl, df_dv, phong_labels, df_cb_gv, nv_labels):
    st.markdown("### 📊 Dashboard điều hành & Báo cáo Kết luận — Giao việc")
    st.caption(
        "Cảnh báo hạn tự động: 🟥 **Đỏ đậm** (Quá hạn) | 🔴 **Đỏ vừa** (Còn ≤ 1 ngày) | 🟡 **Vàng** (Còn ≤ 3 ngày) | 🟢 **Bình thường**."
    )

    df_dv_clean = _chuan_hoa_df_chuoi(df_dv, _DV_TEXT_COLS)
    df_kl_clean = _chuan_hoa_df_chuoi(df_kl, _KL_TEXT_COLS)

    if df_dv_clean.empty:
        st.info("Chưa có dữ liệu đầu việc để tổng hợp báo cáo.")
        return

    now_dt = datetime.now()
    parsed_cb = df_dv_clean.apply(
        lambda r: _phan_tich_han_canh_bao(
            r.get("HanHoanThanh", ""), r.get("NgayTao", ""), r.get("TrangThaiViec", ""), ref_dt=now_dt
        ),
        axis=1,
    )
    df_work = df_dv_clean.copy()
    df_work["_CANH_BAO"] = [x[0] for x in parsed_cb]
    df_work["_SO_NGAY_CON_LAI"] = [x[1] for x in parsed_cb]
    df_work["_CAP_LOAI"] = df_work.apply(_phan_loai_cap_cong_viec, axis=1)
    df_work["_TT_BC"] = df_work["PhongNhan"].apply(lambda x: _suy_ra_tt_tu_phong(x, df_cb_gv=df_cb_gv))
    df_work["_DT_GIAO"] = df_work["NgayTao"].apply(_parse_dt_safe)
    df_work["_DT_DUYET_HT"] = df_work["ThoiGianDuyetKetQua"].apply(_parse_dt_safe)
    df_work["_DIEM_DG_NUM"] = df_work.apply(
        lambda r: int(
            _to_int_or_none(r.get("ĐieminhGia"))
            if _to_int_or_none(r.get("ĐieminhGia")) is not None
            else (_to_int_or_none(r.get("DiemDinhGia")) or 0)
        ),
        axis=1,
    )

    # Bộ lọc cơ bản
    fc1, fc2, fc3, fc4, fc5 = st.columns([1.0, 1.1, 1.2, 1.2, 1.1])
    tt_opts = ["Tất cả TT"] + sorted([t for t in df_work["_TT_BC"].unique().tolist() if str(t).strip()])
    chon_tt_bc = fc1.selectbox("Lọc theo TT:", tt_opts, key="gv_bc_filter_tt")

    kl_filter_opts = ["Tất cả kết luận", "(Không gắn kết luận)"] + sorted([m for m in df_work["MaKetLuan"].tolist() if str(m).strip()])
    chon_kl_bc = fc2.selectbox("Lọc theo Kết luận:", kl_filter_opts, key="gv_bc_filter_kl")

    phong_bc_opts = ["Tất cả"] + sorted([p for p in df_work["PhongNhan"].tolist() if str(p).strip()])
    chon_phong_bc = fc3.selectbox("Lọc theo Phòng / HUB:", phong_bc_opts, key="gv_bc_filter_phong")

    cb_bc_map = {"Tất cả": "Tất cả"}
    for m_raw in sorted([m for m in df_work["MaNV_ChuTri"].tolist() if str(m).strip()]):
        m_id = _norm_manv_id(m_raw) or m_raw
        cb_bc_map[m_id] = f"{m_id} — {_lay_ten_can_bo(m_id, df_cb_gv=df_cb_gv, nv_labels=nv_labels)}"
    chon_cb_bc = fc4.selectbox(
        "Lọc theo Nhân viên chủ trì:",
        options=list(cb_bc_map.keys()),
        format_func=lambda k: cb_bc_map.get(k, k),
        key="gv_bc_filter_cb",
    )

    chon_canh_bao = fc5.selectbox(
        "Mức cảnh báo hạn:",
        ["Tất cả mức", "🟥 Đỏ đậm (Quá hạn)", "🔴 Đỏ vừa (Còn 1 ngày)", "🟡 Vàng (Còn 3 ngày)", "🟢 Bình thường"],
        key="gv_bc_filter_cb_han",
    )

    # Bộ lọc thời gian cho Tầng 3 (Yêu cầu 2)
    st.markdown("**🗓️ Bộ lọc ngày (áp dụng cho Tầng 3 & báo cáo chi tiết):**")
    dc1, dc2, dc3, dc4 = st.columns(4)
    bat_loc_ngay_giao = dc1.checkbox("Lọc Từ ngày – Đến ngày giao việc", value=False, key="gv_bc_chk_ngay_giao")
    ngay_giao_tu = dc1.date_input("Giao việc từ ngày", value=date.today().replace(day=1), key="gv_bc_giao_tu", disabled=not bat_loc_ngay_giao)
    ngay_giao_den = dc2.date_input("Giao việc đến ngày", value=date.today(), key="gv_bc_giao_den", disabled=not bat_loc_ngay_giao)

    bat_loc_ngay_ht = dc3.checkbox("Lọc Từ ngày – Đến ngày phê duyệt HT", value=False, key="gv_bc_chk_ngay_ht")
    ngay_ht_tu = dc3.date_input("Phê duyệt HT từ ngày", value=date.today().replace(day=1), key="gv_bc_ht_tu", disabled=not bat_loc_ngay_ht)
    ngay_ht_den = dc4.date_input("Phê duyệt HT đến ngày", value=date.today(), key="gv_bc_ht_den", disabled=not bat_loc_ngay_ht)

    bat_loc_chu_ky = st.checkbox("Lọc theo khoảng Từ ngày giao việc đến ngày phê duyệt hoàn thành", value=False, key="gv_bc_chk_chuky")
    ck1, ck2 = st.columns(2)
    ck_tu = ck1.date_input("Khoảng chu kỳ từ ngày", value=date.today().replace(day=1), key="gv_bc_ck_tu", disabled=not bat_loc_chu_ky)
    ck_den = ck2.date_input("Khoảng chu kỳ đến ngày", value=date.today(), key="gv_bc_ck_den", disabled=not bat_loc_chu_ky)

    df_bc = df_work.copy()
    if chon_tt_bc != "Tất cả TT":
        df_bc = df_bc[df_bc["_TT_BC"] == chon_tt_bc]
    if chon_kl_bc == "(Không gắn kết luận)":
        df_bc = df_bc[df_bc["MaKetLuan"].astype(str).str.strip() == ""]
    elif chon_kl_bc != "Tất cả kết luận":
        df_bc = df_bc[df_bc["MaKetLuan"].astype(str).str.strip() == chon_kl_bc]
    if chon_phong_bc != "Tất cả":
        df_bc = df_bc[df_bc["PhongNhan"].astype(str).str.strip() == chon_phong_bc]
    if chon_cb_bc != "Tất cả":
        df_bc = df_bc[df_bc["MaNV_ChuTri"].apply(lambda x: _norm_manv_id(x) or _strip_dot_zero_text(x)) == chon_cb_bc]
    if chon_canh_bao != "Tất cả mức":
        df_bc = df_bc[df_bc["_CANH_BAO"] == chon_canh_bao]

    # Áp dụng lọc ngày cho Tầng 3
    df_t3 = df_bc.copy()
    if bat_loc_ngay_giao:
        dt_g_tu = datetime.combine(ngay_giao_tu, time.min)
        dt_g_den = datetime.combine(ngay_giao_den, time.max)
        df_t3 = df_t3[df_t3["_DT_GIAO"].apply(lambda d: d is not None and dt_g_tu <= d <= dt_g_den)]
    if bat_loc_ngay_ht:
        dt_h_tu = datetime.combine(ngay_ht_tu, time.min)
        dt_h_den = datetime.combine(ngay_ht_den, time.max)
        df_t3 = df_t3[df_t3["_DT_DUYET_HT"].apply(lambda d: d is not None and dt_h_tu <= d <= dt_h_den)]
    if bat_loc_chu_ky:
        dt_ck_tu = datetime.combine(ck_tu, time.min)
        dt_ck_den = datetime.combine(ck_den, time.max)
        df_t3 = df_t3[
            df_t3.apply(
                lambda r: (r["_DT_GIAO"] is not None and r["_DT_DUYET_HT"] is not None and r["_DT_GIAO"] >= dt_ck_tu and r["_DT_DUYET_HT"] <= dt_ck_den),
                axis=1,
            )
        ]

    tong_kl = int(len(df_kl_clean)) if df_kl_clean is not None else 0
    tong_dv = int(len(df_bc))
    cho_gv = int((df_bc["TrangThaiViec"] == "Chờ phê duyệt giao việc").sum())
    dang_xl = int(df_bc["TrangThaiViec"].isin(["Đã giao (Chờ thực hiện)", "Đang xử lý", "Trả lại kết quả", "Trả lại chỉnh sửa giao việc"]).sum())
    cho_ht = int((df_bc["TrangThaiViec"] == "Chờ phê duyệt kết quả").sum())
    hoan_thanh = int((df_bc["TrangThaiViec"] == "Hoàn thành").sum())
    da_huy = int(((df_bc["TrangThaiViec"] == "Đã hủy") | (df_bc["TrangThaiHuy"] == "Có")).sum())
    tong_diem_dg = int(df_bc["_DIEM_DG_NUM"].sum()) if tong_dv > 0 else 0
    ty_le_ht = round((hoan_thanh / tong_dv) * 100.0, 1) if tong_dv > 0 else 0.0

    cnt_do_dam = int(df_bc["_CANH_BAO"].str.contains("Đỏ đậm", na=False).sum())
    cnt_do_vua = int(df_bc["_CANH_BAO"].str.contains("Đỏ vừa", na=False).sum())
    cnt_vang = int(df_bc["_CANH_BAO"].str.contains("Vàng", na=False).sum())

    k1, k2, k3, k4, k5, k6 = st.columns(6)
    k1.metric("Số Kết luận", tong_kl)
    k2.metric("Tổng đầu việc", tong_dv)
    k3.metric("Chờ duyệt GV", cho_gv)
    k4.metric("Đang xử lý", dang_xl)
    k5.metric("Chờ duyệt HT", cho_ht)
    k6.metric("Hoàn thành", f"{hoan_thanh} ({ty_le_ht}%)")

    c_m1, c_m2, c_m3, c_m4 = st.columns(4)
    c_m1.metric("🟥 Đỏ đậm (Quá hạn)", cnt_do_dam)
    c_m2.metric("🔴 Đỏ vừa (Còn 1 ngày)", cnt_do_vua)
    c_m3.metric("🟡 Vàng (Còn 3 ngày)", cnt_vang)
    c_m4.metric("Tổng điểm định giá & Đã hủy", f"{tong_diem_dg} đ | Hủy: {da_huy}")

    st.markdown("---")
    df_t1, df_t2 = _tong_hop_bao_cao_2_tang(df_bc, phong_labels=phong_labels, df_cb_gv=df_cb_gv, nv_labels=nv_labels)
    df_cap_tt_phong = _tong_hop_bao_cao_cap_tt_phong(df_bc, phong_labels=phong_labels, df_cb_gv=df_cb_gv)

    st.markdown("#### Tầng 1: Báo cáo tổng hợp theo TT & Phòng / HUB")
    if not df_t1.empty:
        st.dataframe(df_t1.style.apply(_style_canh_bao_row, axis=1), use_container_width=True, hide_index=True)
    else:
        st.info("Không có dữ liệu tổng hợp theo Phòng / HUB cho bộ lọc hiện tại.")

    st.markdown("#### Tầng 2: Báo cáo chi tiết theo Cán bộ chủ trì (trong từng TT & Phòng / HUB)")
    if not df_t2.empty:
        st.dataframe(df_t2.style.apply(_style_canh_bao_row, axis=1), use_container_width=True, hide_index=True)
    else:
        st.info("Không có dữ liệu chi tiết theo Cán bộ chủ trì cho bộ lọc hiện tại.")

    # Yêu cầu 3: Báo cáo Cấp 1 / Cấp 2 / Công việc TT theo TT & Phòng
    st.markdown("#### 📌 Báo cáo đầu việc Cấp 1 / Cấp 2 / Công việc TT (lọc theo TT & Phòng)")
    cap_tab_filter = st.selectbox(
        "Xem nhanh nhóm đầu việc:",
        ["Tất cả (Cấp 1 + Cấp 2 + Công việc TT)", "Cấp 1", "Cấp 2", "Công việc TT"],
        key="gv_bc_cap_filter",
    )
    if not df_cap_tt_phong.empty:
        st.dataframe(df_cap_tt_phong, use_container_width=True, hide_index=True)
    df_cap_rows = df_bc if cap_tab_filter.startswith("Tất cả") else df_bc[df_bc["_CAP_LOAI"] == cap_tab_filter]
    if not df_cap_rows.empty:
        st.dataframe(
            df_cap_rows[[
                "MaDauViecHeThong", "_TT_BC", "PhongNhan", "_CAP_LOAI", "TieuDeViec", "MaNV_ChuTri", "TrangThaiViec", "NgayTao", "ThoiGianDuyetKetQua"
            ]].rename(columns={"_TT_BC": "TT", "_CAP_LOAI": "PhanLoaiCap"}),
            use_container_width=True,
            hide_index=True,
        )

    # Yêu cầu 2 & 3: Tầng 3
    st.markdown("#### Tầng 3: Chi tiết từng đầu việc, Chu kỳ xử lý & Cảnh báo hạn")
    if not df_t3.empty:
        df_detail_show = pd.DataFrame({
            "CanhBaoHan": df_t3["_CANH_BAO"],
            "SoNgayConLai": df_t3["_SO_NGAY_CON_LAI"],
            "TT": df_t3["_TT_BC"],
            "PhanLoaiCap": df_t3["_CAP_LOAI"],
            "MaDauViecHeThong": df_t3["MaDauViecHeThong"],
            "MaKetLuan": df_t3["MaKetLuan"],
            "TieuDeViec": df_t3["TieuDeViec"],
            "PhongNhan": df_t3["PhongNhan"].apply(lambda p: (phong_labels or {}).get(p, p) or p),
            "CanBoChuTri": df_t3["MaNV_ChuTri"].apply(lambda m: _ma_sang_ten_hien_thi(m, df_cb_gv=df_cb_gv, nv_labels=nv_labels)),
            "NgayGiaoViec": df_t3["NgayTao"],
            "NgayPheDuyetHT": df_t3["ThoiGianDuyetKetQua"],
            "CapDoDinhGia": df_t3["CapDoDinhGia"],
            "DiemDinhGia": df_t3["_DIEM_DG_NUM"],
            "HanGoc": df_t3["HanGoc"],
            "HanHoanThanh": df_t3["HanHoanThanh"],
            "SoLanGiaHan": df_t3["SoLanGiaHan"],
            "TrangThaiGiaHan": df_t3["TrangThaiGiaHan"],
            "TrangThaiViec": df_t3["TrangThaiViec"],
            "TrangThaiHuy": df_t3["TrangThaiHuy"],
        })
        st.dataframe(
            df_detail_show.style.apply(_style_canh_bao_row, axis=1),
            use_container_width=True,
            hide_index=True,
        )

        excel_buf = io.BytesIO()
        with pd.ExcelWriter(excel_buf, engine="openpyxl") as writer:
            df_t1.to_excel(writer, sheet_name="TongHop_PhongHUB", index=False)
            df_t2.to_excel(writer, sheet_name="ChiTiet_CanBoChuTri", index=False)
            df_cap_tt_phong.to_excel(writer, sheet_name="BaoCao_Cap1_Cap2_TT", index=False)
            df_detail_show.to_excel(writer, sheet_name="Tang3_ChiTiet_DauViec", index=False)
        st.download_button(
            label="📥 Tải báo cáo Excel (3 tầng + Cấp 1/Cấp 2/TT)",
            data=excel_buf.getvalue(),
            file_name=f"BaoCao_KetLuan_GiaoViec_{now_dt.strftime('%Y%m%d_%H%M')}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            key="gv_btn_download_report_xlsx",
        )
    else:
        st.info("Không có đầu việc nào ở Tầng 3 khớp với bộ lọc ngày / TT / Phòng / Nhân viên.")


# ==============================================================================
# === KHỐI 6: ĐIỂM VÀO CHÍNH CỦA MODULE GIAO VIỆC ============================
# ==============================================================================
def show_ketluan_giaoviec_page(
    base_dir="",
    active_data_dir="",
    current_user="",
    current_role="",
    current_manv="",
    df_canbo=None,
):
    shared_data_dir, vanban_dir = _ensure_dirs(base_dir)
    p_luu = os.path.join(shared_data_dir, "KetLuan_GiaoViec.xlsx")

    df_kl, df_dv = _load_luu_giaoviec(p_luu)

    phonghub_path = _tim_file_thamso_giaoviec(
        base_dir=base_dir,
        active_data_dir=active_data_dir,
        candidates=["thamso_phonghub.xlsx", "Thamso_phonghub.xlsx", "ThamSo_PhongHUB.xlsx"],
        prefer_params_first=True,
    )
    df_phonghub = _load_phonghub_cached(phonghub_path)

    canbo_path = _tim_file_thamso_giaoviec(
        base_dir=base_dir,
        active_data_dir=active_data_dir,
        candidates=["Thamso_canbo.xlsx", "thamso_canbo.xlsx", "ThamSo_CanBo.xlsx"],
        prefer_params_first=True,
    )
    df_cb_raw = None
    if canbo_path and os.path.exists(canbo_path):
        try:
            ext_cb = os.path.splitext(canbo_path)[1].lower()
            eng_cb = "xlrd" if ext_cb == ".xls" else "openpyxl"
            xls_cb = pd.ExcelFile(canbo_path, engine=eng_cb)
            sh_cb = "Thamso_canbo" if "Thamso_canbo" in xls_cb.sheet_names else xls_cb.sheet_names[0]
            df_cb_raw = pd.read_excel(xls_cb, sheet_name=sh_cb, dtype=str)
        except Exception:
            df_cb_raw = None
    if df_cb_raw is None or df_cb_raw.empty:
        df_cb_raw = df_canbo

    if df_cb_raw is not None and not df_cb_raw.empty:
        df_cb_gv = _chuan_hoa_canbo_4cot(df_cb_raw, df_phonghub=df_phonghub)
    else:
        df_cb_gv = _chuan_hoa_canbo_4cot(
            pd.DataFrame([
                {"MaNV": "1001", "TenNV": "Cán bộ 1", "PHONG": "990", "CAPBAC": "NHÂN VIÊN"},
                {"MaNV": "1002", "TenNV": "Trưởng phòng", "PHONG": "990", "CAPBAC": "TRƯỞNG PHÒNG"},
                {"MaNV": "1003", "TenNV": "Giám đốc", "PHONG": "990", "CAPBAC": "GIÁM ĐỐC"},
            ]),
            df_phonghub=df_phonghub,
        )

    nv_opts = df_cb_gv["_MA_NV"].tolist()
    nv_labels = dict(zip(df_cb_gv["_MA_NV"], df_cb_gv["_LABEL_GV"]))

    phong_opts = []
    phong_labels = {}
    if df_phonghub is not None and not df_phonghub.empty:
        for _, r_ph in df_phonghub.iterrows():
            m_p = _strip_dot_zero_text(r_ph.get("Maphonghub", ""))
            t_p = str(r_ph.get("Tenphonghub", "") or m_p).strip()
            if m_p and m_p not in phong_opts:
                phong_opts.append(m_p)
                phong_labels[m_p] = f"{m_p} — {t_p}" if t_p and t_p != m_p else m_p
    for m_p in df_cb_gv["_MA_PHONG"].dropna().unique().tolist():
        p_c = _strip_dot_zero_text(m_p)
        if p_c and p_c not in phong_opts:
            phong_opts.append(p_c)
            t_map = df_cb_gv[df_cb_gv["_MA_PHONG"] == p_c]["_TEN_PHONG"].dropna().unique().tolist()
            t_p = str(t_map[0]).strip() if t_map else p_c
            phong_labels[p_c] = f"{p_c} — {t_p}" if t_p and t_p != p_c else p_c
    if not phong_opts:
        phong_opts = ["990"]
        phong_labels = {"990": "990 — Trung tâm"}

    goi_y_ptp = _goi_y_nhom_canbo_theo_capbac(df_cb_gv, ["PHÓ TRƯỞNG PHÒNG", "PHO TRUONG PHONG", "PTP"])
    goi_y_tp = _goi_y_nhom_canbo_theo_capbac(df_cb_gv, ["TRƯỞNG PHÒNG", "TRUONG PHONG", "TP"])
    goi_y_pgd = _goi_y_nhom_canbo_theo_capbac(df_cb_gv, ["PHÓ GIÁM ĐỐC", "PHO GIAM DOC", "PGĐ", "PGD"])
    goi_y_gd = _goi_y_nhom_canbo_theo_capbac(df_cb_gv, ["GIÁM ĐỐC", "GIAM DOC", "GĐ", "GD"])

    dm_path = _tim_file_thamso_giaoviec(
        base_dir=base_dir,
        active_data_dir=active_data_dir,
        candidates=[
            "Thamso_danhmuc_congviec.xlsx", "thamso_danhmuc_congviec.xlsx",
            "DanhMuc_CongViec_Cap2.xlsx", "DanhMuc_DauViec.xlsx", "CongViec_ThuongXuyen.xlsx",
        ],
        prefer_params_first=True,
    )
    df_dm, df_pc = _load_daumuc_giaoviec_cached(dm_path)

    _, gsheet_id_check = _get_gsheet_client_and_id()
    save_meta = st.session_state.get("gv_last_excel_save", {})
    if gsheet_id_check:
        if save_meta.get("gs_ok"):
            st.caption(f"☁️ Đồng bộ Google Sheets (`{gsheet_id_check[:10]}...`) & file cục bộ: `{p_luu}`")
        elif save_meta.get("gs_error"):
            st.warning(f"⚠️ Lưu file cục bộ `{p_luu}` thành công; Google Sheets báo lỗi: `{save_meta.get('gs_error')}`")
        else:
            st.caption(f"☁️ Nguồn lưu trữ: Google Sheets (`{gsheet_id_check[:10]}...`) & file dự phòng `{p_luu}`")
    else:
        st.caption(f"💾 Lưu trữ trực tiếp file Excel: `{p_luu}`")

    mode_options = [
        "1 - Soạn thảo kết luận",
        "2 - Giao việc",
        "3 - Xem giao việc & Phê duyệt",
        "4 - Dashboard & Báo cáo",
    ]
    if "gv_main_mode_v2" not in st.session_state:
        st.session_state["gv_main_mode_v2"] = "3 - Xem giao việc & Phê duyệt"

    if hasattr(st, "segmented_control"):
        selected_mode = st.segmented_control(
            "Chức năng Kết luận & Giao việc",
            options=mode_options,
            default=st.session_state.get("gv_main_mode_v2", "3 - Xem giao việc & Phê duyệt"),
            key="gv_main_mode_v2",
        )
    else:
        selected_mode = st.radio(
            "Chức năng Kết luận & Giao việc",
            options=mode_options,
            horizontal=True,
            key="gv_main_mode_v2",
        )

    if not selected_mode:
        selected_mode = "3 - Xem giao việc & Phê duyệt"

    st.markdown("---")

    if selected_mode.startswith("1"):
        _render_che_do_soan_ket_luan(
            df_kl=df_kl, p_luu=p_luu, vanban_dir=vanban_dir, nv_opts=nv_opts,
            nv_labels=nv_labels, current_user=current_user, phong_opts=phong_opts,
            phong_labels=phong_labels, df_cb_gv=df_cb_gv,
        )
    elif selected_mode.startswith("2"):
        _render_che_do_giao_viec(
            df_kl=df_kl, df_dv=df_dv, p_luu=p_luu, nv_opts=nv_opts, nv_labels=nv_labels,
            phong_opts=phong_opts, phong_labels=phong_labels, df_cb_gv=df_cb_gv,
            df_phonghub=df_phonghub, goi_y_ptp=goi_y_ptp, goi_y_tp=goi_y_tp,
            goi_y_pgd=goi_y_pgd, goi_y_gd=goi_y_gd, df_dm=df_dm, df_pc=df_pc,
            dm_source_path=dm_path or "", current_manv=current_manv,
            current_user=current_user, current_role=current_role,
        )
    elif selected_mode.startswith("3"):
        _render_danh_sach_va_duyet_viec(
            df_kl=df_kl, df_dv=df_dv, p_luu=p_luu, base_dir=base_dir,
            nv_opts=nv_opts, nv_labels=nv_labels, phong_opts=phong_opts,
            phong_labels=phong_labels, current_manv=current_manv,
            current_user=current_user, current_role=current_role,
            df_cb_gv=df_cb_gv, df_phonghub=df_phonghub, active_data_dir=active_data_dir,
        )
    else:
        _render_dashboard_va_bao_cao(
            df_kl=df_kl, df_dv=df_dv, phong_labels=phong_labels,
            df_cb_gv=df_cb_gv, nv_labels=nv_labels,
        )