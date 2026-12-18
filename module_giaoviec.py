# ==============================================================================
# === KHỐI 1: CẤU HÌNH, ĐỌC/GHI EXCEL & GOOGLE SHEETS, CHUẨN HÓA & PHÂN QUYỀN ===
# ==============================================================================
import io
import json
import os
import re
import uuid
from datetime import date, datetime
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


def _build_phonghub_lookup(df_phonghub):
    ma_to_ten = {}
    alias_to_ma = {}
    if df_phonghub is None or df_phonghub.empty:
        return ma_to_ten, alias_to_ma
    for _, r in df_phonghub.iterrows():
        ma = _strip_dot_zero_text(r.get("Maphonghub", ""))
        ten = str(r.get("Tenphonghub", "") or ma).strip()
        if not ma:
            continue
        ma_u = ma.upper()
        ma_to_ten[ma_u] = ten
        alias_to_ma[ma_u] = ma_u
        if ten:
            alias_to_ma[ten.upper()] = ma_u
    return ma_to_ten, alias_to_ma


def _map_phong_ve_phonghub(raw_phong, ma_to_ten, alias_to_ma):
    s = _strip_dot_zero_text(raw_phong)
    if not s:
        return "CHUA_RO", "Chưa rõ phòng"
    key = s.upper()
    ma_chuan = alias_to_ma.get(key)
    if not ma_chuan:
        head = re.split(r"\s*[-–—]\s*", s, maxsplit=1)[0].strip().upper()
        ma_chuan = alias_to_ma.get(head)
    if ma_chuan:
        return ma_chuan, ma_to_ten.get(ma_chuan, ma_chuan)
    return "CHUA_RO", f"Chưa khớp PhongHUB ({s})"


def _suy_ra_tt_tu_phong(phong_val, df_cb_gv=None):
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
    if p_up.startswith("990.") or p_up in {"990", "TT", "TRUNGTAM", "TRUNG TÂM"}:
        return "990"
    return p_clean or "CHUA_RO_TT"


def _parse_date_only_strict(raw_val):
    if raw_val is None or (isinstance(raw_val, float) and pd.isna(raw_val)):
        return None
    s = str(raw_val).strip()
    if not s or s.lower() in ("nan", "none", "nat", "-"):
        return None
    for fmt in (
        "%Y-%m-%d %H:%M:%S", "%Y-%m-%d %H:%M", "%Y-%m-%d",
        "%d/%m/%Y %H:%M:%S", "%d/%m/%Y %H:%M", "%d/%m/%Y",
    ):
        try:
            return datetime.strptime(s[:19], fmt).date()
        except ValueError:
            continue
    ts = pd.to_datetime(s, errors="coerce", dayfirst=True)
    return ts.date() if pd.notna(ts) else None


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
    _ensure_col("TT", ["TT", "TRUNGTAM", "TRUNG_TAM", "KHOI", "MA_TT"], "")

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
        ma_to_ten, alias_to_ma = _build_phonghub_lookup(df_phonghub)
        ma_to_pgd = dict(zip(df_phonghub["Maphonghub"].str.upper(), df_phonghub["PGĐPT"]))
        ten_to_pgd = dict(zip(df_phonghub["Tenphonghub"].str.upper(), df_phonghub["PGĐPT"]))

        def _resolve_ma_phong(r):
            for cand in (r.get("PHONG", ""), r.get("Maphonghub", ""), r.get("DonVi", "")):
                ma_c, _ = _map_phong_ve_phonghub(cand, ma_to_ten, alias_to_ma)
                if ma_c != "CHUA_RO":
                    return ma_c
            return ""

        def _resolve_ten_phong(r):
            mph = str(r.get("_MA_PHONG", "") or "").strip().upper()
            if mph in ma_to_ten:
                return ma_to_ten[mph]
            return r.get("PHONG") or r.get("Maphonghub") or r.get("DonVi")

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


def _lay_phong_cua_canbo_duoc_phe_duyet(ma_nv_cb, df_cb_gv=None, df_phonghub=None):
    ma_cb = _norm_manv_id(ma_nv_cb)
    phong_raw = ""

    if ma_cb and df_cb_gv is not None and not df_cb_gv.empty:
        ma_col = "_MA_NV" if "_MA_NV" in df_cb_gv.columns else ("MaNV" if "MaNV" in df_cb_gv.columns else None)
        if ma_col:
            matched_cb = df_cb_gv[df_cb_gv[ma_col].apply(_norm_manv_id) == ma_cb]
            if not matched_cb.empty:
                r_cb = matched_cb.iloc[0]
                for col_p in ["_MA_PHONG", "PHONG", "Maphonghub", "DonVi", "_TEN_PHONG"]:
                    if col_p in matched_cb.columns:
                        val_p = _strip_dot_zero_text(r_cb.get(col_p, ""))
                        if val_p:
                            phong_raw = val_p
                            break

    phong_raw_u = phong_raw.strip().upper()
    ma_phong_hub = phong_raw
    ten_phong_hub = phong_raw

    if phong_raw_u and df_phonghub is not None and not df_phonghub.empty:
        ma_to_ten, alias_to_ma = _build_phonghub_lookup(df_phonghub)
        ma_c, ten_c = _map_phong_ve_phonghub(phong_raw, ma_to_ten, alias_to_ma)
        if ma_c != "CHUA_RO":
            ma_phong_hub = ma_c
            ten_phong_hub = ten_c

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
        nguoi_dv_hint="Công việc phát sinh — chuyển thẳng Đã giao (Chờ thực hiện) và thiết lập luồng phê duyệt hoàn thành công việc.",
        chu_tri_viec=nv_opts[0] if nv_opts else None,
        phong_nhan=phong_opts[0] if phong_opts else None,
        ma_dm_chuan="",
        nguon_tao="3 - Nhập mới công việc phát sinh",
        cap_do_dinh_gia="Cấp 2 - Trung bình",
        diem_dinh_gia=20,
        link_checklist="",
    )


def _render_che_do_giao_viec(
    df_kl, df_dv, p_luu, nv_opts, nv_labels, phong_opts, phong_labels,
    df_cb_gv, df_phonghub, goi_y_ptp, goi_y_tp, goi_y_pgd, goi_y_gd,
    df_dm=None, df_pc=None, dm_source_path="",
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
        st.markdown("#### Nhập mới Công việc phát sinh")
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
            st.markdown("#### Khối 2: Tóm tắt cấu trúc giao việc phát sinh")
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
        phong_nhan = cg1.selectbox(
            "Phòng / HUB nhận việc (`Phongql`)",
            options=phong_opts,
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

        phong_map_target = phong_nhan or (phong_opts[0] if phong_opts else "")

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

            if not tieu_de_viec.strip():
                st.warning("Vui lòng nhập Tên đầu việc giao.")
            else:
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

                chu_tri_clean = _norm_manv_id(chu_tri_viec)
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
        [
            "Tất cả vai trò",
            "Chủ trì thực hiện",
            "Nhiệm vụ Phê duyệt",
            "Theo dõi",
            "Phối hợp",
        ],
        key="gv_filter_role_mine_v2",
    )
    nhom_loc = f_col2.selectbox(
        "Lọc theo trạng thái:",
        [
            "Tất cả trạng thái",
            "Chờ phê duyệt giao việc",
            "Đã giao / Đang xử lý",
            "Chờ phê duyệt kết quả",
            "Hoàn thành kết quả",
            "Trả lại chỉnh sửa",
            "Đã hủy",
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
        df_filtered = df_filtered[
            df_filtered["_VAI_TRO_CUA_TOI"].astype(str).str.contains(loc_vai_tro, case=False, na=False)
        ]

    if nhom_loc == "Chờ phê duyệt giao việc":
        df_filtered = df_filtered[df_filtered["TrangThaiViec"] == "Chờ phê duyệt giao việc"]
    elif nhom_loc == "Đã giao / Đang xử lý":
        df_filtered = df_filtered[
            df_filtered["TrangThaiViec"].isin(["Đã giao (Chờ thực hiện)", "Đang xử lý"])
        ]
    elif nhom_loc == "Chờ phê duyệt kết quả":
        df_filtered = df_filtered[df_filtered["TrangThaiViec"] == "Chờ phê duyệt kết quả"]
    elif nhom_loc == "Hoàn thành kết quả":
        df_filtered = df_filtered[df_filtered["TrangThaiViec"] == "Hoàn thành"]
    elif nhom_loc == "Trả lại chỉnh sửa":
        df_filtered = df_filtered[
            df_filtered["TrangThaiViec"].isin(["Trả lại chỉnh sửa giao việc", "Trả lại kết quả"])
        ]
    elif nhom_loc == "Đã hủy":
        df_filtered = df_filtered[
            (df_filtered["TrangThaiViec"] == "Đã hủy") | (df_filtered["TrangThaiHuy"] == "Có")
        ]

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
            df_tbl[col_nv_disp] = df_tbl[col_nv_disp].apply(
                lambda v: _ma_sang_ten_hien_thi(v, df_cb_gv=df_cb_gv, nv_labels=nv_labels)
            )
    df_tbl = df_tbl.rename(columns={"_VAI_TRO_CUA_TOI": "VaiTroCuaToi"})
    st.dataframe(df_tbl, use_container_width=True, hide_index=True)

    ma_list = df_filtered["MaDauViecHeThong"].astype(str).tolist()
    if st.session_state.get("gv_detail_ma_v2") not in ma_list:
        st.session_state["gv_detail_ma_v2"] = ma_list[0]
    ma_chon = st.selectbox("Chọn mã đầu việc để Xem chi tiết / Giao tiếp / Gia hạn - Hủy / Xử lý / Phê duyệt:", options=ma_list, key="gv_detail_ma_v2")
    row_v = df_filtered[df_filtered["MaDauViecHeThong"].astype(str) == ma_chon].iloc[0]
    safe_ma = re.sub(r"[^A-Za-z0-9_-]", "_", str(ma_chon))
    trang_thai_cur = str(row_v.get("TrangThaiViec", "") or "")
    vai_tro_cur = str(row_v.get("_VAI_TRO_CUA_TOI", "") or "Theo dõi")
    is_regular_task = _la_giao_viec_thuong_xuyen(row_v)

    step_idx_cur, nguoi_duyet_hien_tai_ma, chuoi_steps_resolved = (
        _xac_dinh_nguoi_duyet_buoc_hien_tai(row_v, df_cb_gv=df_cb_gv, df_phonghub=df_phonghub)
    )
    co_quyen_duyet_nc = _co_quyen_phe_duyet_hien_tai(
        row_v, active_manv, current_role=current_role, df_cb_gv=df_cb_gv, df_phonghub=df_phonghub
    )
    actor_id = active_manv or _norm_manv_id(current_manv) or "System"

    diem_val_hien_thi = _to_int_or_none(row_v.get("ĐieminhGia"))
    if diem_val_hien_thi is None:
        diem_val_hien_thi = _to_int_or_none(row_v.get("DiemDinhGia"))
    if diem_val_hien_thi is None:
        diem_val_hien_thi = 20

    with st.container(border=True):
        st.markdown(f"### 📌 Xem giao việc: {row_v.get('TieuDeViec', '')} (`{ma_chon}`)")
        st.info(f"👤 **Cán bộ đăng nhập:** **{my_ten_nv}** (`{active_manv or '—'}`) | **Vai trò của bạn:** `{vai_tro_cur}`")

        if chuoi_steps_resolved:
            lo_trinh_parts = []
            for i_s, s_obj in enumerate(chuoi_steps_resolved):
                ma_s = s_obj["ma_nv"]
                lbl_s = _lay_ten_can_bo(ma_s, df_cb_gv=df_cb_gv, nv_labels=nv_labels) or s_obj.get("raw") or ma_s
                if trang_thai_cur == "Hoàn thành":
                    lo_trinh_parts.append(f"✅ Bước {i_s+1}: {lbl_s}")
                elif i_s < step_idx_cur and trang_thai_cur in ("Chờ phê duyệt giao việc", "Chờ phê duyệt kết quả"):
                    lo_trinh_parts.append(f"✅ Bước {i_s+1}: {lbl_s}")
                elif i_s == step_idx_cur and trang_thai_cur in ("Chờ phê duyệt giao việc", "Chờ phê duyệt kết quả"):
                    lo_trinh_parts.append(f"👉 **Bước {i_s+1} (Đang chờ duyệt): {lbl_s}**")
                else:
                    lo_trinh_parts.append(f"⏳ Bước {i_s+1}: {lbl_s}")
            st.info("🔗 **Thứ tự chuỗi phê duyệt:** " + "  →  ".join(lo_trinh_parts))

        m1, m2, m3 = st.columns(3)
        chu_tri_ten_v = _ma_sang_ten_hien_thi(row_v.get("MaNV_ChuTri", ""), df_cb_gv=df_cb_gv, nv_labels=nv_labels)
        phoi_hop_ten_v = _ma_sang_ten_hien_thi(row_v.get("DS_PhoiHop", ""), df_cb_gv=df_cb_gv, nv_labels=nv_labels) or "—"
        theo_doi_ten_v = _ma_sang_ten_hien_thi(row_v.get("DS_TheoDoi", ""), df_cb_gv=df_cb_gv, nv_labels=nv_labels) or "—"
        chuoi_ten_v = _ma_sang_ten_hien_thi(row_v.get("ChuoiPheDuyetDichDanh", ""), df_cb_gv=df_cb_gv, nv_labels=nv_labels, sep=" → ")
        nguoi_duyet_cur_ten = _lay_ten_can_bo(nguoi_duyet_hien_tai_ma, df_cb_gv=df_cb_gv, nv_labels=nv_labels) or "—"

        m1.write(f"**Chủ trì thực hiện:** {chu_tri_ten_v} | **ĐV:** `{row_v.get('PhongNhan', '') or '—'}`")
        m2.write(f"**Phối hợp:** {phoi_hop_ten_v} | **Theo dõi:** {theo_doi_ten_v}")
        m3.write(f"**Trạng thái:** `{trang_thai_cur}` | **Hạn:** `{row_v.get('HanHoanThanh', '')}` (Gốc: `{row_v.get('HanGoc', '') or row_v.get('HanHoanThanh', '')}`, Gia hạn: `{row_v.get('SoLanGiaHan', '') or '0'}`)")
        st.write(
            f"**Định giá:** `{row_v.get('CapDoDinhGia', '') or 'Cấp 2 - Trung bình'}` — **{diem_val_hien_thi} điểm** | "
            f"**Chuỗi duyệt:** {chuoi_ten_v or '—'} | **Người duyệt nấc hiện tại:** **{nguoi_duyet_cur_ten}**"
        )
        if str(row_v.get("TrangThaiHuy", "") or "") == "Có" or trang_thai_cur == "Đã hủy":
            st.error(
                f"🚫 **Đã hủy giao việc** bởi **{_lay_ten_can_bo(row_v.get('NguoiHuy', ''), df_cb_gv=df_cb_gv, nv_labels=nv_labels) or '—'}** "
                f"lúc `{row_v.get('NgayHuy', '') or '—'}` — Lý do: {row_v.get('LyDoHuy', '') or '—'}"
            )
        st.caption(
            f"• Duyệt giao việc: `{_ma_sang_ten_hien_thi(row_v.get('NguoiDuyetGiaoViec', ''), df_cb_gv=df_cb_gv, nv_labels=nv_labels) or '—'}` ({row_v.get('ThoiGianDuyetGiaoViec', '') or '—'}) | "
            f"Trình kết quả: `{_ma_sang_ten_hien_thi(row_v.get('NguoiTrinhKetQua', ''), df_cb_gv=df_cb_gv, nv_labels=nv_labels) or '—'}` ({row_v.get('ThoiGianTrinhKetQua', '') or '—'}) | "
            f"Duyệt kết quả: `{_ma_sang_ten_hien_thi(row_v.get('NguoiDuyetKetQua', ''), df_cb_gv=df_cb_gv, nv_labels=nv_labels) or '—'}` ({row_v.get('ThoiGianDuyetKetQua', '') or '—'})"
        )

        st.markdown("**What:**")
        st.write(row_v.get("What_CuTheHoa") or row_v.get("What_Chuan") or "(Chưa có)")
        st.markdown("**Why:**")
        st.write(row_v.get("Why_CuTheHoa") or row_v.get("Why_Chuan") or "(Chưa có)")
        st.markdown("**Where:**")
        st.write(row_v.get("Where_CuTheHoa") or row_v.get("Where_Chuan") or "(Chưa có)")
        st.markdown("**How:**")
        st.write(row_v.get("How_CuTheHoa") or row_v.get("How_Chuan") or "(Chưa có)")

        _hien_thi_checklist_huong_dan(
            row_v.get("LinkChecklist", ""),
            ma_viec=ma_chon,
            prefix_key=f"view_{safe_ma}",
            base_dir=base_dir,
            active_data_dir=active_data_dir,
            expanded_default=False,
        )

        score_view_cols = [
            c for c in [
                "TienDo_TP", "ChatLuong_TP", "PhoiHop_TP",
                "TienDo_PGD", "ChatLuong_PGD", "PhoiHop_PGD",
                "TienDo_GD", "ChatLuong_GD", "PhoiHop_GD",
            ] if c in df_dv_clean.columns
        ]
        if any(str(row_v.get(c, "") or "").strip() for c in score_view_cols):
            st.markdown("**Bảng điểm 3 tiêu chí (Tiến độ / Chất lượng / Phối hợp — TP / PGĐPT / GĐ — số nguyên):**")
            st.dataframe(df_dv_clean.loc[[row_v.name], score_view_cols], use_container_width=True, hide_index=True)

        if row_v.get("NoiDungXuLy"):
            st.markdown("**Nhật ký / Quá trình giao tiếp & xử lý:**")
            st.info(row_v.get("NoiDungXuLy"))
        if row_v.get("KetQuaThucHien"):
            st.markdown("**Kết quả thực hiện đã báo cáo:**")
            st.success(row_v.get("KetQuaThucHien"))

        _hien_thi_va_doc_file_dinh_kem(
            row_v.get("FileDinhKemKetQua", ""),
            prefix_key=f"view_{safe_ma}",
        )

    co_quyen_gh_huy = (
        role_u == "ADMIN"
        or ("Chủ trì thực hiện" in vai_tro_cur)
        or ("Nhiệm vụ Phê duyệt" in vai_tro_cur)
    )
    if co_quyen_gh_huy and trang_thai_cur not in ["Hoàn thành", "Đã hủy"]:
        with st.container(border=True):
            st.markdown("#### ⏱️ Gia hạn hoàn thành & 🚫 Hủy bỏ giao việc")
            c_gh_box, c_huy_box = st.columns(2, gap="large")

            with c_gh_box:
                st.markdown("**Gia hạn hạn hoàn thành**")
                st.caption(
                    f"Hạn gốc: `{row_v.get('HanGoc', '') or row_v.get('HanHoanThanh', '') or '—'}` | "
                    f"Hạn hiện tại: `{row_v.get('HanHoanThanh', '') or '—'}` | "
                    f"Số lần đã gia hạn: `{_to_int_or_none(row_v.get('SoLanGiaHan', '')) or 0}`"
                )
                with st.form(key=f"gv_form_giahan_{safe_ma}"):
                    han_moi_gh = st.text_input(
                        "Hạn hoàn thành mới",
                        value=str(row_v.get("HanHoanThanh", "") or ""),
                    )
                    ly_do_gh = st.text_area(
                        "Lý do gia hạn (`LyDoGiaHan`)",
                        value=str(row_v.get("LyDoGiaHan", "") or ""),
                        height=75,
                    )
                    ghi_chu_gh = st.text_input("Ghi chú phê duyệt gia hạn", value="")
                    f_b1, f_b2, f_b3 = st.columns(3)
                    sub_dx_gh = f_b1.form_submit_button("📩 Đề xuất", use_container_width=True)
                    sub_duyet_gh = f_b2.form_submit_button("✅ Duyệt GH", type="primary", use_container_width=True)
                    sub_tuchoi_gh = f_b3.form_submit_button("❌ Từ chối", use_container_width=True)

                if sub_dx_gh or sub_duyet_gh or sub_tuchoi_gh:
                    now_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                    mask = df_dv_clean["MaDauViecHeThong"].astype(str) == ma_chon
                    han_goc_cur = _strip_dot_zero_text(row_v.get("HanGoc", "")) or _strip_dot_zero_text(row_v.get("HanHoanThanh", ""))
                    so_lan_cur = _to_int_or_none(row_v.get("SoLanGiaHan", "")) or 0
                    nhat_ky_cu = str(row_v.get("NoiDungXuLy", "") or "").strip()

                    if sub_dx_gh:
                        if not han_moi_gh.strip() or not ly_do_gh.strip():
                            st.warning("Vui lòng nhập Hạn hoàn thành mới và Lý do gia hạn.")
                        else:
                            dong_gh = (
                                f"[{now_str} - {my_ten_nv}] Đề xuất gia hạn -> Hạn mới: {han_moi_gh.strip()} "
                                f"| Lý do: {ly_do_gh.strip()}"
                            )
                            df_dv_clean.loc[mask, "HanGoc"] = han_goc_cur
                            df_dv_clean.loc[mask, "LyDoGiaHan"] = ly_do_gh.strip()
                            df_dv_clean.loc[mask, "TrangThaiGiaHan"] = f"Chờ duyệt gia hạn -> {han_moi_gh.strip()}"
                            df_dv_clean.loc[mask, "NoiDungXuLy"] = f"{nhat_ky_cu}\n{dong_gh}".strip() if nhat_ky_cu else dong_gh
                            _save_luu_giaoviec(p_luu, df_kl_clean, df_dv_clean)
                            st.success(f"Đã gửi đề xuất gia hạn cho đầu việc {ma_chon}.")
                            st.rerun()

                    elif sub_duyet_gh:
                        if not han_moi_gh.strip():
                            st.warning("Vui lòng nhập Hạn hoàn thành mới để duyệt gia hạn.")
                        else:
                            so_lan_moi = so_lan_cur + 1
                            dong_gh = (
                                f"[{now_str} - {my_ten_nv}] Duyệt gia hạn (lần {so_lan_moi}) -> "
                                f"Hạn mới: {han_moi_gh.strip()}"
                                + (f" ({ghi_chu_gh.strip()})" if ghi_chu_gh.strip() else "")
                            )
                            df_dv_clean.loc[mask, "HanGoc"] = han_goc_cur
                            df_dv_clean.loc[mask, "HanHoanThanh"] = han_moi_gh.strip()
                            df_dv_clean.loc[mask, "SoLanGiaHan"] = str(so_lan_moi)
                            if ly_do_gh.strip():
                                df_dv_clean.loc[mask, "LyDoGiaHan"] = ly_do_gh.strip()
                            df_dv_clean.loc[mask, "TrangThaiGiaHan"] = "Đã duyệt gia hạn"
                            df_dv_clean.loc[mask, "NoiDungXuLy"] = f"{nhat_ky_cu}\n{dong_gh}".strip() if nhat_ky_cu else dong_gh
                            _save_luu_giaoviec(p_luu, df_kl_clean, df_dv_clean)
                            st.success(f"Đã duyệt gia hạn (lần {so_lan_moi}) cho đầu việc {ma_chon}.")
                            st.rerun()

                    elif sub_tuchoi_gh:
                        dong_gh = (
                            f"[{now_str} - {my_ten_nv}] Từ chối gia hạn (giữ hạn {row_v.get('HanHoanThanh', '')})"
                            + (f" ({ghi_chu_gh.strip()})" if ghi_chu_gh.strip() else "")
                        )
                        df_dv_clean.loc[mask, "HanGoc"] = han_goc_cur
                        df_dv_clean.loc[mask, "TrangThaiGiaHan"] = "Từ chối gia hạn"
                        df_dv_clean.loc[mask, "NoiDungXuLy"] = f"{nhat_ky_cu}\n{dong_gh}".strip() if nhat_ky_cu else dong_gh
                        _save_luu_giaoviec(p_luu, df_kl_clean, df_dv_clean)
                        st.warning(f"Đã từ chối đề xuất gia hạn cho đầu việc {ma_chon}.")
                        st.rerun()

            with c_huy_box:
                st.markdown("**Hủy bỏ giao việc**")
                st.caption(f"Trạng thái hủy hiện tại: `{row_v.get('TrangThaiHuy', '') or 'Không'}`")
                with st.form(key=f"gv_form_huy_{safe_ma}"):
                    ly_do_huy_inp = st.text_area(
                        "Lý do hủy bỏ (`LyDoHuy`)",
                        value=str(row_v.get("LyDoHuy", "") or ""),
                        height=75,
                    )
                    xac_nhan_huy_chk = st.checkbox("Xác nhận hủy bỏ đầu việc này")
                    sub_huy = st.form_submit_button("🚫 Xác nhận Hủy bỏ giao việc", use_container_width=True)

                if sub_huy:
                    if not ly_do_huy_inp.strip():
                        st.warning("Bắt buộc nhập Lý do hủy bỏ.")
                    elif not xac_nhan_huy_chk:
                        st.warning("Vui lòng tick xác nhận trước khi hủy bỏ đầu việc.")
                    else:
                        now_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                        mask = df_dv_clean["MaDauViecHeThong"].astype(str) == ma_chon
                        nhat_ky_cu = str(row_v.get("NoiDungXuLy", "") or "").strip()
                        dong_huy = f"[{now_str} - {my_ten_nv}] Hủy bỏ giao việc — Lý do: {ly_do_huy_inp.strip()}"
                        df_dv_clean.loc[mask, "TrangThaiViec"] = "Đã hủy"
                        df_dv_clean.loc[mask, "TrangThaiHuy"] = "Có"
                        df_dv_clean.loc[mask, "LyDoHuy"] = ly_do_huy_inp.strip()
                        df_dv_clean.loc[mask, "NgayHuy"] = now_str
                        df_dv_clean.loc[mask, "NguoiHuy"] = actor_id
                        df_dv_clean.loc[mask, "NguoiDuyetHienTai"] = ""
                        df_dv_clean.loc[mask, "NoiDungXuLy"] = f"{nhat_ky_cu}\n{dong_huy}".strip() if nhat_ky_cu else dong_huy
                        _save_luu_giaoviec(p_luu, df_kl_clean, df_dv_clean)
                        st.error(f"Đã hủy bỏ đầu việc {ma_chon}.")
                        st.rerun()

    if trang_thai_cur == "Trả lại chỉnh sửa giao việc":
        co_quyen_sua_gv = (
            role_u == "ADMIN"
            or _khop_manv_o(row_v.get("MaNV_ChuTri", ""), active_manv)
            or _khop_manv_o(row_v.get("NguoiDuyetGiaoViec", ""), active_manv)
            or ("Nhiệm vụ Phê duyệt" in vai_tro_cur)
        )
        with st.container(border=True):
            st.markdown("#### ✏️ Chỉnh sửa & Gửi duyệt lại công việc giao")
            st.warning(
                "Đầu việc đang ở trạng thái **Trả lại chỉnh sửa giao việc**. "
                "Vui lòng cập nhật nội dung/định giá/thông số giao việc bên dưới rồi bấm **Gửi duyệt lại giao việc**."
            )

            if not co_quyen_sua_gv:
                st.info(
                    f"Tài khoản **{my_ten_nv}** (`{active_manv or '—'}`) không thuộc nhóm được chỉnh sửa gửi duyệt lại đầu việc này."
                )
            else:
                steps_ret = _phan_giai_chuoi_phe_duyet(row_v, df_cb_gv=df_cb_gv, df_phonghub=df_phonghub)
                with st.form(key=f"gv_form_sua_duyet_lai_{safe_ma}"):
                    tieu_de_sua = st.text_input(
                        "Tên đầu việc giao",
                        value=str(row_v.get("TieuDeViec", "") or ""),
                    )
                    link_checklist_sua = st.text_input(
                        "Đường link Checklist hướng dẫn trong `parameters/` (`LinkChecklist`)",
                        value=str(row_v.get("LinkChecklist", "") or ""),
                    )

                    dg_sua1, dg_sua2 = st.columns(2)
                    cap_do_opts = list(CAP_DO_DINH_GIA_MAC_DINH.keys())
                    cap_do_sua_def = str(row_v.get("CapDoDinhGia", "") or "Cấp 2 - Trung bình")
                    if cap_do_sua_def not in cap_do_opts:
                        cap_do_sua_def = "Cấp 2 - Trung bình"
                    cap_do_sua = dg_sua1.selectbox(
                        "Cấp độ định giá (`CapDoDinhGia`)",
                        options=cap_do_opts,
                        index=cap_do_opts.index(cap_do_sua_def),
                    )
                    diem_sua_def = _to_int_or_none(row_v.get("ĐieminhGia"))
                    if diem_sua_def is None:
                        diem_sua_def = _to_int_or_none(row_v.get("DiemDinhGia"))
                    if diem_sua_def is None:
                        diem_sua_def = int(CAP_DO_DINH_GIA_MAC_DINH.get(cap_do_sua_def, 20))
                    diem_sua = int(
                        dg_sua2.number_input(
                            "Điểm định giá (số nguyên)",
                            min_value=0,
                            max_value=1000,
                            step=1,
                            value=int(diem_sua_def),
                        )
                    )

                    s_c1, s_c2 = st.columns(2)
                    phong_sua_def = _strip_dot_zero_text(row_v.get("PhongNhan", ""))
                    if phong_sua_def not in phong_opts and phong_opts:
                        phong_sua_def = phong_opts[0]
                    phong_sua = s_c1.selectbox(
                        "Phòng / HUB nhận việc",
                        options=phong_opts,
                        index=phong_opts.index(phong_sua_def) if phong_sua_def in phong_opts else 0,
                        format_func=lambda x: phong_labels.get(x, x) if phong_labels else x,
                    )

                    chutri_sua_def = _lay_ma_nv_nguoi_dung(
                        row_v.get("MaNV_ChuTri", ""), row_v.get("MaNV_ChuTri", ""), df_cb_gv=df_cb_gv
                    )
                    if chutri_sua_def not in nv_opts and nv_opts:
                        chutri_sua_def = nv_opts[0]
                    chutri_sua = s_c2.selectbox(
                        "Cán bộ Chủ trì thực hiện",
                        options=nv_opts,
                        index=nv_opts.index(chutri_sua_def) if chutri_sua_def in nv_opts else 0,
                        format_func=lambda x: nv_labels.get(x, x),
                    )

                    phoi_hop_sua_def = [m for m in _extract_manv_list(row_v.get("DS_PhoiHop", "")) if m in nv_opts]
                    theo_doi_sua_def = [m for m in _extract_manv_list(row_v.get("DS_TheoDoi", "")) if m in nv_opts]
                    phoi_hop_sua = st.multiselect(
                        "Cán bộ Phối hợp",
                        options=nv_opts,
                        default=phoi_hop_sua_def,
                        format_func=lambda x: nv_labels.get(x, x),
                    )
                    theo_doi_sua = st.multiselect(
                        "Cán bộ Theo dõi",
                        options=nv_opts,
                        default=theo_doi_sua_def,
                        format_func=lambda x: nv_labels.get(x, x),
                    )

                    what_sua = st.text_area(
                        "What (4 ý — Nội dung / Đầu ra cần đạt)",
                        value=row_v.get("What_CuTheHoa") or row_v.get("What_Chuan") or "",
                        height=105,
                    )
                    why_sua = st.text_area(
                        "Why (3 ý — Căn cứ / Mục tiêu / Lý do)",
                        value=row_v.get("Why_CuTheHoa") or row_v.get("Why_Chuan") or "",
                        height=90,
                    )
                    where_sua = st.text_area(
                        "Where (3 ý — Phạm vi / Địa điểm / Đơn vị / Hệ thống)",
                        value=row_v.get("Where_CuTheHoa") or row_v.get("Where_Chuan") or "",
                        height=90,
                    )
                    how_sua = st.text_area(
                        "How (6 ý — Các bước triển khai thực hiện)",
                        value=row_v.get("How_CuTheHoa") or row_v.get("How_Chuan") or "",
                        height=135,
                    )

                    s_c3, s_c4 = st.columns([1.2, 1.8])
                    han_sua = s_c3.text_input(
                        "Hạn hoàn thành",
                        value=str(row_v.get("HanHoanThanh", "") or "T+1 17:00"),
                    )
                    chuoi_sua_raw = s_c4.text_input(
                        "Chuỗi phê duyệt hoàn thành công việc (Mã NV cách nhau ' -> ', VD: 1001 -> 1002 -> 1003)",
                        value=_strip_dot_zero_text(row_v.get("ChuoiPheDuyetDichDanh", "")),
                    )

                    ghi_chu_sua = st.text_input(
                        "Ghi chú chỉnh sửa & gửi duyệt lại",
                        value="",
                        placeholder="VD: Đã cập nhật phạm vi, đầu mối và tiến độ theo ý kiến trả lại...",
                    )

                    btn_gui_duyet_lai = st.form_submit_button(
                        "📤 Gửi duyệt lại giao việc",
                        type="primary",
                        use_container_width=True,
                    )

                if btn_gui_duyet_lai:
                    if not tieu_de_sua.strip():
                        st.warning("Vui lòng nhập Tên đầu việc giao trước khi gửi duyệt lại.")
                    else:
                        now_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                        mask = df_dv_clean["MaDauViecHeThong"].astype(str) == ma_chon

                        chuoi_tokens = _extract_manv_list(chuoi_sua_raw)
                        chuoi_sua_clean = " -> ".join(chuoi_tokens) if chuoi_tokens else _strip_dot_zero_text(chuoi_sua_raw)

                        nguoi_duyet_dau_moi = (
                            chuoi_tokens[0]
                            if chuoi_tokens
                            else (
                                steps_ret[0]["ma_nv"]
                                if steps_ret
                                else _norm_manv_id(row_v.get("NguoiDuyetGiaoViec", ""))
                            )
                        )

                        what_s_clean = _chuan_hoa_gach_dau_dong(what_sua, 4)
                        why_s_clean = _chuan_hoa_gach_dau_dong(why_sua, 3)
                        where_s_clean = _chuan_hoa_gach_dau_dong(where_sua, 3)
                        how_s_clean = _chuan_hoa_gach_dau_dong(how_sua, 6)

                        nhat_ky_cu = str(row_v.get("NoiDungXuLy", "") or "").strip()
                        next_duyet_ten = _lay_ten_can_bo(nguoi_duyet_dau_moi, df_cb_gv=df_cb_gv, nv_labels=nv_labels) or "—"
                        diem_sua_str = str(int(diem_sua))
                        dong_sua = (
                            f"[{now_str} - {my_ten_nv}] Chỉnh sửa ({cap_do_sua}, {int(diem_sua)} điểm) & gửi duyệt lại giao việc -> "
                            f"Người duyệt bước 1: {next_duyet_ten}"
                            + (f" ({ghi_chu_sua.strip()})" if ghi_chu_sua.strip() else "")
                        )
                        nhat_ky_moi = f"{nhat_ky_cu}\n{dong_sua}".strip() if nhat_ky_cu else dong_sua

                        df_dv_clean.loc[mask, "TieuDeViec"] = tieu_de_sua.strip()
                        df_dv_clean.loc[mask, "LinkChecklist"] = str(link_checklist_sua or "").strip()
                        df_dv_clean.loc[mask, "CapDoDinhGia"] = cap_do_sua
                        df_dv_clean.loc[mask, "DiemDinhGia"] = diem_sua_str
                        df_dv_clean.loc[mask, "ĐieminhGia"] = diem_sua_str
                        df_dv_clean.loc[mask, "PhongNhan"] = _strip_dot_zero_text(phong_sua)
                        df_dv_clean.loc[mask, "MaNV_ChuTri"] = _norm_manv_id(chutri_sua)
                        df_dv_clean.loc[mask, "DS_PhoiHop"] = ";".join(_norm_manv_id(x) for x in phoi_hop_sua if _norm_manv_id(x))
                        df_dv_clean.loc[mask, "DS_TheoDoi"] = ";".join(_norm_manv_id(x) for x in theo_doi_sua if _norm_manv_id(x))
                        df_dv_clean.loc[mask, "What_Chuan"] = what_s_clean
                        df_dv_clean.loc[mask, "What_CuTheHoa"] = what_s_clean
                        df_dv_clean.loc[mask, "Why_Chuan"] = why_s_clean
                        df_dv_clean.loc[mask, "Why_CuTheHoa"] = why_s_clean
                        df_dv_clean.loc[mask, "Where_Chuan"] = where_s_clean
                        df_dv_clean.loc[mask, "Where_CuTheHoa"] = where_s_clean
                        df_dv_clean.loc[mask, "How_Chuan"] = how_s_clean
                        df_dv_clean.loc[mask, "How_CuTheHoa"] = how_s_clean
                        df_dv_clean.loc[mask, "HanHoanThanh"] = han_sua.strip()
                        if not _strip_dot_zero_text(row_v.get("HanGoc", "")):
                            df_dv_clean.loc[mask, "HanGoc"] = han_sua.strip()
                        df_dv_clean.loc[mask, "LuongDuyet"] = chuoi_sua_clean
                        df_dv_clean.loc[mask, "ChuoiPheDuyetDichDanh"] = chuoi_sua_clean
                        df_dv_clean.loc[mask, "TrangThaiViec"] = "Chờ phê duyệt giao việc"
                        df_dv_clean.loc[mask, "NguoiDuyetHienTai"] = _strip_dot_zero_text(nguoi_duyet_dau_moi)
                        df_dv_clean.loc[mask, "NoiDungXuLy"] = nhat_ky_moi

                        _save_luu_giaoviec(p_luu, df_kl_clean, df_dv_clean)
                        st.success(
                            f"Đã cập nhật & gửi duyệt lại đầu việc {ma_chon} -> "
                            f"Chờ phê duyệt giao việc bởi **{next_duyet_ten}**."
                        )
                        st.rerun()

    co_quyen_giao_tiep = (
        role_u == "ADMIN"
        or ("Chủ trì thực hiện" in vai_tro_cur)
        or ("Nhiệm vụ Phê duyệt" in vai_tro_cur)
    )
    if co_quyen_giao_tiep and trang_thai_cur not in ["Hoàn thành", "Đã hủy", "Trả lại chỉnh sửa giao việc"]:
        with st.container(border=True):
            st.markdown("#### 🔄 Giao tiếp việc (Phân công tiếp xử lý & cập nhật luồng)")
            with st.form(key=f"gv_form_giaotiep_{safe_ma}"):
                gt_c1, gt_c2 = st.columns(2)
                phong_gt_default = _strip_dot_zero_text(row_v.get("PhongNhan", ""))
                if phong_gt_default not in phong_opts and phong_opts:
                    phong_gt_default = phong_opts[0]
                phong_gt = gt_c1.selectbox(
                    "Phòng / HUB nhận xử lý",
                    options=phong_opts,
                    index=phong_opts.index(phong_gt_default) if phong_gt_default in phong_opts else 0,
                    format_func=lambda x: phong_labels.get(x, x) if phong_labels else x,
                )

                chutri_gt_default = _lay_ma_nv_nguoi_dung(row_v.get("MaNV_ChuTri", ""), row_v.get("MaNV_ChuTri", ""), df_cb_gv=df_cb_gv)
                if chutri_gt_default not in nv_opts and nv_opts:
                    chutri_gt_default = nv_opts[0]
                chutri_gt = gt_c2.selectbox(
                    "Cán bộ Chủ trì xử lý mới",
                    options=nv_opts,
                    index=nv_opts.index(chutri_gt_default) if chutri_gt_default in nv_opts else 0,
                    format_func=lambda x: nv_labels.get(x, x),
                )

                phoi_hop_cur = [m for m in _extract_manv_list(row_v.get("DS_PhoiHop", "")) if m in nv_opts]
                theo_doi_cur = [m for m in _extract_manv_list(row_v.get("DS_TheoDoi", "")) if m in nv_opts]
                phoi_hop_gt = st.multiselect(
                    "Cập nhật Phối hợp",
                    options=nv_opts,
                    default=phoi_hop_cur,
                    format_func=lambda x: nv_labels.get(x, x),
                )
                theo_doi_gt = st.multiselect(
                    "Cập nhật Theo dõi",
                    options=nv_opts,
                    default=theo_doi_cur,
                    format_func=lambda x: nv_labels.get(x, x),
                )

                link_checklist_gt = st.text_input(
                    "Đường link Checklist hướng dẫn trong `parameters/` (`LinkChecklist`)",
                    value=str(row_v.get("LinkChecklist", "") or ""),
                )
                chuoi_gt = st.text_input(
                    "Chuỗi phê duyệt / phân luồng (Mã NV cách nhau ' -> ', để trống nếu duyệt tại bước hiện tại)",
                    value=_strip_dot_zero_text(row_v.get("ChuoiPheDuyetDichDanh", "")),
                )
                what_gt = st.text_area(
                    "Cụ thể hóa What khi giao tiếp",
                    value=row_v.get("What_CuTheHoa") or row_v.get("What_Chuan") or "",
                    height=85,
                )
                how_gt = st.text_area(
                    "Cụ thể hóa How khi giao tiếp",
                    value=row_v.get("How_CuTheHoa") or row_v.get("How_Chuan") or "",
                    height=95,
                )
                ghi_chu_gt = st.text_input(
                    "Ghi chú giao tiếp việc",
                    value="",
                    placeholder="VD: Giao tiếp cho chuyên viên xử lý và trình TP kiểm soát trước...",
                )
                btn_submit_gt = st.form_submit_button("🔄 Chuyển giao tiếp việc", type="primary", use_container_width=True)

            if btn_submit_gt:
                now_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                mask = df_dv_clean["MaDauViecHeThong"].astype(str) == ma_chon

                chutri_gt_c = _norm_manv_id(chutri_gt)
                ma_ph_gt, _, _ = _lay_phong_cua_canbo_duoc_phe_duyet(
                    chutri_gt_c, df_cb_gv=df_cb_gv, df_phonghub=df_phonghub
                )
                phong_gt_c = _strip_dot_zero_text(ma_ph_gt or phong_gt)
                td_moi = [_norm_manv_id(x) for x in theo_doi_gt if _norm_manv_id(x)]
                tp_p, pgd_p, _ = _lay_lanh_dao_theo_phonghub(df_phonghub, df_cb_gv, phong_gt_c)
                for m_ld in (tp_p + pgd_p):
                    m_ld_c = _norm_manv_id(m_ld)
                    if m_ld_c and m_ld_c != chutri_gt_c and m_ld_c not in td_moi:
                        td_moi.append(m_ld_c)

                chuoi_gt_clean = " -> ".join(_extract_manv_list(chuoi_gt)) or _strip_dot_zero_text(chuoi_gt)

                nhat_ky_cu = str(row_v.get("NoiDungXuLy", "") or "").strip()
                dong_gt = (
                    f"[{now_str} - {my_ten_nv}] Giao tiếp việc -> ĐV: {phong_gt_c}, Chủ trì: {_lay_ten_can_bo(chutri_gt_c, df_cb_gv=df_cb_gv, nv_labels=nv_labels)}"
                    + (f" ({ghi_chu_gt.strip()})" if ghi_chu_gt.strip() else "")
                )
                nhat_ky_moi = f"{nhat_ky_cu}\n{dong_gt}".strip() if nhat_ky_cu else dong_gt

                df_dv_clean.loc[mask, "PhongNhan"] = phong_gt_c
                df_dv_clean.loc[mask, "MaNV_ChuTri"] = chutri_gt_c
                df_dv_clean.loc[mask, "DS_PhoiHop"] = ";".join(_norm_manv_id(x) for x in phoi_hop_gt if _norm_manv_id(x))
                df_dv_clean.loc[mask, "DS_TheoDoi"] = ";".join(td_moi)
                df_dv_clean.loc[mask, "LinkChecklist"] = str(link_checklist_gt or "").strip()
                df_dv_clean.loc[mask, "LuongDuyet"] = chuoi_gt_clean
                df_dv_clean.loc[mask, "ChuoiPheDuyetDichDanh"] = chuoi_gt_clean
                df_dv_clean.loc[mask, "What_CuTheHoa"] = _chuan_hoa_gach_dau_dong(what_gt, 4)
                df_dv_clean.loc[mask, "How_CuTheHoa"] = _chuan_hoa_gach_dau_dong(how_gt, 6)
                df_dv_clean.loc[mask, "TrangThaiViec"] = "Đã giao (Chờ thực hiện)"
                df_dv_clean.loc[mask, "NoiDungXuLy"] = nhat_ky_moi

                row_temp_gt = df_dv_clean.loc[mask].iloc[0].to_dict()
                _, ma_dau_chuoi_gt, _ = _xac_dinh_nguoi_duyet_buoc_hien_tai(
                    row_temp_gt, df_cb_gv=df_cb_gv, df_phonghub=df_phonghub
                )
                df_dv_clean.loc[mask, "NguoiDuyetHienTai"] = _strip_dot_zero_text(ma_dau_chuoi_gt)

                _save_luu_giaoviec(p_luu, df_kl_clean, df_dv_clean)
                st.success(f"Đã giao tiếp đầu việc {ma_chon} cho chủ trì {_lay_ten_can_bo(chutri_gt_c, df_cb_gv=df_cb_gv, nv_labels=nv_labels)}.")
                st.rerun()

    can_xu_ly_status = trang_thai_cur in [
        "Đã giao (Chờ thực hiện)",
        "Đang xử lý",
        "Trả lại kết quả",
    ]
    if can_xu_ly_status and _co_quyen_xu_ly_dau_viec(
        row_v, active_manv, current_role=current_role
    ):
        with st.container(border=True):
            st.markdown("#### 🛠️ Xử lý giao việc, Tham khảo Checklist, Đính kèm sản phẩm & Trình kết quả")
            _hien_thi_checklist_huong_dan(
                row_v.get("LinkChecklist", ""),
                ma_viec=ma_chon,
                prefix_key=f"xuly_{safe_ma}",
                base_dir=base_dir,
                active_data_dir=active_data_dir,
                expanded_default=True,
            )

            steps_preview_kq = _phan_giai_chuoi_phe_duyet(row_v, df_cb_gv=df_cb_gv, df_phonghub=df_phonghub)
            phong_dv_v = _strip_dot_zero_text(row_v.get("PhongNhan", ""))
            tp_dv_list, _, _ = _lay_lanh_dao_theo_phonghub(df_phonghub, df_cb_gv, phong_dv_v)
            default_tp_dv = next((_norm_manv_id(m) for m in tp_dv_list if _norm_manv_id(m) in nv_opts), "")

            if steps_preview_kq:
                st.caption(
                    "📌 Khi bấm **Trình duyệt kết quả công việc**, hệ thống sẽ trình theo đúng thứ tự chuỗi duyệt bắt đầu từ **Bước 1**: "
                    + " → ".join(_lay_ten_can_bo(s["ma_nv"], df_cb_gv=df_cb_gv, nv_labels=nv_labels) for s in steps_preview_kq)
                )
            elif is_regular_task:
                st.caption(
                    "📌 **Giao việc thường xuyên:** Không gán cứng chuỗi mặc định. Bạn có thể chọn người phê duyệt bước đầu "
                    "(như **PTP** để rà soát hoặc **TP/PGĐPT/GĐ**); nếu để trống thì mặc định trình cấp **TP** của phòng."
                )

            with st.form(key=f"gv_form_xuly_{safe_ma}"):
                what_xl = st.text_area(
                    "Cụ thể hóa / Cập nhật What",
                    value=row_v.get("What_CuTheHoa") or row_v.get("What_Chuan") or "",
                    height=95,
                )
                where_xl = st.text_area(
                    "Cụ thể hóa / Cập nhật Where (Phạm vi / Đơn vị / Hệ thống)",
                    value=row_v.get("Where_CuTheHoa") or row_v.get("Where_Chuan") or "",
                    height=85,
                )
                how_xl = st.text_area(
                    "Cụ thể hóa / Cập nhật How (Các bước triển khai)",
                    value=row_v.get("How_CuTheHoa") or row_v.get("How_Chuan") or "",
                    height=110,
                )
                dien_bien_moi = st.text_area(
                    "Ghi nhận quá trình xử lý / vướng mắc phát sinh",
                    value="",
                    placeholder="Nhập cập nhật tiến độ hoặc nội dung xử lý mới...",
                    height=80,
                )
                ket_qua_moi = st.text_area(
                    "Nội dung / Sản phẩm kết quả thực hiện",
                    value=row_v.get("KetQuaThucHien") or "",
                    placeholder="Mô tả kết quả hoàn thành, số liệu, chứng từ hoặc biên bản bàn giao...",
                    height=95,
                )
                uploaded_kq_files = st.file_uploader(
                    "📎 Đính kèm file sản phẩm (Excel, Word, PDF, hình ảnh, văn bản...)",
                    accept_multiple_files=True,
                    key=f"gv_up_kq_{safe_ma}",
                )

                nguoi_duyet_kq_opts = nv_opts or [_norm_manv_id(row_v.get("MaNV_ChuTri", "")) or "1"]
                if steps_preview_kq and steps_preview_kq[0]["ma_nv"] in nguoi_duyet_kq_opts:
                    default_kq_approver = steps_preview_kq[0]["ma_nv"]
                elif is_regular_task and default_tp_dv:
                    default_kq_approver = default_tp_dv
                else:
                    default_kq_approver = _norm_manv_id(row_v.get("NguoiDuyetGiaoViec", ""))
                if default_kq_approver not in nguoi_duyet_kq_opts:
                    default_kq_approver = nguoi_duyet_kq_opts[0]

                if is_regular_task and not steps_preview_kq:
                    trinh_opts = [""] + nguoi_duyet_kq_opts
                    trinh_idx = trinh_opts.index(default_kq_approver) if default_kq_approver in trinh_opts else 0
                    nguoi_duyet_kq_chon = st.selectbox(
                        "Chọn người phê duyệt kết quả (tùy chọn — để trống sẽ mặc định trình cấp TP của phòng)",
                        options=trinh_opts,
                        index=trinh_idx,
                        format_func=lambda x: "-- Mặc định trình cấp TP của phòng --" if x == "" else nv_labels.get(x, x),
                    )
                else:
                    nguoi_duyet_kq_chon = st.selectbox(
                        "Người phê duyệt kết quả Bước 1 (tự động lấy từ chuỗi phê duyệt nếu có)",
                        options=nguoi_duyet_kq_opts,
                        index=nguoi_duyet_kq_opts.index(default_kq_approver),
                        format_func=lambda x: nv_labels.get(x, x),
                    )

                b_xl1, b_xl2 = st.columns(2)
                btn_luu_xl = b_xl1.form_submit_button("💾 Lưu cập nhật xử lý (Đang xử lý)", use_container_width=True)
                btn_trinh_kq = b_xl2.form_submit_button("📤 Trình duyệt kết quả công việc", type="primary", use_container_width=True)

            if btn_luu_xl or btn_trinh_kq:
                now_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                mask = df_dv_clean["MaDauViecHeThong"].astype(str) == ma_chon

                nhat_ky_cu = str(row_v.get("NoiDungXuLy", "") or "").strip()
                nhat_ky_moi = nhat_ky_cu
                if dien_bien_moi.strip():
                    dong_nhat_ky = f"[{now_str} - {my_ten_nv}] {dien_bien_moi.strip()}"
                    nhat_ky_moi = f"{nhat_ky_cu}\n{dong_nhat_ky}".strip() if nhat_ky_cu else dong_nhat_ky

                file_dinh_kem_moi = _luu_danh_sach_file_dinh_kem(
                    base_dir=base_dir,
                    ma_dv=ma_chon,
                    uploaded_files=uploaded_kq_files,
                    existing_paths_str=row_v.get("FileDinhKemKetQua", ""),
                )

                df_dv_clean.loc[mask, "What_CuTheHoa"] = _chuan_hoa_gach_dau_dong(what_xl, 4)
                df_dv_clean.loc[mask, "Where_CuTheHoa"] = _chuan_hoa_gach_dau_dong(where_xl, 3)
                df_dv_clean.loc[mask, "How_CuTheHoa"] = _chuan_hoa_gach_dau_dong(how_xl, 6)
                df_dv_clean.loc[mask, "NoiDungXuLy"] = nhat_ky_moi
                df_dv_clean.loc[mask, "KetQuaThucHien"] = ket_qua_moi.strip()
                df_dv_clean.loc[mask, "FileDinhKemKetQua"] = file_dinh_kem_moi

                if btn_trinh_kq:
                    if not ket_qua_moi.strip() and not file_dinh_kem_moi.strip():
                        st.warning("Vui lòng nhập Nội dung kết quả hoặc đính kèm file sản phẩm trước khi trình duyệt.")
                    else:
                        if steps_preview_kq:
                            nguoi_duyet_kq_buoc1 = _strip_dot_zero_text(steps_preview_kq[0]["ma_nv"])
                        else:
                            chosen_or_tp = _strip_dot_zero_text(nguoi_duyet_kq_chon) or default_tp_dv or nguoi_duyet_kq_opts[0]
                            nguoi_duyet_kq_buoc1 = chosen_or_tp
                            df_dv_clean.loc[mask, "LuongDuyet"] = nguoi_duyet_kq_buoc1
                            df_dv_clean.loc[mask, "ChuoiPheDuyetDichDanh"] = nguoi_duyet_kq_buoc1

                        dong_trinh = (
                            f"[{now_str} - {my_ten_nv}] Trình duyệt kết quả -> "
                            f"Bước 1: {_lay_ten_can_bo(nguoi_duyet_kq_buoc1, df_cb_gv=df_cb_gv, nv_labels=nv_labels)}"
                        )
                        nhat_ky_sau_trinh = f"{nhat_ky_moi}\n{dong_trinh}".strip() if nhat_ky_moi else dong_trinh

                        df_dv_clean.loc[mask, "TrangThaiViec"] = "Chờ phê duyệt kết quả"
                        df_dv_clean.loc[mask, "NguoiTrinhKetQua"] = actor_id
                        df_dv_clean.loc[mask, "ThoiGianTrinhKetQua"] = now_str
                        df_dv_clean.loc[mask, "NguoiDuyetHienTai"] = nguoi_duyet_kq_buoc1
                        df_dv_clean.loc[mask, "NoiDungXuLy"] = nhat_ky_sau_trinh
                        _save_luu_giaoviec(p_luu, df_kl_clean, df_dv_clean)
                        st.success(
                            f"Đã trình kết quả đầu việc {ma_chon} -> "
                            f"Bước 1: {_lay_ten_can_bo(nguoi_duyet_kq_buoc1, df_cb_gv=df_cb_gv, nv_labels=nv_labels)}."
                        )
                        st.rerun()
                else:
                    df_dv_clean.loc[mask, "TrangThaiViec"] = "Đang xử lý"
                    _save_luu_giaoviec(p_luu, df_kl_clean, df_dv_clean)
                    st.success(f"Đã cập nhật tiến độ xử lý & file đính kèm cho đầu việc {ma_chon}.")
                    st.rerun()

    if trang_thai_cur == "Chờ phê duyệt giao việc":
        with st.container(border=True):
            st.markdown("#### ✅ Phê duyệt công việc giao")
            tong_buoc = max(len(chuoi_steps_resolved), 1)
            nguoi_duyet_hien_tai_ten = (
                _lay_ten_can_bo(nguoi_duyet_hien_tai_ma, df_cb_gv=df_cb_gv, nv_labels=nv_labels)
                or "Chưa gán"
            )
            st.caption(
                f"Bước hiện tại: **Bước {step_idx_cur + 1}/{tong_buoc}** — "
                f"Người duyệt nấc hiện tại: **{nguoi_duyet_hien_tai_ten}** "
                f"| Người đăng nhập: **{my_ten_nv}** (`{active_manv or '—'}`)"
            )

            if not co_quyen_duyet_nc:
                st.warning(
                    "Tài khoản đang đăng nhập không phải người duyệt nấc hiện tại theo chuỗi phê duyệt "
                    f"(Đang chờ phê duyệt bởi: **{nguoi_duyet_hien_tai_ten}**)."
                )
            else:
                ly_do_duyet_gv = st.text_input(
                    "Ý kiến / Ghi chú phê duyệt (hoặc lý do trả lại chỉnh sửa giao việc)",
                    value="",
                    placeholder="VD: Đồng ý giao việc theo nội dung và tiến độ đề xuất...",
                    key=f"gv_duyet_gv_note_v2_{safe_ma}",
                ).strip()

                b1, b2 = st.columns(2)
                if b1.button(
                    f"✅ Duyệt công việc giao (Bước {step_idx_cur + 1}/{tong_buoc})",
                    type="primary",
                    use_container_width=True,
                    key=f"gv_btn_approve_step_v2_{safe_ma}",
                ):
                    now_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                    mask = df_dv_clean["MaDauViecHeThong"].astype(str) == ma_chon
                    nhat_ky_cu = str(row_v.get("NoiDungXuLy", "") or "").strip()

                    next_approver = ""
                    if chuoi_steps_resolved and (step_idx_cur + 1 < len(chuoi_steps_resolved)):
                        next_approver = _strip_dot_zero_text(chuoi_steps_resolved[step_idx_cur + 1]["ma_nv"])

                    note_suffix = f" ({ly_do_duyet_gv})" if ly_do_duyet_gv else ""
                    if next_approver:
                        next_ten = _lay_ten_can_bo(next_approver, df_cb_gv=df_cb_gv, nv_labels=nv_labels)
                        dong_duyet_gv = (
                            f"[{now_str} - {my_ten_nv}] Duyệt giao việc Bước {step_idx_cur + 1}/{tong_buoc}"
                            f"{note_suffix} -> Chuyển Bước {step_idx_cur + 2}: {next_ten}"
                        )
                        nhat_ky_moi = f"{nhat_ky_cu}\n{dong_duyet_gv}".strip() if nhat_ky_cu else dong_duyet_gv
                        df_dv_clean.loc[mask, "NguoiDuyetHienTai"] = next_approver
                        df_dv_clean.loc[mask, "NguoiDuyetGiaoViec"] = actor_id
                        df_dv_clean.loc[mask, "NoiDungXuLy"] = nhat_ky_moi
                        _save_luu_giaoviec(p_luu, df_kl_clean, df_dv_clean)
                        st.success(
                            f"Đã duyệt giao việc Bước {step_idx_cur + 1}/{tong_buoc} ({my_ten_nv}) "
                            f"-> Chuyển tiếp Bước {step_idx_cur + 2}: {next_ten}."
                        )
                    else:
                        dong_duyet_gv = (
                            f"[{now_str} - {my_ten_nv}] Phê duyệt hoàn tất giao việc "
                            f"(Bước {step_idx_cur + 1}/{tong_buoc}){note_suffix}"
                        )
                        nhat_ky_moi = f"{nhat_ky_cu}\n{dong_duyet_gv}".strip() if nhat_ky_cu else dong_duyet_gv
                        df_dv_clean.loc[mask, "TrangThaiViec"] = "Đã giao (Chờ thực hiện)"
                        df_dv_clean.loc[mask, "NguoiDuyetHienTai"] = ""
                        df_dv_clean.loc[mask, "NguoiDuyetGiaoViec"] = actor_id
                        df_dv_clean.loc[mask, "ThoiGianDuyetGiaoViec"] = now_str
                        df_dv_clean.loc[mask, "NoiDungXuLy"] = nhat_ky_moi
                        _save_luu_giaoviec(p_luu, df_kl_clean, df_dv_clean)
                        st.success(
                            f"Đã phê duyệt hoàn tất công việc giao {ma_chon} — "
                            "Chuyển trạng thái 'Đã giao (Chờ thực hiện)'!"
                        )
                    st.rerun()

                if b2.button(
                    "↩️ Trả lại chỉnh sửa giao việc",
                    use_container_width=True,
                    key=f"gv_btn_reject_step_v2_{safe_ma}",
                ):
                    now_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                    mask = df_dv_clean["MaDauViecHeThong"].astype(str) == ma_chon
                    chu_tri_dv = _strip_dot_zero_text(row_v.get("MaNV_ChuTri", ""))
                    nhat_ky_cu = str(row_v.get("NoiDungXuLy", "") or "").strip()
                    dong_tra_gv = (
                        f"[{now_str} - {my_ten_nv}] Trả lại chỉnh sửa giao việc "
                        f"(Bước {step_idx_cur + 1}/{tong_buoc}): {ly_do_duyet_gv or 'Cần chỉnh sửa nội dung giao việc'}"
                    )
                    nhat_ky_moi = f"{nhat_ky_cu}\n{dong_tra_gv}".strip() if nhat_ky_cu else dong_tra_gv

                    df_dv_clean.loc[mask, "TrangThaiViec"] = "Trả lại chỉnh sửa giao việc"
                    df_dv_clean.loc[mask, "NguoiDuyetHienTai"] = chu_tri_dv
                    df_dv_clean.loc[mask, "NoiDungXuLy"] = nhat_ky_moi
                    _save_luu_giaoviec(p_luu, df_kl_clean, df_dv_clean)
                    st.warning(f"Đã trả lại {ma_chon} để chỉnh sửa nội dung giao việc.")
                    st.rerun()

    if trang_thai_cur == "Chờ phê duyệt kết quả":
        with st.container(border=True):
            st.markdown("#### 🏁 Phê duyệt kết quả công việc")
            tong_buoc_kq = max(len(chuoi_steps_resolved), 1)
            nguoi_duyet_kq_ten = (
                _lay_ten_can_bo(nguoi_duyet_hien_tai_ma, df_cb_gv=df_cb_gv, nv_labels=nv_labels)
                or "Chưa gán"
            )
            st.caption(
                f"Bước hiện tại: **Bước {step_idx_cur + 1}/{tong_buoc_kq}** — "
                f"Người duyệt nấc hiện tại: **{nguoi_duyet_kq_ten}** | "
                f"Người đăng nhập: **{my_ten_nv}** (`{active_manv or '—'}`)"
            )

            _hien_thi_va_doc_file_dinh_kem(
                row_v.get("FileDinhKemKetQua", ""),
                prefix_key=f"approve_{safe_ma}",
            )

            score_cfg = _xac_dinh_chuc_danh_va_quyen_cham_diem(
                row_v,
                active_manv,
                current_user=current_user,
                current_role=current_role,
                df_cb_gv=df_cb_gv,
                df_phonghub=df_phonghub,
            )
            can_score = bool(score_cfg["can_score"])
            score_tag = score_cfg["tag"]

            st.caption(f"🎯 {score_cfg['ly_do']}")

            sc1, sc2, sc3 = st.columns(3)
            if can_score and score_tag in ("TP", "PGD", "GD"):
                def _init_sc_val(field_prefix):
                    iv = _to_int_or_none(row_v.get(f"{field_prefix}_{score_tag}", ""))
                    return int(iv) if iv is not None else 80

                val_td = int(
                    sc1.number_input(
                        "Tiến độ",
                        min_value=0,
                        max_value=100,
                        step=1,
                        value=_init_sc_val("TienDo"),
                        disabled=False,
                        key=f"gv_3c_td_{score_tag}_{safe_ma}_v2",
                    )
                )
                val_cl = int(
                    sc2.number_input(
                        "Chất lượng",
                        min_value=0,
                        max_value=100,
                        step=1,
                        value=_init_sc_val("ChatLuong"),
                        disabled=False,
                        key=f"gv_3c_cl_{score_tag}_{safe_ma}_v2",
                    )
                )
                val_ph = int(
                    sc3.number_input(
                        "Phối hợp",
                        min_value=0,
                        max_value=100,
                        step=1,
                        value=_init_sc_val("PhoiHop"),
                        disabled=False,
                        key=f"gv_3c_ph_{score_tag}_{safe_ma}_v2",
                    )
                )
            else:
                val_td = None
                val_cl = None
                val_ph = None
                sc1.number_input("Tiến độ", min_value=0, max_value=100, step=1, value=0, disabled=True, key=f"gv_3c_td_dis_{safe_ma}_v2")
                sc2.number_input("Chất lượng", min_value=0, max_value=100, step=1, value=0, disabled=True, key=f"gv_3c_cl_dis_{safe_ma}_v2")
                sc3.number_input("Phối hợp", min_value=0, max_value=100, step=1, value=0, disabled=True, key=f"gv_3c_ph_dis_{safe_ma}_v2")

            next_approver_kq = ""
            can_finalize_here = True
            if is_regular_task:
                can_finalize_here = _co_quyen_chot_hoan_thanh_thuong_xuyen(
                    active_manv, current_role=current_role, df_cb_gv=df_cb_gv
                )
                remaining_in_chain = [
                    _strip_dot_zero_text(s["ma_nv"])
                    for s in chuoi_steps_resolved[step_idx_cur + 1 :]
                    if _strip_dot_zero_text(s["ma_nv"]) and _norm_manv_id(s["ma_nv"]) != _norm_manv_id(active_manv)
                ]
                cand_next_opts = [
                    m for m in nv_opts
                    if _norm_manv_id(m) != _norm_manv_id(active_manv)
                ]
                ordered_next_opts = remaining_in_chain + [m for m in cand_next_opts if m not in remaining_in_chain]

                if can_finalize_here:
                    sel_next_opts = [""] + ordered_next_opts
                    picked_next = st.selectbox(
                        "Người phê duyệt kết quả tiếp theo (tùy chọn — để trống = người duyệt hiện tại chốt Hoàn thành)",
                        options=sel_next_opts,
                        index=0,
                        format_func=lambda x: FINAL_APPROVER_OPTION if x == "" else nv_labels.get(x, x),
                        key=f"gv_kq_next_reg_{safe_ma}_v2",
                    )
                    next_approver_kq = _strip_dot_zero_text(picked_next)
                else:
                    st.warning(
                        "Theo quy định của TT đối với giao việc thường xuyên, **PTP không được phê duyệt hoàn thành** "
                        "(cấp duyệt hoàn thành thấp nhất là **TP**). Vui lòng chọn người phê duyệt tiếp theo (tối thiểu cấp **TP**)."
                    )
                    if ordered_next_opts:
                        picked_next = st.selectbox(
                            "Chọn người phê duyệt tiếp theo (bắt buộc với PTP)",
                            options=ordered_next_opts,
                            index=0,
                            format_func=lambda x: nv_labels.get(x, x),
                            key=f"gv_kq_next_ptp_{safe_ma}_v2",
                        )
                        next_approver_kq = _strip_dot_zero_text(picked_next)
                    else:
                        next_approver_kq = ""
            else:
                if chuoi_steps_resolved and (step_idx_cur + 1 < len(chuoi_steps_resolved)):
                    next_approver_kq = _strip_dot_zero_text(chuoi_steps_resolved[step_idx_cur + 1]["ma_nv"])

            nhan_xet_kq = st.text_input(
                "Ý kiến / Ghi chú phê duyệt kết quả",
                value="",
                placeholder="Nhập nhận xét duyệt kết quả hoặc lý do trả lại...",
                key=f"gv_kq_comment_input_{safe_ma}_v2",
            ).strip()

            if not co_quyen_duyet_nc:
                st.warning(
                    "Tài khoản đang đăng nhập không phải người duyệt nấc hiện tại theo chuỗi phê duyệt "
                    f"(Đang chờ phê duyệt bởi: **{nguoi_duyet_kq_ten}**)."
                )
            else:
                bk1, bk2 = st.columns(2)
                if bk1.button(
                    f"✅ Phê duyệt kết quả (Bước {step_idx_cur + 1}/{tong_buoc_kq})",
                    type="primary",
                    use_container_width=True,
                    key=f"gv_btn_approve_kq_{safe_ma}_v2",
                ):
                    if is_regular_task and not next_approver_kq and not can_finalize_here:
                        st.error(
                            "Theo quy định TT, PTP không được chốt Hoàn thành giao việc thường xuyên; "
                            "cấp duyệt hoàn thành thấp nhất là TP."
                        )
                    else:
                        now_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                        mask = df_dv_clean["MaDauViecHeThong"].astype(str) == ma_chon
                        nhat_ky_cu = str(row_v.get("NoiDungXuLy", "") or "").strip()

                        score_txt = ""
                        if can_score and score_tag in ("TP", "PGD", "GD") and val_td is not None:
                            df_dv_clean.loc[mask, f"TienDo_{score_tag}"] = str(int(val_td))
                            df_dv_clean.loc[mask, f"ChatLuong_{score_tag}"] = str(int(val_cl))
                            df_dv_clean.loc[mask, f"PhoiHop_{score_tag}"] = str(int(val_ph))
                            score_txt = (
                                f" | Điểm {score_tag}: Tiến độ={int(val_td)}, "
                                f"Chất lượng={int(val_cl)}, Phối hợp={int(val_ph)}"
                            )

                        if next_approver_kq:
                            next_kq_ten = _lay_ten_can_bo(next_approver_kq, df_cb_gv=df_cb_gv, nv_labels=nv_labels)
                            dong_duyet = (
                                f"[{now_str} - {my_ten_nv}] Duyệt kết quả Bước {step_idx_cur + 1}/{tong_buoc_kq}: "
                                f"{nhan_xet_kq or 'Đạt yêu cầu'}{score_txt} -> Chuyển {next_kq_ten}"
                            )
                            nhat_ky_moi = f"{nhat_ky_cu}\n{dong_duyet}".strip() if nhat_ky_cu else dong_duyet

                            existing_ids = [_strip_dot_zero_text(s["ma_nv"]) for s in chuoi_steps_resolved[: step_idx_cur + 1] if _strip_dot_zero_text(s["ma_nv"])]
                            if _norm_manv_id(actor_id) and _norm_manv_id(actor_id) not in existing_ids:
                                existing_ids.append(_norm_manv_id(actor_id))
                            if _norm_manv_id(next_approver_kq) not in existing_ids:
                                existing_ids.append(_norm_manv_id(next_approver_kq))
                            updated_chain_str = " -> ".join(existing_ids)

                            df_dv_clean.loc[mask, "LuongDuyet"] = updated_chain_str
                            df_dv_clean.loc[mask, "ChuoiPheDuyetDichDanh"] = updated_chain_str
                            df_dv_clean.loc[mask, "NguoiDuyetHienTai"] = next_approver_kq
                            df_dv_clean.loc[mask, "NoiDungXuLy"] = nhat_ky_moi
                            _save_luu_giaoviec(p_luu, df_kl_clean, df_dv_clean)
                            st.success(
                                f"Đã duyệt kết quả Bước {step_idx_cur + 1}/{tong_buoc_kq}{score_txt} "
                                f"-> Chuyển tiếp tới **{next_kq_ten}**."
                            )
                        else:
                            dong_duyet = (
                                f"[{now_str} - {my_ten_nv}] Phê duyệt hoàn tất kết quả (Người duyệt cuối cùng): "
                                f"{nhan_xet_kq or 'Đạt yêu cầu'}{score_txt}"
                            )
                            nhat_ky_moi = f"{nhat_ky_cu}\n{dong_duyet}".strip() if nhat_ky_cu else dong_duyet
                            df_dv_clean.loc[mask, "TrangThaiViec"] = "Hoàn thành"
                            df_dv_clean.loc[mask, "NguoiDuyetHienTai"] = ""
                            df_dv_clean.loc[mask, "NguoiDuyetKetQua"] = actor_id
                            df_dv_clean.loc[mask, "ThoiGianDuyetKetQua"] = now_str
                            df_dv_clean.loc[mask, "NoiDungXuLy"] = nhat_ky_moi
                            _save_luu_giaoviec(p_luu, df_kl_clean, df_dv_clean)
                            st.success(
                                f"Đã phê duyệt hoàn tất kết quả (người duyệt cuối cùng: {my_ten_nv}){score_txt} "
                                f"và chuyển đầu việc {ma_chon} sang trạng thái Hoàn thành!"
                            )
                        st.rerun()

                if bk2.button(
                    "↩️ Trả lại kết quả để làm bổ sung",
                    use_container_width=True,
                    key=f"gv_btn_reject_kq_{safe_ma}_v2",
                ):
                    now_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                    mask = df_dv_clean["MaDauViecHeThong"].astype(str) == ma_chon
                    chu_tri_dv = _strip_dot_zero_text(row_v.get("MaNV_ChuTri", ""))
                    nhat_ky_cu = str(row_v.get("NoiDungXuLy", "") or "").strip()
                    dong_tra = (
                        f"[{now_str} - {my_ten_nv}] Trả lại kết quả (Bước {step_idx_cur + 1}/{tong_buoc_kq}): "
                        f"{nhan_xet_kq or 'Cần bổ sung/chỉnh sửa'}"
                    )
                    nhat_ky_moi = f"{nhat_ky_cu}\n{dong_tra}".strip() if nhat_ky_cu else dong_tra

                    df_dv_clean.loc[mask, "TrangThaiViec"] = "Trả lại kết quả"
                    df_dv_clean.loc[mask, "NguoiDuyetHienTai"] = chu_tri_dv
                    df_dv_clean.loc[mask, "NoiDungXuLy"] = nhat_ky_moi
                    _save_luu_giaoviec(p_luu, df_kl_clean, df_dv_clean)
                    st.warning(f"Đã trả lại kết quả đầu việc {ma_chon} cho chủ trì xử lý bổ sung.")
                    st.rerun()


# ==============================================================================
# === KHỐI 5: DASHBOARD ĐIỀU HÀNH, CHUẨN HÓA 2 CẤP ĐỘ & LỌC NGÀY CHẶT =====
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
        "%Y-%m-%d %H:%M:%S", "%Y-%m-%d %H:%M",
        "%d/%m/%Y %H:%M:%S", "%d/%m/%Y %H:%M", "%d-%m-%Y %H:%M",
        "%Y-%m-%d", "%d/%m/%Y", "%d-%m-%Y",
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
                han_dt = base_dt.replace(hour=hh, minute=mm, second=0) + pd.Timedelta(days=days_add)

    if han_dt is None:
        return "🟢 Bình thường", None, None

    rem_hours = (han_dt - now_dt).total_seconds() / 3600.0
    if rem_hours < 0:
        return "🔴 Quá hạn", han_dt, rem_hours
    if rem_hours <= 24:
        return "🟡 Sắp đến hạn (≤24h)", han_dt, rem_hours
    return "🟢 Bình thường", han_dt, rem_hours


def _tinh_diem_tb_3_tieu_chi(row_obj):
    vals = []
    for prefix in ("TienDo", "ChatLuong", "PhoiHop"):
        sub_scores = []
        for role_tag in ("TP", "PGD", "GD"):
            iv = _to_int_or_none(row_obj.get(f"{prefix}_{role_tag}", ""))
            if iv is not None:
                sub_scores.append(iv)
        if sub_scores:
            vals.append(sum(sub_scores) / len(sub_scores))
    return round(sum(vals) / len(vals), 2) if vals else None


def _xuat_excel_bytes_nhieu_sheet(sheets_dict):
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        for s_name, df_s in sheets_dict.items():
            safe_name = re.sub(r"[\[\]:*?/\\]", "_", str(s_name or "Sheet"))[:31] or "Sheet"
            df_out = df_s if (df_s is not None and not df_s.empty) else pd.DataFrame({"GhiChu": ["Không có dữ liệu"]})
            df_out.to_excel(writer, sheet_name=safe_name, index=False)
    buf.seek(0)
    return buf.getvalue()


def _load_thamso_chuan_hoa_2_cap(base_dir, active_data_dir, df_dm_fallback=None, df_phonghub=None):
    ma_to_ten, alias_to_ma = _build_phonghub_lookup(df_phonghub)
    path_ts = _tim_file_thamso_giaoviec(
        base_dir=base_dir,
        active_data_dir=active_data_dir,
        candidates=[
            "Thamso_danhmuc_congviec.xlsx",
            "thamso_danhmuc_congviec.xlsx",
            "DanhMuc_CongViec.xlsx",
        ],
        prefer_params_first=True,
    )

    df_c1 = pd.DataFrame(columns=["MaCV_C1", "TenCV_C1", "PhongQL_C1", "TenPhongQL_C1"])
    df_c2_raw = pd.DataFrame()
    source_label = ""

    if path_ts and os.path.exists(path_ts):
        source_label = path_ts
        try:
            ext = os.path.splitext(path_ts)[1].lower()
            engine = "xlrd" if ext == ".xls" else "openpyxl"
            xls = pd.ExcelFile(path_ts, engine=engine)
            sheet_c1 = next((s for s in xls.sheet_names if "c1" in s.lower() and "danhmuc" in s.lower()), None)
            if not sheet_c1:
                sheet_c1 = next((s for s in xls.sheet_names if "cap1" in s.lower() or "c1" in s.lower()), None)
            if sheet_c1:
                raw_c1 = pd.read_excel(xls, sheet_name=sheet_c1, dtype=str).dropna(how="all")
                rows_c1 = []
                for i, r in raw_c1.iterrows():
                    ma_1 = _strip_dot_zero_text(_lay_gia_tri_dong_thamso(r, ["MaCV_C1", "MaCV", "MaDanhMuc", "Ma"], f"C1_{i+1}"))
                    ten_1 = _lay_gia_tri_dong_thamso(r, ["TenCV_C1", "TenCV", "TenDanhMuc", "NoiDung", "Ten"], ma_1)
                    p_1 = _strip_dot_zero_text(_lay_gia_tri_dong_thamso(r, ["Phongql", "PhongQL", "PhongNhan", "Maphonghub", "Phong"], ""))
                    ma_p1, ten_p1 = _map_phong_ve_phonghub(p_1, ma_to_ten, alias_to_ma)
                    rows_c1.append({"MaCV_C1": ma_1, "TenCV_C1": ten_1, "PhongQL_C1": ma_p1, "TenPhongQL_C1": ten_p1})
                df_c1 = pd.DataFrame(rows_c1)

            sheet_c2 = next((s for s in xls.sheet_names if "danhmuc_c2_webapp" in s.lower()), None)
            if not sheet_c2:
                sheet_c2 = next((s for s in xls.sheet_names if "c2" in s.lower()), None)
            if sheet_c2:
                df_c2_raw = pd.read_excel(xls, sheet_name=sheet_c2, dtype=str).dropna(how="all")
        except Exception:
            df_c2_raw = pd.DataFrame()

    if df_c2_raw.empty and df_dm_fallback is not None and not df_dm_fallback.empty:
        df_c2_raw = df_dm_fallback.copy()
        if not source_label:
            source_label = "Danh mục C2 hiện hành"

    rows_c2 = []
    if df_c2_raw is not None and not df_c2_raw.empty:
        for i, r in df_c2_raw.iterrows():
            ma_2, ten_2, p_2 = _xay_dung_ma_ten_va_phongql_c2(r, fallback_key=str(i + 1))
            ma_1 = _strip_dot_zero_text(_lay_gia_tri_dong_thamso(r, ["MaCV_C1", "MaCha", "MaNhom", "Ma_C1"], ""))
            ten_1 = _lay_gia_tri_dong_thamso(r, ["TenCV_C1", "TenCha", "TenNhom", "Ten_C1"], "")
            ma_p2, ten_p2 = _map_phong_ve_phonghub(p_2, ma_to_ten, alias_to_ma)
            rows_c2.append({
                "MaCV_C2": ma_2,
                "TenCV_C2": ten_2,
                "MaCV_C1": ma_1,
                "TenCV_C1": ten_1,
                "PhongQL_C2": ma_p2,
                "TenPhongQL_C2": ten_p2,
            })
    df_c2 = pd.DataFrame(rows_c2, columns=["MaCV_C2", "TenCV_C2", "MaCV_C1", "TenCV_C1", "PhongQL_C2", "TenPhongQL_C2"])
    return df_c1, df_c2, source_label


def _render_bao_cao_chuan_hoa_2_cap(
    df_dv_scope, base_dir, active_data_dir, df_dm_fallback, df_phonghub, ma_to_ten, alias_to_ma
):
    st.markdown("### 📐 Báo cáo chuẩn hóa công việc thường xuyên 2 cấp độ (Cấp 1 & Cấp 2)")
    st.caption(
        "Đối chiếu **toàn bộ danh mục chuẩn hóa Cấp 1 & Cấp 2 của phòng** (không phụ thuộc đã giao hay chưa) "
        "với số lần đã giao thực tế trên `DauViec` theo `MaDanhMucChuan` / `NguonTao`."
    )

    df_c1, df_c2, ts_src = _load_thamso_chuan_hoa_2_cap(
        base_dir=base_dir,
        active_data_dir=active_data_dir,
        df_dm_fallback=df_dm_fallback,
        df_phonghub=df_phonghub,
    )
    if ts_src:
        st.caption(f"📁 Nguồn tham số chuẩn hóa: `{ts_src}`")

    if df_c2.empty:
        st.info("Chưa có bảng tham số công việc chuẩn hóa Cấp 2 để đối chiếu.")
        return

    dv_count_by_ma = {}
    dv_done_by_ma = {}
    if df_dv_scope is not None and not df_dv_scope.empty:
        for _, rv in df_dv_scope.iterrows():
            ma_dm_v = _strip_dot_zero_text(rv.get("MaDanhMucChuan", "")).upper()
            if not ma_dm_v:
                m_nt = re.search(r"\b(C2[_-]?[A-Z0-9._-]+)\b", str(rv.get("NguonTao", "") or ""), re.IGNORECASE)
                if m_nt:
                    ma_dm_v = m_nt.group(1).upper()
            if not ma_dm_v:
                continue
            dv_count_by_ma[ma_dm_v] = dv_count_by_ma.get(ma_dm_v, 0) + 1
            if str(rv.get("TrangThaiViec", "") or "").strip() == "Hoàn thành":
                dv_done_by_ma[ma_dm_v] = dv_done_by_ma.get(ma_dm_v, 0) + 1

    c1_name_map = {}
    if not df_c1.empty:
        for _, r1 in df_c1.iterrows():
            k1 = str(r1.get("MaCV_C1", "") or "").strip().upper()
            if k1:
                c1_name_map[k1] = str(r1.get("TenCV_C1", "") or k1).strip()

    rows_cmp = []
    for _, r2 in df_c2.iterrows():
        ma2 = str(r2.get("MaCV_C2", "") or "").strip()
        ten2 = str(r2.get("TenCV_C2", "") or ma2).strip()
        ma1 = str(r2.get("MaCV_C1", "") or "").strip()
        ten1 = str(r2.get("TenCV_C1", "") or "").strip() or c1_name_map.get(ma1.upper(), ma1 or "Chưa phân nhóm Cấp 1")
        p_ma = str(r2.get("PhongQL_C2", "") or "CHUA_RO").strip()
        p_ten = str(r2.get("TenPhongQL_C2", "") or "Chưa rõ phòng").strip()

        so_lan_giao = dv_count_by_ma.get(ma2.upper(), 0)
        so_lan_ht = dv_done_by_ma.get(ma2.upper(), 0)
        rows_cmp.append({
            "MaPhongHUB": p_ma,
            "PhongHUB": p_ten,
            "MaCV_C1": ma1 or "—",
            "CongViec_Cap1": ten1,
            "MaCV_C2": ma2,
            "CongViec_Cap2": ten2,
            "SoLanDaGiao": so_lan_giao,
            "SoLanHoanThanh": so_lan_ht,
            "TrangThaiDoiChieu": "Đã triển khai" if so_lan_giao > 0 else "Chưa giao",
        })

    df_cmp = pd.DataFrame(rows_cmp)

    fc1, fc2, fc3 = st.columns(3)
    p_opts = ["Tất cả"] + sorted(df_cmp["PhongHUB"].unique().tolist())
    p_sel = fc1.selectbox("Lọc theo Phòng / HUB (chuẩn PhongHUB):", p_opts, key="rep_2c_phong")
    c1_opts = ["Tất cả"] + sorted(df_cmp["CongViec_Cap1"].unique().tolist())
    c1_sel = fc2.selectbox("Lọc theo Công việc Cấp 1:", c1_opts, key="rep_2c_c1")
    st_opts = ["Tất cả", "Đã triển khai", "Chưa giao"]
    st_sel = fc3.selectbox("Trạng thái đối chiếu:", st_opts, key="rep_2c_status")

    df_cmp_f = df_cmp.copy()
    if p_sel != "Tất cả":
        df_cmp_f = df_cmp_f[df_cmp_f["PhongHUB"] == p_sel]
    if c1_sel != "Tất cả":
        df_cmp_f = df_cmp_f[df_cmp_f["CongViec_Cap1"] == c1_sel]
    if st_sel != "Tất cả":
        df_cmp_f = df_cmp_f[df_cmp_f["TrangThaiDoiChieu"] == st_sel]

    m1, m2, m3, m4 = st.columns(4)
    m1.metric("Tổng CV Cấp 2 chuẩn hóa", len(df_cmp_f))
    m2.metric("Đã triển khai", int((df_cmp_f["SoLanDaGiao"] > 0).sum()))
    m3.metric("Chưa giao", int((df_cmp_f["SoLanDaGiao"] == 0).sum()))
    m4.metric("Tổng lượt đã giao", int(df_cmp_f["SoLanDaGiao"].sum()))

    df_c1_agg = (
        df_cmp_f.groupby(["PhongHUB", "CongViec_Cap1"], as_index=False)
        .agg(
            SoCV_Cap2=("MaCV_C2", "count"),
            SoCV_DaGiao=("SoLanDaGiao", lambda s: int((s > 0).sum())),
            TongLuotGiao=("SoLanDaGiao", "sum"),
            TongHoanThanh=("SoLanHoanThanh", "sum"),
        )
    )
    st.markdown("**Tổng hợp theo Cấp 1 (tổng quát)**")
    st.dataframe(df_c1_agg, use_container_width=True, hide_index=True)

    st.markdown("**Chi tiết đối chiếu Cấp 2 (cụ thể)**")
    st.dataframe(df_cmp_f, use_container_width=True, hide_index=True)

    xlsx_2c = _xuat_excel_bytes_nhieu_sheet({
        "TongHop_Cap1": df_c1_agg,
        "DoiChieu_Cap2": df_cmp_f,
    })
    st.download_button(
        "⬇️ Xuất Excel Báo cáo chuẩn hóa 2 cấp độ",
        data=xlsx_2c,
        file_name=f"BaoCao_ChuanHoa_2Cap_{datetime.now().strftime('%Y%m%d_%H%M')}.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        key="dl_rep_2c_xlsx",
    )


def _render_dashboard_dieu_hanh(
    df_dv, nv_labels, df_cb_gv=None, df_phonghub=None,
    base_dir="", active_data_dir="", df_dm_fallback=None,
):
    st.markdown("## 📊 Dashboard Điều hành Giao việc & Chấm điểm 3 Tiêu chí")
    if df_dv is None or df_dv.empty:
        st.info("Chưa có dữ liệu đầu việc để lập báo cáo.")
        return

    df_d = _chuan_hoa_df_chuoi(df_dv, _DV_TEXT_COLS).copy()
    ma_to_ten, alias_to_ma = _build_phonghub_lookup(df_phonghub)

    mapped_p = df_d["PhongNhan"].apply(lambda v: _map_phong_ve_phonghub(v, ma_to_ten, alias_to_ma))
    df_d["_MA_PHONG_HUB"] = [x[0] for x in mapped_p]
    df_d["_TEN_PHONG_HUB"] = [x[1] for x in mapped_p]
    df_d["_MA_TT"] = df_d["_MA_PHONG_HUB"].apply(lambda p: _suy_ra_tt_tu_phong(p, df_cb_gv=df_cb_gv))

    df_d["_NGAY_GIAO"] = df_d.apply(
        lambda r: _parse_date_only_strict(r.get("ThoiGianDuyetGiaoViec", "")) or _parse_date_only_strict(r.get("NgayTao", "")),
        axis=1,
    )
    df_d["_NGAY_DUYET_HT"] = df_d["ThoiGianDuyetKetQua"].apply(_parse_date_only_strict)

    now_dt = datetime.now()
    warn_info = df_d.apply(
        lambda r: _phan_tich_han_canh_bao(
            r.get("HanHoanThanh", ""), r.get("NgayTao", ""), r.get("TrangThaiViec", ""), ref_dt=now_dt
        ),
        axis=1,
    )
    df_d["_CANH_BAO_HAN"] = [x[0] for x in warn_info]
    df_d["_DIEM_TB_3TC"] = df_d.apply(_tinh_diem_tb_3_tieu_chi, axis=1)
    df_d["_DIEM_DINH_GIA_NUM"] = df_d.apply(
        lambda r: _to_int_or_none(r.get("ĐieminhGia"))
        if _to_int_or_none(r.get("ĐieminhGia")) is not None
        else (_to_int_or_none(r.get("DiemDinhGia")) or 0),
        axis=1,
    )

    with st.expander("🎛️ Bộ lọc báo cáo (TT / Phòng HUB / Lọc ngày chặt)", expanded=True):
        b1, b2, b3 = st.columns(3)
        tt_opts = ["Tất cả"] + sorted([x for x in df_d["_MA_TT"].unique() if x and x != "CHUA_RO_TT"])
        tt_sel = b1.selectbox("Lọc theo Trung tâm (TT):", tt_opts, key="dash_tt_sel")

        df_p_cand = df_d[df_d["_MA_TT"] == tt_sel] if tt_sel != "Tất cả" else df_d
        p_opts = ["Tất cả"] + sorted(df_p_cand["_TEN_PHONG_HUB"].unique().tolist())
        p_sel = b2.selectbox("Lọc theo Phòng / HUB (chuẩn PhongHUB):", p_opts, key="dash_phong_sel")

        st_sel = b3.selectbox(
            "Lọc theo Trạng thái:",
            ["Tất cả", "Chờ phê duyệt giao việc", "Đã giao (Chờ thực hiện)", "Đang xử lý", "Chờ phê duyệt kết quả", "Hoàn thành", "Trả lại chỉnh sửa giao việc", "Trả lại kết quả", "Đã hủy"],
            key="dash_status_sel",
        )

        d1, d2, d3, d4 = st.columns(4)
        bat_loc_ngay_giao = d1.checkbox("Bật lọc Ngày giao việc", value=False, key="dash_flt_ngay_giao")
        tu_ngay_giao = d2.date_input("Từ ngày giao", value=date.today().replace(day=1), key="dash_from_giao")
        den_ngay_giao = d3.date_input("Đến ngày giao", value=date.today(), key="dash_to_giao")
        bat_loc_ngay_ht = d4.checkbox("Bật lọc Ngày duyệt HT", value=False, key="dash_flt_ngay_ht")

        h1, h2 = st.columns(2)
        tu_ngay_ht = h1.date_input("Từ ngày duyệt HT", value=date.today().replace(day=1), key="dash_from_ht")
        den_ngay_ht = h2.date_input("Đến ngày duyệt HT", value=date.today(), key="dash_to_ht")

    df_f = df_d.copy()
    if tt_sel != "Tất cả":
        df_f = df_f[df_f["_MA_TT"] == tt_sel]
    if p_sel != "Tất cả":
        df_f = df_f[df_f["_TEN_PHONG_HUB"] == p_sel]
    if st_sel != "Tất cả":
        df_f = df_f[df_f["TrangThaiViec"] == st_sel]

    if bat_loc_ngay_giao:
        df_f = df_f[
            df_f["_NGAY_GIAO"].notna()
            & (df_f["_NGAY_GIAO"] >= tu_ngay_giao)
            & (df_f["_NGAY_GIAO"] <= den_ngay_giao)
        ]

    if bat_loc_ngay_ht:
        df_f = df_f[
            df_f["_NGAY_DUYET_HT"].notna()
            & (df_f["_NGAY_DUYET_HT"] >= tu_ngay_ht)
            & (df_f["_NGAY_DUYET_HT"] <= den_ngay_ht)
        ]

    k1, k2, k3, k4, k5 = st.columns(5)
    k1.metric("Tổng đầu việc", len(df_f))
    k2.metric("Hoàn thành", int((df_f["TrangThaiViec"] == "Hoàn thành").sum()))
    k3.metric("Quá hạn", int((df_f["_CANH_BAO_HAN"] == "🔴 Quá hạn").sum()))
    k4.metric("Sắp đến hạn (≤24h)", int((df_f["_CANH_BAO_HAN"] == "🟡 Sắp đến hạn (≤24h)").sum()))
    tb_scores = [x for x in df_f["_DIEM_TB_3TC"].tolist() if x is not None]
    k5.metric("ĐTB 3 tiêu chí", f"{sum(tb_scores)/len(tb_scores):.2f}" if tb_scores else "—")

    tab_ov, tab_2c, tab_cb, tab_p = st.tabs([
        "📋 Danh sách & Cảnh báo hạn",
        "📐 Chuẩn hóa 2 cấp độ (C1/C2)",
        "👤 Tổng hợp theo Cán bộ",
        "🏢 Tổng hợp theo Phòng / HUB",
    ])

    with tab_ov:
        cols_show = [
            c for c in [
                "MaDauViecHeThong", "MaDanhMucChuan", "TieuDeViec", "_TEN_PHONG_HUB",
                "MaNV_ChuTri", "CapDoDinhGia", "_DIEM_DINH_GIA_NUM", "HanHoanThanh",
                "_CANH_BAO_HAN", "TrangThaiViec", "_DIEM_TB_3TC",
            ] if c in df_f.columns
        ]
        df_show = df_f[cols_show].copy()
        if "MaNV_ChuTri" in df_show.columns:
            df_show["MaNV_ChuTri"] = df_show["MaNV_ChuTri"].apply(
                lambda v: _ma_sang_ten_hien_thi(v, df_cb_gv=df_cb_gv, nv_labels=nv_labels)
            )
        df_show = df_show.rename(columns={
            "_TEN_PHONG_HUB": "PhongHUB",
            "_DIEM_DINH_GIA_NUM": "DiemDinhGia",
            "_CANH_BAO_HAN": "CanhBaoHan",
            "_DIEM_TB_3TC": "DiemTB_3TC",
        })
        st.dataframe(df_show, use_container_width=True, hide_index=True)

        xlsx_ov = _xuat_excel_bytes_nhieu_sheet({"DanhSach_DieuHanh": df_show})
        st.download_button(
            "⬇️ Xuất Excel Danh sách điều hành",
            data=xlsx_ov,
            file_name=f"BaoCao_DieuHanh_{datetime.now().strftime('%Y%m%d_%H%M')}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            key="dl_dash_ov",
        )

    with tab_2c:
        _render_bao_cao_chuan_hoa_2_cap(
            df_dv_scope=df_f,
            base_dir=base_dir,
            active_data_dir=active_data_dir,
            df_dm_fallback=df_dm_fallback,
            df_phonghub=df_phonghub,
            ma_to_ten=ma_to_ten,
            alias_to_ma=alias_to_ma,
        )

    with tab_cb:
        if df_f.empty:
            st.info("Không có dữ liệu.")
        else:
            rows_cb = []
            for ma_nv, grp in df_f.groupby(df_f["MaNV_ChuTri"].apply(_norm_manv_id)):
                if not ma_nv:
                    continue
                sc_list = [x for x in grp["_DIEM_TB_3TC"].tolist() if x is not None]
                rows_cb.append({
                    "MaNV": ma_nv,
                    "HoTen": _lay_ten_can_bo(ma_nv, df_cb_gv=df_cb_gv, nv_labels=nv_labels),
                    "SoDauViec": len(grp),
                    "HoanThanh": int((grp["TrangThaiViec"] == "Hoàn thành").sum()),
                    "QuaHan": int((grp["_CANH_BAO_HAN"] == "🔴 Quá hạn").sum()),
                    "TongDiemDinhGia": int(grp["_DIEM_DINH_GIA_NUM"].sum()),
                    "DiemTB_3TC": round(sum(sc_list) / len(sc_list), 2) if sc_list else None,
                })
            st.dataframe(pd.DataFrame(rows_cb), use_container_width=True, hide_index=True)

    with tab_p:
        if df_f.empty:
            st.info("Không có dữ liệu.")
        else:
            rows_p = []
            for p_ten, grp in df_f.groupby("_TEN_PHONG_HUB"):
                sc_list = [x for x in grp["_DIEM_TB_3TC"].tolist() if x is not None]
                rows_p.append({
                    "PhongHUB": p_ten,
                    "SoDauViec": len(grp),
                    "HoanThanh": int((grp["TrangThaiViec"] == "Hoàn thành").sum()),
                    "QuaHan": int((grp["_CANH_BAO_HAN"] == "🔴 Quá hạn").sum()),
                    "TongDiemDinhGia": int(grp["_DIEM_DINH_GIA_NUM"].sum()),
                    "DiemTB_3TC": round(sum(sc_list) / len(sc_list), 2) if sc_list else None,
                })
            st.dataframe(pd.DataFrame(rows_p), use_container_width=True, hide_index=True)


# ==============================================================================
# === KHỐI 6: ĐIỂM VÀO CHÍNH CỦA MODULE (render_module_giaoviec) =============
# ==============================================================================
def render_module_giaoviec(
    base_dir=None,
    active_data_dir=None,
    current_user="System",
    current_manv="",
    current_role="ADMIN",
    staff_options=None,
    staff_labels=None,
    dept_options=None,
    dept_labels=None,
):
    safe_base = base_dir or os.getcwd()
    shared_data_dir, vanban_dir = _ensure_dirs(safe_base)
    data_dir_use = active_data_dir or shared_data_dir
    p_luu = os.path.join(shared_data_dir, "KetLuan_GiaoViec.xlsx")

    path_phonghub = _tim_file_thamso_giaoviec(
        base_dir=safe_base,
        active_data_dir=data_dir_use,
        candidates=["thamso_phonghub.xlsx", "Thamso_phonghub.xlsx"],
        prefer_params_first=True,
    )
    df_phonghub = _load_phonghub_cached(path_phonghub) if path_phonghub else pd.DataFrame(
        columns=["Tenphonghub", "Maphonghub", "TP", "PGĐPT"]
    )
    ma_to_ten, alias_to_ma = _build_phonghub_lookup(df_phonghub)

    path_canbo = _tim_file_thamso_giaoviec(
        base_dir=safe_base,
        active_data_dir=data_dir_use,
        candidates=["Thamso_canbo.xlsx", "thamso_canbo.xlsx"],
        prefer_params_first=True,
    )
    df_cb_gv = None
    if path_canbo and os.path.exists(path_canbo):
        try:
            ext_cb = os.path.splitext(path_canbo)[1].lower()
            eng_cb = "xlrd" if ext_cb == ".xls" else "openpyxl"
            xls_cb = pd.ExcelFile(path_canbo, engine=eng_cb)
            sheet_cb = "Thamso_canbo" if "Thamso_canbo" in xls_cb.sheet_names else xls_cb.sheet_names[0]
            raw_cb = pd.read_excel(xls_cb, sheet_name=sheet_cb, dtype=str).dropna(how="all")
            if not raw_cb.empty:
                df_cb_gv = _chuan_hoa_canbo_4cot(raw_cb, df_phonghub=df_phonghub)
        except Exception:
            df_cb_gv = None

    nv_opts = []
    nv_labels = {}
    if df_cb_gv is not None and not df_cb_gv.empty:
        for _, r_cb in df_cb_gv.iterrows():
            m_cb = _norm_manv_id(r_cb.get("_MA_NV", ""))
            if m_cb and m_cb not in nv_opts:
                nv_opts.append(m_cb)
                nv_labels[m_cb] = str(r_cb.get("_LABEL_GV", "") or m_cb)
    if not nv_opts and staff_options:
        for s_opt in staff_options:
            m_s = _norm_manv_id(s_opt)
            if m_s and m_s not in nv_opts:
                nv_opts.append(m_s)
                nv_labels[m_s] = str((staff_labels or {}).get(s_opt, s_opt))
    if not nv_opts:
        nv_opts = ["NV01"]
        nv_labels = {"NV01": "NV01 — Cán bộ mặc định"}

    phong_opts = []
    phong_labels = {}
    if df_phonghub is not None and not df_phonghub.empty:
        for _, r_ph in df_phonghub.iterrows():
            m_ph = _strip_dot_zero_text(r_ph.get("Maphonghub", ""))
            t_ph = str(r_ph.get("Tenphonghub", "") or m_ph).strip()
            if m_ph and m_ph not in phong_opts:
                phong_opts.append(m_ph)
                phong_labels[m_ph] = f"{m_ph} — {t_ph}" if t_ph != m_ph else m_ph
    if not phong_opts and dept_options:
        for d_opt in dept_options:
            p_c = _strip_dot_zero_text(d_opt)
            if p_c and p_c not in phong_opts:
                phong_opts.append(p_c)
                phong_labels[p_c] = str((dept_labels or {}).get(d_opt, d_opt))
    if not phong_opts:
        phong_opts = ["990"]
        phong_labels = {"990": "990 — Trung tâm"}

    path_dm = _tim_file_thamso_giaoviec(
        base_dir=safe_base,
        active_data_dir=data_dir_use,
        candidates=[
            "Thamso_danhmuc_congviec.xlsx",
            "thamso_danhmuc_congviec.xlsx",
            "DanhMuc_CongViec.xlsx",
        ],
        prefer_params_first=True,
    )
    df_dm, df_pc = _load_daumuc_giaoviec_cached(path_dm) if path_dm else (pd.DataFrame(), pd.DataFrame())

    goi_y_ptp = _goi_y_nhom_canbo_theo_capbac(df_cb_gv, ["PHÓ TRƯỞNG PHÒNG", "PHO TRUONG PHONG", "PTP"])
    goi_y_tp = _goi_y_nhom_canbo_theo_capbac(df_cb_gv, ["TRƯỞNG PHÒNG", "TRUONG PHONG", "TP"])
    goi_y_pgd = _goi_y_nhom_canbo_theo_capbac(df_cb_gv, ["PHÓ GIÁM ĐỐC", "PHO GIAM DOC", "PGĐ", "PGD"])
    goi_y_gd = _goi_y_nhom_canbo_theo_capbac(df_cb_gv, ["GIÁM ĐỐC", "GIAM DOC", "GĐ", "GD"])

    df_kl, df_dv = _load_luu_giaoviec(p_luu)

    st.markdown("## 📝 Quản lý Kết luận & Giao việc")
    mode = st.radio(
        "Chọn chế độ làm việc:",
        [
            "1 - Soạn thảo kết luận",
            "2 - Giao việc",
            "3 - Xem / Giao tiếp / Gia hạn-Hủy / Xử lý / Phê duyệt",
            "4 - Dashboard điều hành",
        ],
        horizontal=True,
        key="gv_main_mode_radio_v2",
    )
    st.markdown("---")

    if mode.startswith("1"):
        _render_che_do_soan_ket_luan(
            df_kl=df_kl,
            p_luu=p_luu,
            vanban_dir=vanban_dir,
            nv_opts=nv_opts,
            nv_labels=nv_labels,
            current_user=current_manv or current_user,
            phong_opts=phong_opts,
            phong_labels=phong_labels,
            df_cb_gv=df_cb_gv,
        )
    elif mode.startswith("2"):
        _render_che_do_giao_viec(
            df_kl=df_kl,
            df_dv=df_dv,
            p_luu=p_luu,
            nv_opts=nv_opts,
            nv_labels=nv_labels,
            phong_opts=phong_opts,
            phong_labels=phong_labels,
            df_cb_gv=df_cb_gv,
            df_phonghub=df_phonghub,
            goi_y_ptp=goi_y_ptp,
            goi_y_tp=goi_y_tp,
            goi_y_pgd=goi_y_pgd,
            goi_y_gd=goi_y_gd,
            df_dm=df_dm,
            df_pc=df_pc,
            dm_source_path=path_dm or "",
        )
    elif mode.startswith("3"):
        _render_danh_sach_va_duyet_viec(
            df_kl=df_kl,
            df_dv=df_dv,
            p_luu=p_luu,
            base_dir=safe_base,
            nv_opts=nv_opts,
            nv_labels=nv_labels,
            phong_opts=phong_opts,
            phong_labels=phong_labels,
            current_manv=current_manv,
            current_user=current_user,
            current_role=current_role,
            df_cb_gv=df_cb_gv,
            df_phonghub=df_phonghub,
            active_data_dir=data_dir_use,
        )
    else:
        _render_dashboard_dieu_hanh(
            df_dv=df_dv,
            nv_labels=nv_labels,
            df_cb_gv=df_cb_gv,
            df_phonghub=df_phonghub,
            base_dir=safe_base,
            active_data_dir=data_dir_use,
            df_dm_fallback=df_dm,
        )