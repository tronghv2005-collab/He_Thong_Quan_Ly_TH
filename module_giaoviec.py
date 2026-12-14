# ==============================================================================
# === KHỐI 1: CẤU HÌNH, ĐỌC/GHI EXCEL & GOOGLE SHEETS, CHUẨN HÓA & PHÂN QUYỀN ===
# ==============================================================================
import json
import os
import re
import time
import uuid
from datetime import date, datetime
import pandas as pd
import streamlit as st


MAX_KETLUAN_ITEMS = 10

_WHAT_DEFAULT_LINES = ["- ", "- ", "- ", "- "]
_WHY_DEFAULT_LINES = ["- ", "- ", "- "]
_WHERE_DEFAULT_LINES = ["- ", "- ", "- "]
_HOW_DEFAULT_LINES = ["- ", "- ", "- ", "- ", "- ", "- "]

_DV_TEXT_COLS = [
    "MaDauViecHeThong", "MaKetLuan", "MaDanhMucChuan", "NguonTao", "KieuGiao",
    "TieuDeViec", "What_Chuan", "What_CuTheHoa", "Why_Chuan", "Why_CuTheHoa",
    "Where_Chuan", "Where_CuTheHoa", "How_Chuan", "How_CuTheHoa",
    "PhongNhan", "MaNV_ChuTri", "DS_PhoiHop", "DS_TheoDoi", "KieuPheDuyet",
    "ChuoiPheDuyetDichDanh", "NguoiDuyetHienTai", "HanHoanThanh",
    "TrangThaiViec", "NguoiDuyetGiaoViec", "ThoiGianDuyetGiaoViec", "NgayTao",
]

_KL_TEXT_COLS = [
    "MaKetLuan", "SoHieu", "NgayHop", "TieuDe", "NguoiGiaoViec",
    "ThuKy", "NoiDungKetLuan", "ChiTietDauViecJSON", "FileVanBan",
    "TrangThaiDuyet", "NgayTao",
]


def _chuan_hoa_gach_dau_dong(raw_text, min_lines, prefix_title=""):
    """Chuẩn hóa nội dung thành các dòng gạch đầu dòng ('- ...'), đảm bảo tối thiểu min_lines dòng."""
    lines_out = []
    if raw_text and str(raw_text).strip():
        for raw_line in str(raw_text).splitlines():
            s = raw_line.strip()
            if not s:
                continue
            s = re.sub(r"^(?:[-*•+]\s*|\d{1,2}[\.\)\-:]\s*)+", "", s).strip()
            lines_out.append(f"- {s}" if s else "- ")

    if not lines_out and prefix_title:
        lines_out.append(f"- {prefix_title.strip()}")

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
        out[c] = out[c].apply(
            lambda v: ""
            if v is None
            or (isinstance(v, float) and pd.isna(v))
            or str(v).strip().lower() in ("nan", "none", "nat")
            else str(v).strip()
        )
    return out


def _ensure_dirs(base_dir):
    shared_data_dir = os.path.join(base_dir, "data_source")
    pending_sync_dir = os.path.join(shared_data_dir, "_pending_sync")
    vanban_dir = os.path.join(base_dir, "templates", "van_ban_ket_luan")
    os.makedirs(shared_data_dir, exist_ok=True)
    os.makedirs(pending_sync_dir, exist_ok=True)
    os.makedirs(vanban_dir, exist_ok=True)
    return shared_data_dir, pending_sync_dir, vanban_dir


def _tim_file_thamso_giaoviec(base_dir, active_data_dir, candidates):
    search_dirs = []
    if active_data_dir:
        search_dirs.append(active_data_dir)
    search_dirs.extend([
        os.path.join(base_dir, "parameters"),
        os.path.join(base_dir, "python", "prameters"),
        os.path.join(base_dir, "python", "parameters"),
        os.path.join(base_dir, "data_source"),
        base_dir,
    ])
    for d in search_dirs:
        if not d or not os.path.exists(d):
            continue
        for fname in candidates:
            p = os.path.join(d, fname)
            if os.path.exists(p) and os.path.isfile(p):
                return p
    return None


@st.cache_data(show_spinner=False)
def _load_daumuc_giaoviec_cached(path_str):
    if not path_str or not os.path.exists(path_str):
        return pd.DataFrame(), pd.DataFrame()
    xls = pd.ExcelFile(path_str, engine="openpyxl")
    sheet_dm = "DanhMuc_DauViec" if "DanhMuc_DauViec" in xls.sheet_names else xls.sheet_names[0]
    df_dm = pd.read_excel(xls, sheet_name=sheet_dm)
    df_pc = pd.read_excel(xls, sheet_name="PhanCong_MacDinh") if "PhanCong_MacDinh" in xls.sheet_names else pd.DataFrame()
    df_dm.columns = [str(c).strip() for c in df_dm.columns]
    if "TrangThai" in df_dm.columns:
        df_dm = df_dm[df_dm["TrangThai"].fillna("Đang dùng").astype(str).str.strip() != "Ngưng dùng"].copy()
    if not df_pc.empty:
        df_pc.columns = [str(c).strip() for c in df_pc.columns]
    return df_dm.reset_index(drop=True), df_pc.reset_index(drop=True)


def _tach_danh_sach_ma(raw_val):
    if not raw_val:
        return []
    parts = str(raw_val).replace(",", ";").replace("->", ";").replace("→", ";").split(";")
    return [p.strip() for p in parts if p and p.strip()]


@st.cache_data(show_spinner=False)
def _load_phonghub_cached(path_str):
    if not path_str or not os.path.exists(path_str):
        return pd.DataFrame(columns=["Tenphonghub", "Maphonghub", "TP", "PGĐPT"])
    xls = pd.ExcelFile(path_str, engine="openpyxl")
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
        out[col] = out[col].fillna("").astype(str).str.strip()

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
    col_map = {c.upper().replace("_", "").replace(" ", ""): c for c in out.columns}

    def _ensure_col(target, aliases, default_val=""):
        if target in out.columns:
            return
        for al in aliases:
            k = al.upper().replace("_", "").replace(" ", "")
            if k in col_map:
                out[target] = out[col_map[k]]
                return
        out[target] = default_val

    _ensure_col("Maphonghub", ["Maphonghub", "MaPhongHub", "MAPHONG", "MA_PHONG", "MAPH"])
    _ensure_col("PHONG", ["PHONG", "PHONGBAN", "DONVI", "TENPHONGHUB", "TENPHONG"], "")
    _ensure_col("CAPBAC", ["CAPBAC", "CHUCVU", "NHOMQUYEN"], "Cán bộ")
    _ensure_col("PGĐ PT", ["PGĐPT", "PGDPT", "PGĐ_PT", "PGD_PT", "PGDPHUTRACH"], "")
    _ensure_col("TRANGTHAI_NV", ["TRANGTHAI_NV", "TRANGTHAI"], "Đang làm việc")

    if "TRANGTHAI_NV" in out.columns:
        def _is_active(v):
            if isinstance(v, bool):
                return True
            s = str(v or "").strip().lower()
            return s not in ["nghỉ", "nghi", "tạm ngưng", "tam ngung", "inactive", "off", "0", "false"]
        out = out[out["TRANGTHAI_NV"].apply(_is_active)].copy()

    ma_col = next((c for c in ["MaNV", "MANV", "MA_NV", "Mã NV"] if c in out.columns), None)
    ten_col = next((c for c in ["TenNV", "TENNV", "HoTen", "HOTEN", "Họ tên"] if c in out.columns), None)

    out["_MA_NV"] = out[ma_col].fillna("").astype(str).str.strip() if ma_col else [f"NV_{i+1:03d}" for i in range(len(out))]
    out["_TEN_NV"] = out[ten_col].fillna("").astype(str).str.strip() if ten_col else out["_MA_NV"]
    out["Maphonghub"] = out["Maphonghub"].fillna("").astype(str).str.strip()
    out["PHONG"] = out["PHONG"].fillna("").astype(str).str.strip()

    if df_phonghub is not None and not df_phonghub.empty:
        ma_to_ten = dict(zip(df_phonghub["Maphonghub"].str.upper(), df_phonghub["Tenphonghub"]))
        ten_to_ma = dict(zip(df_phonghub["Tenphonghub"].str.upper(), df_phonghub["Maphonghub"]))
        ma_to_pgd = dict(zip(df_phonghub["Maphonghub"].str.upper(), df_phonghub["PGĐPT"]))

        def _resolve_ma_phong(r):
            mph = str(r.get("Maphonghub", "") or "").strip()
            ph = str(r.get("PHONG", "") or "").strip()
            if mph:
                return ten_to_ma.get(mph.upper(), mph)
            if ph:
                return ten_to_ma.get(ph.upper(), ph)
            return ""

        def _resolve_ten_phong(r):
            mph = str(r.get("Maphonghub", "") or "").strip()
            ph = str(r.get("PHONG", "") or "").strip()
            if mph and mph.upper() in ma_to_ten:
                return ma_to_ten[mph.upper()]
            if ph and ph.upper() in ma_to_ten:
                return ma_to_ten[ph.upper()]
            return ph or mph

        def _resolve_pgd_pt(r):
            cur_pgd = str(r.get("PGĐ PT", "") or "").strip()
            if cur_pgd:
                return cur_pgd
            mph = str(r.get("_MA_PHONG", "") or "").strip().upper()
            return ma_to_pgd.get(mph, "")

        out["_MA_PHONG"] = out.apply(_resolve_ma_phong, axis=1)
        out["_TEN_PHONG"] = out.apply(_resolve_ten_phong, axis=1)
        out["PGĐ PT"] = out.apply(_resolve_pgd_pt, axis=1)
    else:
        out["_MA_PHONG"] = out.apply(lambda r: r["Maphonghub"] or r["PHONG"], axis=1)
        out["_TEN_PHONG"] = out.apply(lambda r: r["PHONG"] or r["Maphonghub"], axis=1)

    out["_LABEL_GV"] = out.apply(
        lambda r: f"{r['_TEN_NV']} ({r['_MA_NV']}) — {r['_TEN_PHONG'] or r['_MA_PHONG'] or 'Chưa rõ PHÒNG'} [{r['CAPBAC'] or 'NV'}]",
        axis=1,
    )
    return out.reset_index(drop=True)


def _tim_ma_nv_tu_nhac_ten_hoac_ma(df_cb_gv, token):
    tok = str(token or "").strip()
    if not tok:
        return ""
    if df_cb_gv is None or df_cb_gv.empty:
        return tok
    low = tok.lower()
    for _, r in df_cb_gv.iterrows():
        ma = str(r.get("_MA_NV", "") or "").strip()
        ten = str(r.get("_TEN_NV", "") or "").strip()
        if ma and (ma.lower() == low or (ten and ten.lower() == low) or (ten and ten.lower() in low)):
            return ma
    return tok


def _lay_lanh_dao_theo_phonghub(df_phonghub, df_cb_gv, ma_phong_chon):
    """Lấy danh sách mã cán bộ TP và PGĐPT gắn với Maphonghub từ thamso_phonghub.xlsx."""
    ma_p = str(ma_phong_chon or "").strip()
    if not ma_p:
        return [], [], ""

    tp_list = []
    pgd_list = []
    ten_phong = ma_p

    if df_phonghub is not None and not df_phonghub.empty:
        matched = df_phonghub[
            (df_phonghub["Maphonghub"].str.upper() == ma_p.upper())
            | (df_phonghub["Tenphonghub"].str.upper() == ma_p.upper())
        ]
        if not matched.empty:
            r0 = matched.iloc[0]
            ten_phong = str(r0.get("Tenphonghub", "") or ma_p).strip()
            for raw_tp in _tach_danh_sach_ma(r0.get("TP", "")):
                nv_tp = _tim_ma_nv_tu_nhac_ten_hoac_ma(df_cb_gv, raw_tp)
                if nv_tp and nv_tp not in tp_list:
                    tp_list.append(nv_tp)
            for raw_pgd in _tach_danh_sach_ma(r0.get("PGĐPT", "")):
                nv_pgd = _tim_ma_nv_tu_nhac_ten_hoac_ma(df_cb_gv, raw_pgd)
                if nv_pgd and nv_pgd not in pgd_list:
                    pgd_list.append(nv_pgd)

    if not tp_list and df_cb_gv is not None and not df_cb_gv.empty:
        ld_phong = df_cb_gv[
            (df_cb_gv["_MA_PHONG"].str.upper() == ma_p.upper())
            & (
                df_cb_gv["CAPBAC"]
                .fillna("")
                .astype(str)
                .str.strip()
                .str.upper()
                .isin(["TP", "PP", "TRƯỞNG PHÒNG", "TRUONG PHONG", "PHÓ PHÒNG", "PHO PHONG", "LĐ PHÒNG", "LD PHONG"])
            )
        ]
        for nv in ld_phong["_MA_NV"].tolist():
            if nv and nv not in tp_list:
                tp_list.append(nv)

    return tp_list, pgd_list, ten_phong


def _goi_y_theo_doi_4cot(df_cb_gv, ma_nv_chu_tri, ma_phong_chon="", df_phonghub=None):
    goi_y = []
    phong_target = str(ma_phong_chon or "").strip()

    if df_cb_gv is not None and not df_cb_gv.empty:
        row_ct = df_cb_gv[df_cb_gv["_MA_NV"] == str(ma_nv_chu_tri).strip()]
        if not row_ct.empty and not phong_target:
            phong_target = str(row_ct.iloc[0].get("_MA_PHONG", "") or "").strip()

    tp_phong, pgd_phong, _ = _lay_lanh_dao_theo_phonghub(df_phonghub, df_cb_gv, phong_target)
    for nv in (tp_phong + pgd_phong):
        if nv and nv != str(ma_nv_chu_tri).strip() and nv not in goi_y:
            goi_y.append(nv)

    if df_cb_gv is not None and not df_cb_gv.empty:
        row_ct = df_cb_gv[df_cb_gv["_MA_NV"] == str(ma_nv_chu_tri).strip()]
        if not row_ct.empty:
            pgd_pt_val = str(row_ct.iloc[0].get("PGĐ PT", "") or "").strip()
            for raw_pgd in _tach_danh_sach_ma(pgd_pt_val):
                nv_pgd = _tim_ma_nv_tu_nhac_ten_hoac_ma(df_cb_gv, raw_pgd)
                if nv_pgd and nv_pgd != str(ma_nv_chu_tri).strip() and nv_pgd not in goi_y:
                    goi_y.append(nv_pgd)

    return goi_y


def _goi_y_nhom_canbo_theo_capbac(df_cb_gv, keywords):
    if df_cb_gv is None or df_cb_gv.empty:
        return []
    kw_set = {k.strip().upper() for k in keywords if k and k.strip()}
    matched = []
    for _, r in df_cb_gv.iterrows():
        ma = str(r.get("_MA_NV", "") or "").strip()
        cb = str(r.get("CAPBAC", "") or "").strip().upper()
        ten = str(r.get("_TEN_NV", "") or "").strip().upper()
        if ma and (cb in kw_set or any(k in cb or k in ten for k in kw_set)) and ma not in matched:
            matched.append(ma)
    return matched


def _parse_ketluan_items(row_kl):
    raw_json = str(row_kl.get("ChiTietDauViecJSON", "") or "").strip()
    if raw_json:
        try:
            data = json.loads(raw_json)
            if isinstance(data, list) and data:
                out = []
                for idx, it in enumerate(data, start=1):
                    out.append({
                        "stt": int(it.get("stt", idx)),
                        "noi_dung": str(it.get("noi_dung", "") or "").strip(),
                        "what": str(it.get("what", "") or "").strip(),
                        "why": str(it.get("why", "") or "").strip(),
                        "where": str(it.get("where", "") or "").strip(),
                        "how": str(it.get("how", "") or "").strip(),
                        "nguoi_dv": str(it.get("nguoi_dv", "") or "").strip(),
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
        nguoi = str(it.get("nguoi_dv", "") or "").strip()
        han = str(it.get("thoi_han", "") or "").strip()
        meta = []
        if nguoi:
            meta.append(f"Người/ĐV thực hiện: {nguoi}")
        if han:
            meta.append(f"Hạn hoàn thành: {han}")
        meta_str = f" — {' | '.join(meta)}" if meta else ""
        lines.append(f"{stt}. {nd}{meta_str}")
    return "\n".join(lines)


def _co_quyen_xem_dau_viec(row_dv, current_manv, current_user, current_role):
    role_u = str(current_role or "").strip().upper()
    if role_u == "ADMIN":
        return True

    tokens = {
        str(current_manv or "").strip().lower(),
        str(current_user or "").strip().lower(),
    }
    tokens.discard("")
    if not tokens:
        return False

    single_fields = [
        row_dv.get("MaNV_ChuTri", ""),
        row_dv.get("NguoiDuyetHienTai", ""),
        row_dv.get("NguoiDuyetGiaoViec", ""),
    ]
    for val in single_fields:
        s = str(val or "").strip().lower()
        if s and any(tok == s or tok in s for tok in tokens):
            return True

    multi_fields = [
        row_dv.get("DS_PhoiHop", ""),
        row_dv.get("DS_TheoDoi", ""),
        row_dv.get("ChuoiPheDuyetDichDanh", ""),
    ]
    for raw in multi_fields:
        for item in _tach_danh_sach_ma(raw):
            low = item.lower()
            if any(tok == low or tok in low for tok in tokens):
                return True

    return False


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
            cols=max(len(text_cols) + 5, 30),
        )

    headers = list(text_cols)
    rows_out = [headers]
    for _, r in df_clean.iterrows():
        rows_out.append([str(r.get(col, "") or "") for col in headers])

    needed_rows = max(len(rows_out) + 20, 100)
    needed_cols = max(len(headers) + 2, 28)
    if ws.row_count < needed_rows:
        ws.resize(rows=needed_rows)
    if ws.col_count < needed_cols:
        ws.resize(cols=needed_cols)

    ws.clear()
    ws.update("A1", rows_out, value_input_option="USER_ENTERED")


def _init_storage_giaoviec(path_luu):
    os.makedirs(os.path.dirname(path_luu), exist_ok=True)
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
            return df_kl, df_dv
        except Exception as exc:
            st.session_state["gv_gsheet_read_err"] = str(exc)

    _init_storage_giaoviec(path_luu)
    xls = pd.ExcelFile(path_luu, engine="openpyxl")
    df_kl = pd.read_excel(xls, sheet_name="KetLuan") if "KetLuan" in xls.sheet_names else pd.DataFrame()
    df_dv = pd.read_excel(xls, sheet_name="DauViec") if "DauViec" in xls.sheet_names else pd.DataFrame()
    return _chuan_hoa_df_chuoi(df_kl, _KL_TEXT_COLS), _chuan_hoa_df_chuoi(df_dv, _DV_TEXT_COLS)


def _write_excel_sheets(target_path, pending_sync_dir, df_kl, df_dv):
    os.makedirs(os.path.dirname(target_path), exist_ok=True)
    tmp_path = f"{target_path}.{uuid.uuid4().hex[:8]}.xlsx"
    try:
        df_kl_out = _chuan_hoa_df_chuoi(df_kl, _KL_TEXT_COLS)
        df_dv_out = _chuan_hoa_df_chuoi(df_dv, _DV_TEXT_COLS)
        with pd.ExcelWriter(tmp_path, engine="openpyxl") as writer:
            df_kl_out.to_excel(writer, sheet_name="KetLuan", index=False)
            df_dv_out.to_excel(writer, sheet_name="DauViec", index=False)

        last_err = None
        for _ in range(4):
            try:
                os.replace(tmp_path, target_path)
                return True, target_path, None
            except PermissionError as exc:
                last_err = exc
                time.sleep(0.25)

        fallback_path = os.path.join(
            pending_sync_dir,
            f"Ds_KetLuan_GiaoViec_pending_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx",
        )
        os.replace(tmp_path, fallback_path)
        return False, fallback_path, last_err
    finally:
        if os.path.exists(tmp_path):
            try:
                os.remove(tmp_path)
            except OSError:
                pass


def _save_luu_giaoviec(path_luu, pending_sync_dir, df_kl, df_dv):
    ok_xlsx, saved_path, err = _write_excel_sheets(path_luu, pending_sync_dir, df_kl, df_dv)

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
        "ok": ok_xlsx or gs_ok,
        "gs_ok": gs_ok,
        "gs_error": gs_err,
        "saved_path": saved_path,
        "target_path": path_luu,
        "error": str(err) if err else "",
    }
    return bool(gs_ok or ok_xlsx), saved_path


def _build_vanban_text(so_hieu, ngay_hop, tieu_de, nguoi_giao, thu_ky, items_list):
    noi_dung = _format_ketluan_items_text(items_list)
    return "\n".join([
        "CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM",
        "Độc lập - Tự do - Hạnh phúc",
        "--------------------------------------------------",
        f"Số/Ký hiệu: {so_hieu or '(Chưa cấp số)'} | Ngày: {ngay_hop.strftime('%d/%m/%Y')}",
        f"KẾT LUẬN / CHỈ ĐẠO: {(tieu_de or '').upper()}",
        f"• Người chủ trì / Chỉ đạo: {nguoi_giao or '—'}",
        f"• Thư ký soạn thảo: {thu_ky or '—'}",
        "",
        "NỘI DUNG KẾT LUẬN:",
        noi_dung,
    ])


def _build_vanban_text_from_row(row_kl, nv_labels=None):
    nv_labels = nv_labels or {}
    ma_kl = str(row_kl.get("MaKetLuan", "") or "")
    so_hieu = str(row_kl.get("SoHieu", "") or ma_kl)
    raw_ngay = str(row_kl.get("NgayHop", "") or date.today().strftime("%Y-%m-%d"))[:10]
    try:
        ngay_obj = datetime.strptime(raw_ngay, "%Y-%m-%d").date()
    except ValueError:
        ngay_obj = date.today()

    nguoi_giao_raw = str(row_kl.get("NguoiGiaoViec", "") or "")
    nguoi_giao = nv_labels.get(nguoi_giao_raw, nguoi_giao_raw)
    thu_ky = str(row_kl.get("ThuKy", "") or "")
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
    safe_ma = "".join(ch if ch.isalnum() or ch in "-_" else "_" for ch in str(ma_kl))
    fpath = os.path.join(vanban_dir, f"{safe_ma}.txt")
    with open(fpath, "w", encoding="utf-8") as f:
        f.write(vanban_text)
    return fpath


# ==============================================================================
# === KHỐI 2: CHẾ ĐỘ 1 - SOẠN THẢO KẾT LUẬN (4 TRƯỜNG & WHAT/WHY/WHERE/HOW) ===
# ==============================================================================
def _mo_khoi_dinh_huong_5w1h():
    """Khi nhấn Enter tại ô Nội dung (hoặc bấm nút), mở khối định hướng What/Why/Where/How."""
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
        "kl_inp_stt": int(stt_val),
        "kl_inp_noidung": str(noi_dung or ""),
        "kl_inp_what": _chuan_hoa_gach_dau_dong(what, 4) if (what or show_5w1h) else "",
        "kl_inp_why": _chuan_hoa_gach_dau_dong(why, 3) if (why or show_5w1h) else "",
        "kl_inp_where": _chuan_hoa_gach_dau_dong(where, 3) if (where or show_5w1h) else "",
        "kl_inp_how": _chuan_hoa_gach_dau_dong(how, 6) if (how or show_5w1h) else "",
        "kl_inp_nguoi_dv": str(nguoi_dv or ""),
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
    """Chốt ý hiện tại vào kl_soan_items để cập nhật ngay khối Xem trước & nhảy STT + 1."""
    nd = str(st.session_state.get("kl_inp_noidung", "") or "").strip()
    if not nd:
        st.session_state["kl_soan_warn"] = "Vui lòng nhập 2 - Nội dung trước khi chốt sang bản xem trước."
        return

    st.session_state["kl_soan_warn"] = ""
    stt_cur = int(st.session_state.get("kl_inp_stt", 1) or 1)
    has_5w1h = bool(st.session_state.get("kl_show_5w1h_box")) or any(
        str(st.session_state.get(k, "") or "").replace("-", "").strip()
        for k in ("kl_inp_what", "kl_inp_why", "kl_inp_where", "kl_inp_how")
    )

    item_obj = {
        "stt": stt_cur,
        "noi_dung": nd,
        "what": _chuan_hoa_gach_dau_dong(st.session_state.get("kl_inp_what", ""), 4) if has_5w1h else "",
        "why": _chuan_hoa_gach_dau_dong(st.session_state.get("kl_inp_why", ""), 3) if has_5w1h else "",
        "where": _chuan_hoa_gach_dau_dong(st.session_state.get("kl_inp_where", ""), 3) if has_5w1h else "",
        "how": _chuan_hoa_gach_dau_dong(st.session_state.get("kl_inp_how", ""), 6) if has_5w1h else "",
        "nguoi_dv": str(st.session_state.get("kl_inp_nguoi_dv", "") or "").strip(),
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
    df_kl, p_luu, pending_sync_dir, vanban_dir, nv_opts, nv_labels, current_user, phong_opts=None, phong_labels=None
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

        c5, c6 = st.columns(2)
        chu_tri_hop = c5.selectbox(
            "Người chủ trì cuộc họp",
            options=nv_opts,
            format_func=lambda x: nv_labels.get(x, x),
            key="kl_soan_chutri",
        )
        thu_ky = c6.text_input("Thư ký ghi biên bản", value=str(current_user), key="kl_soan_thuky")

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
                    parts_p.append(nv_labels.get(picked_nv, picked_nv))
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

            if st.session_state.get("kl_show_5w1h_box") or any(
                str(st.session_state.get(k, "") or "").replace("-", "").strip()
                for k in ("kl_inp_what", "kl_inp_why", "kl_inp_where", "kl_inp_how")
            ):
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
        vb_text = _build_vanban_text(
            so_hieu=so_hieu,
            ngay_hop=ngay_hop,
            tieu_de=f"[{loai_vb}] {tieu_de}",
            nguoi_giao=nv_labels.get(chu_tri_hop, chu_tri_hop),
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
                ma_kl = so_hieu.strip() or f"KL-{uuid.uuid4().hex[:6].upper()}"
                now_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                fpath_vb = _luu_file_vanban_ketluan(vanban_dir, ma_kl, vb_text)
                kl_row = {
                    "MaKetLuan": ma_kl,
                    "SoHieu": so_hieu.strip(),
                    "NgayHop": ngay_hop.strftime("%Y-%m-%d"),
                    "TieuDe": f"[{loai_vb}] {tieu_de.strip() or ma_kl}",
                    "NguoiGiaoViec": chu_tri_hop,
                    "ThuKy": thu_ky.strip(),
                    "NoiDungKetLuan": _format_ketluan_items_text(items_soan),
                    "ChiTietDauViecJSON": json.dumps(items_soan, ensure_ascii=False),
                    "FileVanBan": fpath_vb,
                    "TrangThaiDuyet": "Đã ban hành kết luận",
                    "NgayTao": now_str,
                }
                df_kl_save = _chuan_hoa_df_chuoi(df_kl, _KL_TEXT_COLS)
                if df_kl_save.empty:
                    df_kl_save = pd.DataFrame([kl_row])
                elif ma_kl in df_kl_save["MaKetLuan"].astype(str).values:
                    m_kl = df_kl_save["MaKetLuan"].astype(str) == ma_kl
                    for ck, vk in kl_row.items():
                        df_kl_save.loc[m_kl, ck] = str(vk)
                else:
                    df_kl_save = pd.concat([df_kl_save, pd.DataFrame([kl_row])], ignore_index=True)

                _, df_dv_cur = _load_luu_giaoviec(p_luu)
                ok, saved_p = _save_luu_giaoviec(p_luu, pending_sync_dir, df_kl_save, df_dv_cur)
                save_meta = st.session_state.get("gv_last_excel_save", {})
                if not ok:
                    st.session_state["kl_soan_saved_msg"] = f"⚠️ Excel đang mở, đã lưu tạm kết luận tại `{saved_p}`."
                elif save_meta.get("gs_ok"):
                    st.session_state["kl_soan_saved_msg"] = (
                        f"✅ Đã lưu Kết luận **{ma_kl}** ({len(items_soan)} đầu việc) lên **Google Sheets** & cập nhật Kho văn bản."
                    )
                else:
                    err_txt = f" (Google Sheets chưa ghi được: {save_meta.get('gs_error', '')})" if save_meta.get("gs_error") else ""
                    st.session_state["kl_soan_saved_msg"] = (
                        f"✅ Đã lưu Kết luận **{ma_kl}** ({len(items_soan)} đầu việc) tại `{saved_p}`{err_txt}."
                    )
                st.rerun()

        if st.session_state.get("kl_soan_saved_msg"):
            st.success(st.session_state["kl_soan_saved_msg"])


# ==============================================================================
# === KHỐI 3: CHẾ ĐỘ 2 - GIAO VIỆC (3 LOẠI NGUỒN & KHỐI WHAT/WHY/WHERE/HOW) ===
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
):
    st.session_state["gv_pending_form_values"] = {
        "gv_selected_stt": int(selected_stt),
        "gv_td_chot": str(tieu_de or "")[:160],
        "gv_what_edit": _chuan_hoa_gach_dau_dong(what_text, 4),
        "gv_why_edit": _chuan_hoa_gach_dau_dong(why_text, 3),
        "gv_where_edit": _chuan_hoa_gach_dau_dong(where_text, 3),
        "gv_how_edit": _chuan_hoa_gach_dau_dong(how_text, 6),
        "gv_han": str(han_text or "T+1 17:00"),
        "gv_nguoi_dv_goi_y": str(nguoi_dv_hint or ""),
        "gv_ma_dm_chuan": str(ma_dm_chuan or ""),
        "gv_nguon_tao": str(nguon_tao or ""),
    }
    if chu_tri_viec is not None:
        st.session_state["gv_pending_form_values"]["gv_chutri_viec"] = chu_tri_viec
    if phong_nhan is not None:
        st.session_state["gv_pending_form_values"]["gv_phong_nhan"] = phong_nhan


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

    if nv_opts and st.session_state.get("gv_chutri_viec") not in nv_opts:
        st.session_state["gv_chutri_viec"] = nv_opts[0]
    if phong_opts and st.session_state.get("gv_phong_nhan") not in phong_opts:
        st.session_state["gv_phong_nhan"] = phong_opts[0]

    pending = st.session_state.pop("gv_pending_form_values", None)
    if isinstance(pending, dict):
        for k, v in pending.items():
            if k == "gv_chutri_viec" and nv_opts and v not in nv_opts:
                continue
            if k == "gv_phong_nhan" and phong_opts and v not in phong_opts:
                continue
            st.session_state[k] = v


def _nap_dau_viec_tu_kl_sang_khoi1(item_obj, kl_row, nv_opts, phong_opts):
    stt = int(item_obj.get("stt", 1) or 1)
    nd = str(item_obj.get("noi_dung", "") or "").strip()
    what_co_san = str(item_obj.get("what", "") or "").strip()
    why_co_san = str(item_obj.get("why", "") or "").strip()
    where_co_san = str(item_obj.get("where", "") or "").strip()
    how_co_san = str(item_obj.get("how", "") or "").strip()
    nguoi_dv_co_san = str(item_obj.get("nguoi_dv", "") or "").strip()
    han_co_san = str(item_obj.get("thoi_han", "") or "").strip()
    ma_kl = str(kl_row.get("MaKetLuan", "") or "").strip()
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
    if nguoi_dv_co_san:
        low_hint = nguoi_dv_co_san.lower()
        for ma in nv_opts:
            if ma.lower() in low_hint:
                matched_nv = ma
                break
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
    )


def _nap_dau_viec_tu_thamso_sang_khoi1(row_dm, df_pc, nv_opts, phong_opts):
    ma_dm = str(row_dm.get("MaDanhMucChuan", "") or row_dm.get("MaDauViec", "") or row_dm.get("Ma", "") or "DM_CHUAN").strip()
    ten_viec = str(
        row_dm.get("TieuDeViec")
        or row_dm.get("TenDauViec")
        or row_dm.get("ChucNangNhiemVu")
        or row_dm.get("TenCongViec")
        or ma_dm
    ).strip()

    what_raw = str(row_dm.get("What_Chuan") or row_dm.get("What") or row_dm.get("MucTieu") or "").strip()
    why_raw = str(row_dm.get("Why_Chuan") or row_dm.get("Why") or row_dm.get("CanCu") or "").strip()
    where_raw = str(row_dm.get("Where_Chuan") or row_dm.get("Where") or row_dm.get("PhamVi") or "").strip()
    how_raw = str(row_dm.get("How_Chuan") or row_dm.get("How") or row_dm.get("CachThuc") or "").strip()
    han_raw = str(row_dm.get("HanHoanThanh") or row_dm.get("ThoiHan") or row_dm.get("TanSuat") or "T+1 17:00").strip()
    phong_raw = str(row_dm.get("PhongNhan") or row_dm.get("Phong") or row_dm.get("DonVi") or "").strip()
    nv_raw = str(row_dm.get("MaNV_ChuTri") or row_dm.get("ChuTri") or "").strip()

    if df_pc is not None and not df_pc.empty and "MaDanhMucChuan" in df_pc.columns:
        pc_match = df_pc[df_pc["MaDanhMucChuan"].astype(str).str.strip() == ma_dm]
        if not pc_match.empty:
            r_pc = pc_match.iloc[0]
            if not phong_raw:
                phong_raw = str(r_pc.get("PhongNhan") or r_pc.get("Phong") or "").strip()
            if not nv_raw:
                nv_raw = str(r_pc.get("MaNV_ChuTri") or r_pc.get("ChuTri") or "").strip()
            if not han_raw:
                han_raw = str(r_pc.get("HanHoanThanh") or r_pc.get("ThoiHan") or "").strip()

    what_seed = what_raw or "\n".join([
        f"Thực hiện công việc thường xuyên theo chức năng nhiệm vụ: {ten_viec}",
        "Đảm bảo đầy đủ chỉ tiêu, số liệu và biểu mẫu theo quy định",
        "Phát hiện sớm sai lệch, bất thường trong quá trình vận hành",
        "Báo cáo định kỳ / đột xuất đầy đủ, chính xác",
    ])
    why_seed = why_raw or "\n".join([
        f"Thực hiện chức năng nhiệm vụ thường xuyên ({ma_dm})",
        "Duy trì kỷ cương, an toàn và thông suốt hoạt động nghiệp vụ",
        "Đáp ứng yêu cầu quản trị, kiểm soát và báo cáo theo quy định",
    ])
    where_seed = where_raw or "\n".join([
        phong_raw or "Phòng / Đơn vị thực hiện theo chức năng nhiệm vụ",
        "Các bộ phận / điểm giao dịch / Hub liên quan",
        "Hệ thống nghiệp vụ & sổ/báo cáo lưu trữ",
    ])
    how_seed = how_raw or "\n".join([
        "Thu thập, kiểm tra tính đầy đủ và hợp lệ của dữ liệu/hồ sơ đầu vào",
        "Thực hiện nghiệp vụ / xử lý theo đúng quy trình chuẩn",
        "Đối chiếu số liệu / kiểm soát chéo trước khi tổng hợp",
        "Ghi nhận, cảnh báo và xử lý các điểm tồn đọng/phát sinh",
        "Lập báo cáo / biên bản / hồ sơ hoàn thiện theo biểu mẫu",
        "Trình / gửi kết quả và lưu trữ đúng thời hạn quy định",
    ])

    matched_nv = nv_raw if nv_raw in nv_opts else None
    matched_phong = phong_raw if phong_raw in phong_opts else None

    _set_gv_form_values(
        selected_stt=1,
        tieu_de=ten_viec[:160],
        what_text=what_seed,
        why_text=why_seed,
        where_text=where_seed,
        how_text=how_seed,
        han_text=han_raw or "T+1 17:00",
        nguoi_dv_hint=f"Mã danh mục: {ma_dm}" + (f" | Phòng: {phong_raw}" if phong_raw else ""),
        chu_tri_viec=matched_nv,
        phong_nhan=matched_phong,
        ma_dm_chuan=ma_dm,
        nguon_tao=f"2 - Công việc thường xuyên ({ma_dm})",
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
        nguoi_dv_hint="Công việc phát sinh nhập mới — điền chi tiết What / Why / Where / How theo từng gạch đầu dòng.",
        chu_tri_viec=nv_opts[0] if nv_opts else None,
        phong_nhan=phong_opts[0] if phong_opts else None,
        ma_dm_chuan="",
        nguon_tao="3 - Nhập mới công việc phát sinh",
    )


def _render_che_do_giao_viec(
    df_kl, df_dv, p_luu, pending_sync_dir, nv_opts, nv_labels, phong_opts, phong_labels,
    df_cb_gv, df_phonghub, goi_y_ptp, goi_y_tp, goi_y_pgd, goi_y_gd,
    df_dm=None, df_pc=None,
):
    loai_giao_viec = st.radio(
        "Chọn loại giao việc:",
        [
            "1 - Từ kết luận",
            "2 - Từ công việc thường xuyên (Chức năng nhiệm vụ)",
            "3 - Từ nhập mới (Công việc phát sinh)",
        ],
        horizontal=True,
        key="gv_loai_nguon_radio",
    )
    st.markdown("---")

    ma_kl_cur = ""
    chu_tri_hop_kl = nv_opts[0] if nv_opts else "NV_001"
    items_kl = []
    row_kl_selected = pd.Series(dtype=object)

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
            key="gv_mode2_search_kl",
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
            key="gv_mode2_pick_kl",
        )
        row_kl_selected = df_kl.loc[picked_idx]
        ma_kl_cur = str(row_kl_selected.get("MaKetLuan", "") or "")
        chu_tri_hop_kl = str(row_kl_selected.get("NguoiGiaoViec", "") or "")
        if chu_tri_hop_kl not in nv_opts:
            chu_tri_hop_kl = nv_opts[0]

        items_kl = _parse_ketluan_items(row_kl_selected)
        if not items_kl:
            st.warning("Kết luận này chưa có danh sách đầu việc chi tiết.")
            return

        if st.session_state.get("gv_active_source_mode") != "KL" or st.session_state.get("gv_active_ma_kl") != ma_kl_cur:
            st.session_state["gv_active_source_mode"] = "KL"
            st.session_state["gv_active_ma_kl"] = ma_kl_cur
            _nap_dau_viec_tu_kl_sang_khoi1(items_kl[0], row_kl_selected, nv_opts, phong_opts)

    elif loai_giao_viec.startswith("2"):
        st.markdown("#### Chọn Công việc thường xuyên theo chức năng nhiệm vụ (từ bảng tham số)")
        if df_dm is None or df_dm.empty:
            st.warning(
                "Chưa tìm thấy bảng tham số danh mục đầu việc (`Thamso_daumuc_giaoviec.xlsx` / `Thamso_giaoviec.xlsx`). "
                "Bạn có thể chọn **3 - Từ nhập mới (Công việc phát sinh)** để nhập trực tiếp."
            )
            return

        dm_search_col1, dm_search_col2 = st.columns([1.4, 1])
        kw_dm = dm_search_col1.text_input(
            "🔍 Tìm công việc / chức năng nhiệm vụ:",
            value="",
            placeholder="Nhập mã danh mục hoặc tên công việc thường xuyên...",
            key="gv_mode2_search_dm",
        ).strip().lower()

        df_dm_view = df_dm.copy()
        if kw_dm:
            mask_dm = pd.Series(False, index=df_dm_view.index)
            for c in df_dm_view.columns:
                mask_dm = mask_dm | df_dm_view[c].astype(str).str.lower().str.contains(kw_dm, na=False)
            df_dm_view = df_dm_view[mask_dm]

        if df_dm_view.empty:
            st.warning("Không tìm thấy đầu việc thường xuyên phù hợp.")
            return

        dm_options = []
        for idx_d, r_d in df_dm_view.iterrows():
            ma_d = str(r_d.get("MaDanhMucChuan") or r_d.get("MaDauViec") or r_d.get("Ma") or f"DM_{idx_d+1}").strip()
            ten_d = str(
                r_d.get("TieuDeViec")
                or r_d.get("TenDauViec")
                or r_d.get("ChucNangNhiemVu")
                or r_d.get("TenCongViec")
                or ma_d
            ).strip()
            dm_options.append((idx_d, f"{ma_d} — {ten_d}"))

        picked_dm_idx = dm_search_col2.selectbox(
            "Đầu việc thường xuyên từ tham số",
            options=[x[0] for x in dm_options],
            format_func=lambda i: dict(dm_options)[i],
            key="gv_mode2_pick_dm",
        )
        row_dm_sel = df_dm.loc[picked_dm_idx]
        ma_dm_sel = str(row_dm_sel.get("MaDanhMucChuan") or row_dm_sel.get("MaDauViec") or row_dm_sel.get("Ma") or picked_dm_idx).strip()

        if st.session_state.get("gv_active_source_mode") != "THUONG_XUYEN" or st.session_state.get("gv_active_ma_dm") != ma_dm_sel:
            st.session_state["gv_active_source_mode"] = "THUONG_XUYEN"
            st.session_state["gv_active_ma_dm"] = ma_dm_sel
            _nap_dau_viec_tu_thamso_sang_khoi1(row_dm_sel, df_pc, nv_opts, phong_opts)

    else:
        st.markdown("#### Nhập mới Công việc phát sinh")
        if st.session_state.get("gv_active_source_mode") != "PHAT_SINH":
            st.session_state["gv_active_source_mode"] = "PHAT_SINH"
            _khoi_tao_nhap_moi_phat_sinh(nv_opts, phong_opts)

        if st.button("🧹 Xóa trắng khung nhập công việc phát sinh mới", key="gv_btn_clear_new_task"):
            _khoi_tao_nhap_moi_phat_sinh(nv_opts, phong_opts)
            st.rerun()

    _apply_pending_gv_form_values(nv_opts, phong_opts)

    col_k1, col_k2 = st.columns([1.15, 0.85], gap="large")

    with col_k2:
        if loai_giao_viec.startswith("1"):
            st.markdown("#### Khối 2: Văn bản kết luận (Từ 1 đến hết — Bấm chọn đầu việc để giao)")
            vb_full_text = _build_vanban_text_from_row(row_kl_selected, nv_labels=nv_labels)
            st.text_area(
                "Nội dung văn bản kết luận",
                value=vb_full_text,
                height=260,
                disabled=True,
                key="gv_mode2_preview_vb",
            )

            st.markdown("**Chọn đầu việc bên dưới để chuyển sang Khối 1 nhập bổ sung What / Why / Where / How:**")
            da_giao_titles = set()
            if not df_dv.empty and "MaKetLuan" in df_dv.columns:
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
                    key=f"gv_pick_item_btn_{ma_kl_cur}_{stt_i}",
                ):
                    _nap_dau_viec_tu_kl_sang_khoi1(it, row_kl_selected, nv_opts, phong_opts)
                    st.rerun()

        elif loai_giao_viec.startswith("2"):
            st.markdown("#### Khối 2: Danh mục công việc thường xuyên (Bảng tham số)")
            if df_dm is not None and not df_dm.empty:
                st.dataframe(df_dm, use_container_width=True, hide_index=True, height=340)
            else:
                st.info("Chưa có dữ liệu tham số công việc thường xuyên.")

        else:
            st.markdown("#### Khối 2: Tóm tắt cấu trúc giao việc phát sinh")
            st.info("• **What**: 4 gạch đầu dòng\n• **Why**: 3 gạch đầu dòng\n• **Where**: 3 gạch đầu dòng\n• **How**: 6 gạch đầu dòng")
            st.text_area(
                "Xem nhanh nội dung đang soạn",
                value=(
                    f"Tên đầu việc: {st.session_state.get('gv_td_chot', '') or '—'}\n"
                    f"Hạn hoàn thành: {st.session_state.get('gv_han', '') or '—'}\n\n"
                    f"[What - 4 ý]\n{st.session_state.get('gv_what_edit', '')}\n\n"
                    f"[Why - 3 ý]\n{st.session_state.get('gv_why_edit', '')}\n\n"
                    f"[Where - 3 ý]\n{st.session_state.get('gv_where_edit', '')}\n\n"
                    f"[How - 6 ý]\n{st.session_state.get('gv_how_edit', '')}"
                ),
                height=340,
                disabled=True,
                key="gv_mode2_preview_new_task",
            )

    with col_k1:
        cur_stt = int(st.session_state.get("gv_selected_stt", 1))
        st.markdown(f"#### Khối 1: Chi tiết giao việc ({st.session_state.get('gv_nguon_tao') or loai_giao_viec})")
        if st.session_state.get("gv_nguoi_dv_goi_y"):
            st.info(f"📌 Ghi chú nguồn: **{st.session_state['gv_nguoi_dv_goi_y']}** | **Hạn:** `{st.session_state.get('gv_han', '')}`")

        tieu_de_viec = st.text_input("Tên đầu việc giao", key="gv_td_chot")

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
            "Phòng / HUB (từ thamso_phonghub)",
            options=phong_opts,
            format_func=lambda x: phong_labels.get(x, x) if phong_labels else x,
            key="gv_phong_nhan",
        )

        # Lọc danh sách nhân sự theo mã phòng được chọn nếu giao theo Phòng / HUB
        nv_theo_phong = []
        if df_cb_gv is not None and not df_cb_gv.empty and "_MA_PHONG" in df_cb_gv.columns:
            nv_theo_phong = df_cb_gv[
                df_cb_gv["_MA_PHONG"].astype(str).str.strip().str.upper() == str(phong_nhan or "").strip().upper()
            ]["_MA_NV"].tolist()

        nv_chutri_choices = nv_theo_phong if (kieu_giao == "Giao PGĐ / Phòng" and nv_theo_phong) else nv_opts
        if st.session_state.get("gv_chutri_viec") not in nv_chutri_choices and nv_chutri_choices:
            st.session_state["gv_chutri_viec"] = nv_chutri_choices[0]

        chu_tri_viec = cg2.selectbox(
            "Cán bộ Chủ trì thực hiện",
            options=nv_chutri_choices,
            format_func=lambda x: nv_labels.get(x, x),
            key="gv_chutri_viec",
        )

        tp_phong, pgd_phong, ten_phong_hien_thi = _lay_lanh_dao_theo_phonghub(df_phonghub, df_cb_gv, phong_nhan)
        goi_y_td = _goi_y_theo_doi_4cot(df_cb_gv, chu_tri_viec, phong_nhan, df_phonghub=df_phonghub)

        # Khi đổi Phòng / HUB khi giao theo đơn vị, tự cập nhật người theo dõi là TP và PGĐPT của phòng/HUB đó
        phong_watch_sig = f"{kieu_giao}||{phong_nhan}||{','.join(tp_phong)}||{','.join(pgd_phong)}"
        if kieu_giao == "Giao PGĐ / Phòng" and st.session_state.get("gv_last_phong_watch_sig") != phong_watch_sig:
            st.session_state["gv_last_phong_watch_sig"] = phong_watch_sig
            auto_td = [m for m in (tp_phong + pgd_phong) if m and m != chu_tri_viec]
            st.session_state["gv_theo_doi"] = auto_td

        tp_txt = ", ".join(nv_labels.get(m, m) for m in tp_phong) if tp_phong else "—"
        pgd_txt = ", ".join(nv_labels.get(m, m) for m in pgd_phong) if pgd_phong else "—"
        st.caption(
            f"🏢 Đơn vị **{ten_phong_hien_thi}** (`{phong_nhan}`) — **TP:** {tp_txt} | **PGĐPT:** {pgd_txt}"
        )

        phoi_hop_chon = st.multiselect(
            "Cán bộ Phối hợp",
            options=nv_opts,
            default=[],
            format_func=lambda x: nv_labels.get(x, x),
            key="gv_phoi_hop",
        )
        theo_doi_options = sorted(list(set(nv_opts + goi_y_td + tp_phong + pgd_phong)))
        theo_doi_chon = st.multiselect(
            "Cán bộ Theo dõi (tự động gắn TP & PGĐPT của Phòng/HUB khi giao đơn vị)",
            options=theo_doi_options,
            default=goi_y_td,
            format_func=lambda x: nv_labels.get(x, x),
            key="gv_theo_doi",
        )

        st.markdown("**Luồng phê duyệt giao việc:**")
        kieu_phe_duyet = st.radio(
            "Hình thức phê duyệt",
            ["Trình thẳng (Chủ trì cuộc họp duyệt)", "Trình theo chuỗi (PTP → TP → PGĐ PT → ... → GĐ)"],
            horizontal=True,
            key="gv_kieu_phe_duyet",
        )

        chuoi_dich_danh = []
        if kieu_phe_duyet.startswith("Trình thẳng"):
            nguoi_duyet_dau = chu_tri_hop_kl
            st.caption(f"➡️ Người phê duyệt giao việc: **{nv_labels.get(chu_tri_hop_kl, chu_tri_hop_kl)}**")
        else:
            default_tp_list = [m for m in (tp_phong or goi_y_tp) if m in nv_opts][:1]
            default_pgd_list = [m for m in (pgd_phong or goi_y_pgd) if m in nv_opts][:1]

            c1, c2, c3, c4 = st.columns(4)
            ptp_chon = c1.multiselect(
                "1. PTP",
                options=nv_opts,
                default=[m for m in goi_y_ptp if m in nv_opts][:1],
                format_func=lambda x: nv_labels.get(x, x),
                key="gv_c_ptp",
            )
            tp_chon = c2.multiselect(
                "2. TP",
                options=nv_opts,
                default=default_tp_list,
                format_func=lambda x: nv_labels.get(x, x),
                key="gv_c_tp",
            )
            pgd_chon = c3.multiselect(
                "3. PGĐ PT",
                options=nv_opts,
                default=default_pgd_list,
                format_func=lambda x: nv_labels.get(x, x),
                key="gv_c_pgd",
            )
            default_gd = goi_y_gd[0] if (goi_y_gd and goi_y_gd[0] in nv_opts) else nv_opts[-1]
            gd_chon = c4.selectbox(
                "Nấc cuối — GĐ",
                options=nv_opts,
                index=nv_opts.index(default_gd),
                format_func=lambda x: nv_labels.get(x, x),
                key="gv_c_gd",
            )
            them_nguoi = st.multiselect(
                "Bổ sung nhiều người duyệt/ý kiến trước GĐ",
                options=nv_opts,
                default=[],
                format_func=lambda x: nv_labels.get(x, x),
                key="gv_c_extra",
            )

            steps = []
            for m in (ptp_chon + tp_chon + pgd_chon + them_nguoi):
                if m and m not in steps:
                    steps.append(m)
            if gd_chon in steps:
                steps.remove(gd_chon)
            if gd_chon:
                steps.append(gd_chon)
            chuoi_dich_danh = steps
            nguoi_duyet_dau = chuoi_dich_danh[0] if chuoi_dich_danh else gd_chon
            st.caption("Chuỗi duyệt: " + " → ".join(nv_labels.get(m, m) for m in chuoi_dich_danh))

        han_hoan_thanh = st.text_input("Hạn hoàn thành", key="gv_han")
        duyet_ngay = st.checkbox("Chuyển thẳng 'Đã giao (Chờ thực hiện)'", value=False, key="gv_duyet_ngay")

        if st.button("💾 Lưu giao việc & Chuyển cấp phê duyệt", type="primary", use_container_width=True, key="gv_btn_save_single_task"):
            if not tieu_de_viec.strip():
                st.warning("Vui lòng nhập Tên đầu việc giao.")
            else:
                now_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                is_ca_nhan = kieu_giao == "Giao thẳng Cá nhân"
                is_straight = kieu_phe_duyet.startswith("Trình thẳng")
                chuoi_str = f"Chủ trì họp: {chu_tri_hop_kl}" if is_straight else " -> ".join(chuoi_dich_danh)

                what_clean = _chuan_hoa_gach_dau_dong(what_chuan, 4)
                why_clean = _chuan_hoa_gach_dau_dong(why_chuan, 3)
                where_clean = _chuan_hoa_gach_dau_dong(where_chuan, 3)
                how_clean = _chuan_hoa_gach_dau_dong(how_chuan, 6)

                theo_doi_final = list(theo_doi_chon)
                if not is_ca_nhan:
                    for m_ld in (tp_phong + pgd_phong):
                        if m_ld and m_ld != chu_tri_viec and m_ld not in theo_doi_final:
                            theo_doi_final.append(m_ld)

                new_dv_row = {
                    "MaDauViecHeThong": f"DV-{datetime.now().strftime('%y%m%d')}-{uuid.uuid4().hex[:4].upper()}",
                    "MaKetLuan": ma_kl_cur,
                    "MaDanhMucChuan": str(st.session_state.get("gv_ma_dm_chuan", "") or ""),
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
                    "PhongNhan": phong_nhan,
                    "MaNV_ChuTri": chu_tri_viec,
                    "DS_PhoiHop": ";".join(phoi_hop_chon),
                    "DS_TheoDoi": ";".join(theo_doi_final),
                    "KieuPheDuyet": "Trình thẳng" if is_straight else "Trình theo chuỗi",
                    "ChuoiPheDuyetDichDanh": chuoi_str,
                    "NguoiDuyetHienTai": nguoi_duyet_dau,
                    "HanHoanThanh": han_hoan_thanh.strip(),
                    "TrangThaiViec": "Đã giao (Chờ thực hiện)" if duyet_ngay else "Chờ phê duyệt giao việc",
                    "NguoiDuyetGiaoViec": nguoi_duyet_dau if duyet_ngay else "",
                    "ThoiGianDuyetGiaoViec": now_str if duyet_ngay else "",
                    "NgayTao": now_str,
                }

                df_dv_updated = pd.concat(
                    [
                        _chuan_hoa_df_chuoi(df_dv, _DV_TEXT_COLS),
                        _chuan_hoa_df_chuoi(pd.DataFrame([new_dv_row]), _DV_TEXT_COLS),
                    ],
                    ignore_index=True,
                )
                ok, saved_p = _save_luu_giaoviec(p_luu, pending_sync_dir, df_kl, df_dv_updated)

                if loai_giao_viec.startswith("1"):
                    next_items = [x for x in items_kl if int(x.get("stt", 0)) > cur_stt]
                    if next_items:
                        _nap_dau_viec_tu_kl_sang_khoi1(next_items[0], row_kl_selected, nv_opts, phong_opts)
                elif loai_giao_viec.startswith("3"):
                    _khoi_tao_nhap_moi_phat_sinh(nv_opts, phong_opts)

                save_meta = st.session_state.get("gv_last_excel_save", {})
                if not ok:
                    st.session_state["gv_mode2_saved_msg"] = f"⚠️ Excel đang mở, đã lưu tạm giao việc tại `{saved_p}`."
                elif save_meta.get("gs_ok"):
                    st.session_state["gv_mode2_saved_msg"] = (
                        f"✅ Đã lưu giao việc (`{new_dv_row['MaDauViecHeThong']}`) lên **Google Sheets** & chuyển tới **{nv_labels.get(nguoi_duyet_dau, nguoi_duyet_dau)}**."
                    )
                else:
                    err_txt = f" (Google Sheets chưa ghi được: {save_meta.get('gs_error', '')})" if save_meta.get("gs_error") else ""
                    st.session_state["gv_mode2_saved_msg"] = (
                        f"✅ Đã lưu giao việc (`{new_dv_row['MaDauViecHeThong']}`) và chuyển tới **{nv_labels.get(nguoi_duyet_dau, nguoi_duyet_dau)}**{err_txt}."
                    )
                st.rerun()

        if st.session_state.get("gv_mode2_saved_msg"):
            st.success(st.session_state["gv_mode2_saved_msg"])


# ==============================================================================
# === KHỐI 4: DANH SÁCH PHÂN QUYỀN, PHÊ DUYỆT, KHO VĂN BẢN & ENTRYPOINT =====
# ==============================================================================
def _render_danh_sach_va_duyet_viec(df_kl, df_dv, p_luu, pending_sync_dir, nv_labels, current_manv, current_user, current_role):
    st.markdown("#### Danh sách Đầu việc được phân quyền & Nội dung 4W+1H")
    if df_dv.empty:
        st.info("Chưa có đầu việc nào.")
        return

    df_dv_clean = _chuan_hoa_df_chuoi(df_dv, _DV_TEXT_COLS)
    df_kl_clean = _chuan_hoa_df_chuoi(df_kl, _KL_TEXT_COLS)

    role_u = str(current_role or "").strip().upper()
    xem_tat_ca_admin = False
    if role_u == "ADMIN":
        xem_tat_ca_admin = st.checkbox(
            "Chế độ ADMIN: Xem toàn bộ đầu việc (mặc định lọc theo phân quyền)",
            value=False,
            key="gv_admin_view_all",
        )

    if xem_tat_ca_admin:
        df_dv_visible = df_dv_clean.copy()
    else:
        mask_vis = df_dv_clean.apply(
            lambda r: _co_quyen_xem_dau_viec(r, current_manv, current_user, current_role),
            axis=1,
        )
        df_dv_visible = df_dv_clean[mask_vis].copy()

    if df_dv_visible.empty:
        st.warning("Bạn hiện không thuộc danh sách Chủ trì / Phối hợp / Theo dõi / Phê duyệt của đầu việc nào.")
        return

    st.dataframe(
        df_dv_visible[[
            c for c in [
                "MaDauViecHeThong", "MaKetLuan", "TieuDeViec", "PhongNhan", "MaNV_ChuTri",
                "DS_PhoiHop", "DS_TheoDoi", "KieuPheDuyet", "ChuoiPheDuyetDichDanh",
                "NguoiDuyetHienTai", "HanHoanThanh", "TrangThaiViec", "NguoiDuyetGiaoViec",
            ] if c in df_dv_visible.columns
        ]],
        use_container_width=True,
        hide_index=True,
    )

    ma_list = df_dv_visible["MaDauViecHeThong"].astype(str).tolist()
    ma_chon = st.selectbox("Chọn mã đầu việc để xem đầy đủ nội dung & phê duyệt:", options=ma_list, key="gv_detail_ma")
    row_v = df_dv_visible[df_dv_visible["MaDauViecHeThong"].astype(str) == ma_chon].iloc[0]

    with st.container(border=True):
        st.markdown(f"### 📌 {row_v.get('TieuDeViec', '')} (`{ma_chon}`)")
        m1, m2, m3 = st.columns(3)
        m1.write(f"**Chủ trì:** {nv_labels.get(str(row_v.get('MaNV_ChuTri', '')), row_v.get('MaNV_ChuTri', ''))} | **ĐV:** `{row_v.get('PhongNhan', '') or '—'}`")
        m2.write(f"**Phối hợp:** {row_v.get('DS_PhoiHop', '') or '—'} | **Theo dõi:** {row_v.get('DS_TheoDoi', '') or '—'}")
        m3.write(f"**Trạng thái:** `{row_v.get('TrangThaiViec', '')}` | **Hạn:** `{row_v.get('HanHoanThanh', '')}`")
        st.write(f"**Chuỗi phê duyệt:** {row_v.get('ChuoiPheDuyetDichDanh', '')} | **Đang chờ duyệt:** `{row_v.get('NguoiDuyetHienTai', '')}`")
        st.markdown("**What:**")
        st.write(row_v.get("What_CuTheHoa") or row_v.get("What_Chuan") or "(Chưa có)")
        st.markdown("**Why:**")
        st.write(row_v.get("Why_CuTheHoa") or row_v.get("Why_Chuan") or "(Chưa có)")
        st.markdown("**Where:**")
        st.write(row_v.get("Where_CuTheHoa") or row_v.get("Where_Chuan") or "(Chưa có)")
        st.markdown("**How:**")
        st.write(row_v.get("How_CuTheHoa") or row_v.get("How_Chuan") or "(Chưa có)")

    if str(row_v.get("TrangThaiViec", "")) == "Chờ phê duyệt giao việc":
        nguoi_duyet_nhap = st.text_input(
            "Người phê duyệt nấc hiện tại",
            value=str(row_v.get("NguoiDuyetHienTai", "") or current_manv or current_user or ""),
            key="gv_approver_input",
        ).strip()

        b1, b2 = st.columns(2)
        if b1.button("✅ Duyệt nấc hiện tại", type="primary", use_container_width=True, key="gv_btn_approve_step"):
            chuoi_steps = _tach_danh_sach_ma(row_v.get("ChuoiPheDuyetDichDanh", ""))
            cur_approver = str(row_v.get("NguoiDuyetHienTai", "") or "").strip()
            nguoi_xac_nhan = str(nguoi_duyet_nhap or cur_approver or current_manv or current_user or "").strip()
            mask = df_dv_clean["MaDauViecHeThong"].astype(str) == ma_chon

            next_approver = ""
            if len(chuoi_steps) > 1 and cur_approver in chuoi_steps:
                pos = chuoi_steps.index(cur_approver)
                if pos + 1 < len(chuoi_steps):
                    next_approver = chuoi_steps[pos + 1]

            if next_approver:
                df_dv_clean.loc[mask, "NguoiDuyetHienTai"] = str(next_approver)
                df_dv_clean.loc[mask, "NguoiDuyetGiaoViec"] = str(nguoi_xac_nhan)
                st.success(f"Đã duyệt nấc của {nguoi_xac_nhan} → Chuyển tiếp cho {nv_labels.get(next_approver, next_approver)}.")
            else:
                df_dv_clean.loc[mask, "TrangThaiViec"] = "Đã giao (Chờ thực hiện)"
                df_dv_clean.loc[mask, "NguoiDuyetHienTai"] = ""
                df_dv_clean.loc[mask, "NguoiDuyetGiaoViec"] = str(nguoi_xac_nhan)
                df_dv_clean.loc[mask, "ThoiGianDuyetGiaoViec"] = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                st.success(f"Đã phê duyệt hoàn tất đầu việc {ma_chon}!")

            _save_luu_giaoviec(p_luu, pending_sync_dir, df_kl_clean, df_dv_clean)
            st.rerun()

        if b2.button("↩️ Trả lại chỉnh sửa", use_container_width=True, key="gv_btn_reject_step"):
            mask = df_dv_clean["MaDauViecHeThong"].astype(str) == ma_chon
            df_dv_clean.loc[mask, "TrangThaiViec"] = "Trả lại chỉnh sửa giao việc"
            _save_luu_giaoviec(p_luu, pending_sync_dir, df_kl_clean, df_dv_clean)
            st.warning(f"Đã trả lại {ma_chon} để chỉnh sửa.")
            st.rerun()


def show_ketluan_giaoviec_page(base_dir, active_data_dir, current_user="System", current_role="NV", current_manv=None):
    shared_data_dir, pending_sync_dir, vanban_dir = _ensure_dirs(base_dir)

    p_ph = _tim_file_thamso_giaoviec(
        base_dir,
        active_data_dir,
        ["thamso_phonghub.xlsx", "Thamso_phonghub.xlsx", "ThamSo_PhongHUB.xlsx"],
    )
    p_cb = _tim_file_thamso_giaoviec(base_dir, active_data_dir, ["Thamso_canbo.xlsx"])
    p_dm = _tim_file_thamso_giaoviec(
        base_dir,
        active_data_dir,
        ["Thamso_daumuc_giaoviec.xlsx", "Thamso_giaoviec.xlsx", "Thamso_KM.xlsx"],
    )
    p_luu = os.path.join(shared_data_dir, "Ds_KetLuan_GiaoViec.xlsx")

    df_phonghub = pd.DataFrame(columns=["Tenphonghub", "Maphonghub", "TP", "PGĐPT"])
    if p_ph and os.path.exists(p_ph):
        try:
            df_phonghub = _load_phonghub_cached(p_ph)
        except Exception as e:
            st.warning(f"⚠️ Không đọc được `{os.path.basename(p_ph)}`: {e}")

    df_cb_gv = pd.DataFrame()
    if p_cb and os.path.exists(p_cb):
        try:
            df_cb_gv = _chuan_hoa_canbo_4cot(
                pd.read_excel(p_cb, dtype={"MaNV": str}, engine="openpyxl"),
                df_phonghub=df_phonghub,
            )
        except Exception as e:
            st.warning(f"⚠️ Không đọc được `Thamso_canbo.xlsx`: {e}")

    df_dm, df_pc = pd.DataFrame(), pd.DataFrame()
    if p_dm and os.path.exists(p_dm):
        try:
            df_dm, df_pc = _load_daumuc_giaoviec_cached(p_dm)
        except Exception as e:
            st.warning(f"⚠️ Không đọc được bảng tham số đầu việc `{os.path.basename(p_dm)}`: {e}")

    df_kl, df_dv = _load_luu_giaoviec(p_luu)
    df_kl = _chuan_hoa_df_chuoi(df_kl, _KL_TEXT_COLS)
    df_dv = _chuan_hoa_df_chuoi(df_dv, _DV_TEXT_COLS)

    nv_opts = df_cb_gv["_MA_NV"].tolist() if not df_cb_gv.empty else ["NV_001", "NV_002", "NV_003"]
    nv_labels = dict(zip(df_cb_gv["_MA_NV"], df_cb_gv["_LABEL_GV"])) if not df_cb_gv.empty else {m: m for m in nv_opts}

    if not df_phonghub.empty:
        phong_opts = [m for m in df_phonghub["Maphonghub"].tolist() if m]
        phong_labels = {
            r["Maphonghub"]: f"{r['Tenphonghub']} ({r['Maphonghub']})"
            for _, r in df_phonghub.iterrows()
            if r["Maphonghub"]
        }
    elif not df_cb_gv.empty:
        phong_opts = sorted([p for p in df_cb_gv["_MA_PHONG"].dropna().astype(str).str.strip().unique() if p])
        phong_labels = {p: p for p in phong_opts}
    else:
        phong_opts = ["QLHTCS", "QLVHHT", "NQ1", "HUB_NVC"]
        phong_labels = {
            "QLHTCS": "Quản lý hệ thống và chính sách (QLHTCS)",
            "QLVHHT": "Quản lý vận hành hệ thống (QLVHHT)",
            "NQ1": "Ngân quỹ 1 (NQ1)",
            "HUB_NVC": "HUB Nguyễn Văn Cừ (HUB_NVC)",
        }

    goi_y_ptp = _goi_y_nhom_canbo_theo_capbac(df_cb_gv, ["PTP", "PP", "PHÓ PHÒNG"])
    goi_y_tp = _goi_y_nhom_canbo_theo_capbac(df_cb_gv, ["TP", "TRƯỞNG PHÒNG"])
    goi_y_pgd = _goi_y_nhom_canbo_theo_capbac(df_cb_gv, ["PGĐ PT", "PGD PT", "PGĐ", "PHÓ GIÁM ĐỐC"])
    goi_y_gd = _goi_y_nhom_canbo_theo_capbac(df_cb_gv, ["GĐ", "GIÁM ĐỐC"])

    st.subheader("📋 QUẢN TRỊ KẾT LUẬN & GIAO VIỆC")
    tab1, tab2, tab3 = st.tabs(["✍️ Soạn thảo Kết luận & Giao việc", "✅ Danh sách & Phê duyệt", "📚 Kho văn bản"])

    with tab1:
        che_do_tab1 = st.radio(
            "Chọn nghiệp vụ thực hiện:",
            ["1 - Soạn thảo kết luận", "2 - Giao việc"],
            horizontal=True,
            key="gv_main_mode_radio",
        )
        st.markdown("---")
        if che_do_tab1.startswith("1"):
            _render_che_do_soan_ket_luan(
                df_kl, p_luu, pending_sync_dir, vanban_dir, nv_opts, nv_labels, current_user,
                phong_opts=phong_opts, phong_labels=phong_labels,
            )
        else:
            _render_che_do_giao_viec(
                df_kl, df_dv, p_luu, pending_sync_dir, nv_opts, nv_labels, phong_opts, phong_labels,
                df_cb_gv, df_phonghub, goi_y_ptp, goi_y_tp, goi_y_pgd, goi_y_gd,
                df_dm=df_dm, df_pc=df_pc,
            )

    with tab2:
        _render_danh_sach_va_duyet_viec(
            df_kl, df_dv, p_luu, pending_sync_dir, nv_labels,
            current_manv=current_manv, current_user=current_user, current_role=current_role,
        )

    with tab3:
        st.markdown("#### 📚 Kho văn bản đã lưu")
        if df_kl.empty:
            st.info("Chưa có văn bản kết luận nào.")
        else:
            st.dataframe(
                df_kl[[c for c in ["MaKetLuan", "SoHieu", "NgayHop", "TieuDe", "NguoiGiaoViec", "ThuKy", "TrangThaiDuyet", "NgayTao"] if c in df_kl.columns]],
                use_container_width=True,
                hide_index=True,
            )
            sel_id = st.selectbox("Chọn mã kết luận để đọc:", options=df_kl["MaKetLuan"].astype(str).tolist(), key="gv_tab3_sel")
            r_kl = df_kl[df_kl["MaKetLuan"].astype(str) == sel_id].iloc[0]
            txt = _build_vanban_text_from_row(r_kl, nv_labels=nv_labels)
            st.text_area("Nội dung kết luận đã lưu", value=txt, height=260, disabled=True, key="gv_tab3_txt")
            st.download_button(
                label=f"⬇️ Tải văn bản ({sel_id}.txt)",
                data=txt.encode("utf-8"),
                file_name=f"{sel_id}.txt",
                mime="text/plain",
                key=f"gv_dl_txt_{sel_id}",
            )