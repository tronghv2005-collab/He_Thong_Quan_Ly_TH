import streamlit as st
import pandas as pd
import numpy as np
from datetime import datetime, date
import os
import re
import html as html_lib
import tempfile
import openpyxl
from io import BytesIO
import gspread
from google.oauth2.service_account import Credentials

DENOMINATIONS = [500000, 200000, 100000, 50000, 20000, 10000, 5000, 2000, 1000]
GDV_CODES = {"990.1.gdv", "990.3.gdv", "990.5.gdv", "990.6.gdv", "990.7.gdv"}
HUB_CODES = {"990.1", "990.3", "990.5", "990.6", "990.7"}

GSHEET_SCOPES = [
    "https://www.googleapis.com/auth/spreadsheets",
    "https://www.googleapis.com/auth/drive",
]


def _norm_ma_dv(val):
    """
    Chuẩn hóa mã đơn vị thống nhất dạng dấu chấm chữ thường (vd: '990.1', '990.3', '990.1.gdv').
    Xử lý các dạng '990,1', '990.1.0', '990.0', dấu nháy đơn, khoảng trắng, nan/None.
    """
    if val is None:
        return ""
    if isinstance(val, (int, np.integer)):
        return str(int(val)).lower()
    if isinstance(val, (float, np.floating)):
        if np.isnan(val):
            return ""
        if float(val).is_integer():
            return str(int(round(val))).lower()
        return str(val).strip().replace(",", ".").lower()

    s = str(val).strip()
    if not s or s.lower() in ("nan", "none", "nat", "null"):
        return ""
    if s.startswith("'"):
        s = s[1:].strip()
    s = s.replace(",", ".")
    s = re.sub(r"\s*\.\s*", ".", s)
    s = re.sub(r"(\.0)+$", "", s)
    return s.strip().lower()


def _format_ma_dv_display(val):
    """
    Trả về chuỗi mã đơn vị hiển thị chuẩn dấu chấm ('990.1', '990.3', '990.1.GDV').
    """
    norm = _norm_ma_dv(val)
    if not norm:
        return ""
    parts = norm.split(".")
    if parts[-1] == "gdv":
        return ".".join(parts[:-1] + ["GDV"])
    return norm


def _parse_vn_number(val):
    if val is None or (isinstance(val, float) and np.isnan(val)):
        return 0.0
    if isinstance(val, (int, float)):
        return float(val)

    s = str(val).strip()
    if not s or s.lower() == "nan":
        return 0.0

    if re.fullmatch(r"[+-]?\d{1,3}(?:\.\d{3})+", s):
        return float(s.replace(".", ""))

    if re.fullmatch(r"[+-]?\d{1,3}(?:,\d{3})+", s):
        return float(s.replace(",", ""))

    if "." in s and "," in s:
        if s.rfind(",") > s.rfind("."):
            return float(s.replace(".", "").replace(",", "."))
        return float(s.replace(",", ""))

    if "." in s:
        parts = s.split(".")
        if len(parts[-1]) == 3 and all(len(p) == 3 for p in parts[1:]):
            return float(s.replace(".", ""))
        try:
            return float(s)
        except Exception:
            return 0.0

    if "," in s:
        parts = s.split(",")
        if len(parts[-1]) == 3 and all(len(p) == 3 for p in parts[1:]):
            return float(s.replace(",", ""))
        try:
            return float(s.replace(",", "."))
        except Exception:
            return 0.0

    try:
        return float(s)
    except Exception:
        return 0.0


def _clean_int_or_float(val):
    fval = _parse_vn_number(val)
    return int(round(fval)) if float(fval).is_integer() else float(fval)


def _get_writable_dir(preferred_dir, fallback_name):
    candidates = []
    if preferred_dir:
        candidates.append(str(preferred_dir))
    candidates.append(os.path.join(tempfile.gettempdir(), fallback_name))

    for p in candidates:
        try:
            os.makedirs(p, exist_ok=True)
            test_file = os.path.join(p, ".write_test")
            with open(test_file, "w", encoding="utf-8") as f:
                f.write("ok")
            os.remove(test_file)
            return p
        except Exception:
            continue
    return tempfile.gettempdir()


@st.cache_resource
def _get_gspread_client():
    if "gcp_service_account" not in st.secrets:
        raise RuntimeError("Thiếu cấu hình [gcp_service_account] trong Streamlit Secrets.")
    creds_dict = dict(st.secrets["gcp_service_account"])
    creds = Credentials.from_service_account_info(creds_dict, scopes=GSHEET_SCOPES)
    return gspread.authorize(creds)


def _resolve_sheet_id(secret_key, fallback_id=""):
    try:
        if secret_key in st.secrets and str(st.secrets[secret_key]).strip():
            return str(st.secrets[secret_key]).strip()
        for sec_name in ["gsheets", "sheets", "google_sheets"]:
            if sec_name in st.secrets and secret_key in st.secrets[sec_name]:
                val = str(st.secrets[sec_name][secret_key]).strip()
                if val:
                    return val
    except Exception:
        pass
    return str(fallback_id or "").strip()


@st.cache_data(ttl=60, show_spinner=False)
def _fetch_gsheet_matrix_cached(sheet_id):
    gc = _get_gspread_client()
    sh = gc.open_by_key(sheet_id)
    return sh.sheet1.get_all_values()


def clear_gsheet_cache():
    _fetch_gsheet_matrix_cached.clear()


def _matrix_to_df(values):
    if not values:
        return pd.DataFrame()
    headers = [str(h).strip() if str(h).strip() else f"Col_{i+1}" for i, h in enumerate(values[0])]
    rows = values[1:]
    if not rows:
        return pd.DataFrame(columns=headers)

    normalized_rows = []
    n_cols = len(headers)
    for r in rows:
        if len(r) < n_cols:
            r = r + [""] * (n_cols - len(r))
        elif len(r) > n_cols:
            r = r[:n_cols]
        normalized_rows.append(r)

    df = pd.DataFrame(normalized_rows, columns=headers)
    for col in df.columns:
        is_num = (
            col in [str(d) for d in DENOMINATIONS]
            or str(col).isdigit()
            or "THANH TIEN" in str(col)
            or "TONG" in str(col)
            or "_THU" in str(col)
            or col == "SO SEQ"
        )
        if is_num:
            df[col] = df[col].apply(
                lambda x: np.nan if str(x).strip() == "" or str(x).strip().lower() == "nan" else _parse_vn_number(x)
            )
    return df


def _ensure_ds_columns(df):
    """
    Không tự chèn thêm cột NOP KHO hoặc các cột phân quyền vào Ds_giaodichtienmoi
    để giữ nguyên cấu trúc bảng đã có sẵn trên Google Sheets.
    Chỉ đảm bảo các cột số liệu mệnh giá thu (_THU, TONG THU) nếu thật sự thiếu.
    """
    if df is None:
        return pd.DataFrame()
    df_out = df.copy()
    for col in [f"{mg}_THU" for mg in DENOMINATIONS] + ["TONG THU"]:
        if col not in df_out.columns:
            df_out[col] = 0.0
    return df_out


def _df_to_worksheet(ws, df):
    df_out = df.copy()
    for col in df_out.columns:
        is_num = (
            col in [str(d) for d in DENOMINATIONS]
            or str(col).isdigit()
            or "THANH TIEN" in str(col)
            or "TONG" in str(col)
            or "_THU" in str(col)
            or col == "SO SEQ"
        )
        if is_num:
            df_out[col] = pd.to_numeric(df_out[col], errors="coerce").fillna(0.0)
        else:
            df_out[col] = df_out[col].fillna("").astype(str)

    headers = [str(c) for c in df_out.columns]
    rows_list = []
    for _, row in df_out.iterrows():
        r_vals = []
        for col in df_out.columns:
            val = row[col]
            is_num = (
                col in [str(d) for d in DENOMINATIONS]
                or str(col).isdigit()
                or "THANH TIEN" in str(col)
                or "TONG" in str(col)
                or "_THU" in str(col)
                or col == "SO SEQ"
            )
            if is_num:
                try:
                    fval = float(val)
                    r_vals.append(int(fval) if fval.is_integer() else fval)
                except Exception:
                    r_vals.append(0)
            else:
                s_val = "" if pd.isna(val) or str(val).lower() == "nan" else str(val).strip()
                if col in ("DON VI XL", "MA KH CCCD") and s_val:
                    disp_code = _format_ma_dv_display(s_val)
                    if re.fullmatch(r"990\.\d+(?:\.GDV)?", disp_code, flags=re.IGNORECASE):
                        r_vals.append(f"'{disp_code}")
                    else:
                        r_vals.append(s_val)
                else:
                    r_vals.append(s_val)
        rows_list.append(r_vals)

    payload = [headers] + rows_list
    ws.clear()
    ws.update("A1", payload, value_input_option="USER_ENTERED")
    clear_gsheet_cache()


def _is_gdv_code(ma_val):
    s = _norm_ma_dv(ma_val)
    return s in GDV_CODES or s.endswith(".gdv")


def _is_hub_code(ma_val):
    s = _norm_ma_dv(ma_val)
    if s in HUB_CODES:
        return True
    if s.startswith("990.") and not s.endswith(".gdv"):
        parts = s.split(".")
        if len(parts) == 2 and parts[1].isdigit():
            return True
    return False


def _is_under_990(code_norm):
    s = _norm_ma_dv(code_norm)
    if not s or s == "990":
        return False
    if s.startswith("990."):
        return True
    if _detect_base_code(s) in HUB_CODES:
        return True
    return False


def _detect_base_code(raw_val):
    s = _norm_ma_dv(raw_val)
    if not s:
        return ""
    for code in ["990.1", "990.3", "990.5", "990.6", "990.7"]:
        if code in s:
            return code
    if "cơ sở 1" in s or "co so 1" in s:
        return "990.1"
    if "cơ sở 2" in s or "co so 2" in s:
        return "990.3"
    if "hp" in s or "hải phòng" in s:
        return "990.5"
    if "hđ" in s or "hd" in s or "hưng yên" in s:
        return "990.6"
    if "nvc" in s:
        return "990.7"
    if s.endswith(".gdv"):
        return s[:-4]
    return s


def _infer_don_vi_ql(ma_dv, ten_dv=""):
    s_ma = _norm_ma_dv(ma_dv)
    s_ten = str(ten_dv or "").strip().lower()

    if not s_ma or s_ma == "nan":
        return ""

    if s_ma == "990":
        return "990"

    for code in ["990.1", "990.3", "990.5", "990.6", "990.7"]:
        if s_ma == code or s_ma.startswith(f"{code}."):
            return code

    if "cơ sở 1" in s_ten or "co so 1" in s_ten or "194 trần quang khải" in s_ten:
        return "990.1"
    if "cơ sở 2" in s_ten or "co so 2" in s_ten:
        return "990.3"
    if "hp" in s_ten or "hải phòng" in s_ten:
        return "990.5"
    if "hđ" in s_ten or "hd" in s_ten or "hưng yên" in s_ten:
        return "990.6"
    if "nvc" in s_ten:
        return "990.7"

    return _detect_base_code(s_ma)


def _is_meta_text_header(header_val):
    h_norm = str(header_val or "").strip().lower().replace("_", " ")
    return h_norm in [
        "ma don vi",
        "mã đơn vị",
        "ten don vi",
        "tên đơn vị",
        "don vi ql",
        "đơn vị ql",
        "donvi ql",
        "don vi xl",
        "đơn vị xl",
        "donvi xl",
    ]


def _is_ma_dv_header(header_val):
    h_norm = str(header_val or "").strip().lower().replace("_", " ")
    return h_norm in [
        "ma don vi",
        "mã đơn vị",
        "don vi ql",
        "đơn vị ql",
        "donvi ql",
        "don vi xl",
        "đơn vị xl",
        "donvi xl",
    ]


def _ensure_gl_extra_columns(path_gl, sheet_id_gl=None, sync_gsheet=False):
    """
    Không chèn thêm cột DON VI XL / DON VI QL vào gl_tienmo để tránh phá cấu trúc báo cáo.
    Chỉ chuẩn hóa định dạng mã đơn vị ('990.1', '990.3'...) nếu file local đã tồn tại.
    """
    if not path_gl or not os.path.exists(path_gl):
        return

    wb = openpyxl.load_workbook(path_gl)
    ws = wb.active
    header_row_2 = [ws.cell(row=2, column=c).value for c in range(1, ws.max_column + 1)]

    changed = False
    for r in range(3, ws.max_row + 1):
        for c in range(1, ws.max_column + 1):
            h_name = header_row_2[c - 1] if (c - 1) < len(header_row_2) else ""
            if c == 1 or _is_ma_dv_header(h_name):
                cur_val = ws.cell(row=r, column=c).value
                norm_disp = _format_ma_dv_display(cur_val)
                if norm_disp and str(cur_val or "").strip() != norm_disp:
                    cell = ws.cell(row=r, column=c, value=norm_disp)
                    cell.number_format = "@"
                    changed = True

    if changed:
        wb.save(path_gl)
    if sync_gsheet and sheet_id_gl and changed:
        _push_local_gl_to_gsheet(path_gl, sheet_id_gl)


def _sync_gsheet_gl_to_local(path_gl, sheet_id_gl):
    """
    Tải dữ liệu từ Google Sheet gl_tienmo về file Excel local bằng openpyxl:
    - Giữ nguyên cấu trúc cột gốc của bảng.
    - Chuẩn hóa mã đơn vị về '990.1', '990.3'... dạng Text (@).
    - Giữ số lượng tờ/thành tiền dạng số nguyên sạch (#,##0), không sinh đuôi .0.
    """
    matrix = _fetch_gsheet_matrix_cached(sheet_id_gl)
    if not matrix:
        pd.DataFrame().to_excel(path_gl, index=False, header=False)
        return

    max_c = max(len(r) for r in matrix)
    header_row_2 = matrix[1] if len(matrix) > 1 else []

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Sheet1"

    for r_idx, r in enumerate(matrix):
        padded = (list(r) + [""] * (max_c - len(r)))[:max_c]
        for c_idx, cell_val in enumerate(padded):
            h_name = header_row_2[c_idx] if c_idx < len(header_row_2) else ""
            cell = ws.cell(row=r_idx + 1, column=c_idx + 1)

            if r_idx >= 2 and c_idx >= 2 and not _is_meta_text_header(h_name):
                num_val = _clean_int_or_float(cell_val)
                cell.value = num_val
                cell.number_format = "#,##0"
            elif r_idx >= 2 and (c_idx == 0 or _is_ma_dv_header(h_name)):
                disp_code = _format_ma_dv_display(cell_val)
                cell.value = disp_code if disp_code else str(cell_val or "").strip()
                cell.number_format = "@"
            else:
                cell.value = str(cell_val or "").strip()

    wb.save(path_gl)


def _push_local_gl_to_gsheet(path_gl, sheet_id_gl):
    """
    Đẩy dữ liệu từ file Excel local lên Google Sheet gl_tienmo:
    - Không gọi ws.clear() để giữ nguyên merge cells, định dạng ô, màu sắc và kẻ khung trên Google Sheet.
    - Ép kiểu văn bản ('990.1', '990.3'...) cho các cột mã đơn vị để không bị đổi thành dấu phẩy/số thập phân.
    """
    gc = _get_gspread_client()
    sh = gc.open_by_key(sheet_id_gl)
    ws = sh.sheet1

    wb = openpyxl.load_workbook(path_gl, data_only=False)
    ws_loc = wb.active

    max_r = ws_loc.max_row
    max_c = ws_loc.max_column
    if max_r == 0 or max_c == 0:
        return

    header_row_2 = [ws_loc.cell(row=2, column=c).value for c in range(1, max_c + 1)]
    out_matrix = []

    for r in range(1, max_r + 1):
        row_items = []
        for c in range(1, max_c + 1):
            val = ws_loc.cell(row=r, column=c).value
            h_name = header_row_2[c - 1] if (c - 1) < len(header_row_2) else ""
            is_meta = _is_meta_text_header(h_name)
            is_code_col = (c == 1) or _is_ma_dv_header(h_name)

            if r >= 3 and c >= 3 and not is_meta:
                row_items.append(_clean_int_or_float(val))
            elif r >= 3 and is_code_col:
                disp_code = _format_ma_dv_display(val)
                if disp_code:
                    row_items.append(f"'{disp_code}")
                else:
                    row_items.append("" if val is None else str(val).strip())
            else:
                if val is None or (isinstance(val, float) and np.isnan(val)):
                    row_items.append("")
                else:
                    row_items.append(str(val).strip())
        out_matrix.append(row_items)

    # Bảo toàn tiêu đề nhóm ở dòng 1 nếu đang trống
    if len(out_matrix) >= 1 and len(out_matrix[0]) >= 22:
        if not str(out_matrix[0][2]).strip():
            out_matrix[0][2] = "TRONG KHO"
        if not str(out_matrix[0][21]).strip():
            out_matrix[0][21] = "DON VI"

    if ws.row_count < max_r:
        ws.add_rows(max_r - ws.row_count)
    if ws.col_count < max_c:
        ws.add_cols(max_c - ws.col_count)

    end_col_letter = openpyxl.utils.get_column_letter(max_c)
    ws.update(f"A1:{end_col_letter}{max_r}", out_matrix, value_input_option="USER_ENTERED")
    clear_gsheet_cache()


def load_ds_gdtm(path_ds, sheet_id_ds=None):
    sid = sheet_id_ds or _resolve_sheet_id("SHEET_ID_DS_GDTM")
    if sid:
        values = _fetch_gsheet_matrix_cached(sid)
        df = _matrix_to_df(values)
        return _ensure_ds_columns(df)

    if os.path.exists(path_ds):
        df = pd.read_excel(path_ds)
        return _ensure_ds_columns(df)
    return _ensure_ds_columns(pd.DataFrame())


def save_ds_gdtm(df, path_ds, sheet_id_ds=None):
    df_clean = _ensure_ds_columns(df.copy())
    for col in df_clean.columns:
        if (
            col in DENOMINATIONS
            or str(col).isdigit()
            or "THANH TIEN" in str(col)
            or "TONG" in str(col)
            or "_THU" in str(col)
            or col == "SO SEQ"
        ):
            df_clean[col] = pd.to_numeric(df_clean[col], errors="coerce").fillna(0.0)

    sid = sheet_id_ds or _resolve_sheet_id("SHEET_ID_DS_GDTM")
    if sid:
        gc = _get_gspread_client()
        sh = gc.open_by_key(sid)
        _df_to_worksheet(sh.sheet1, df_clean)

    df_clean.to_excel(path_ds, index=False)


def sync_gl_from_gsheet(path_gl, sheet_id_gl=None):
    sid = sheet_id_gl or _resolve_sheet_id("SHEET_ID_TIENMO")
    if sid:
        _sync_gsheet_gl_to_local(path_gl, sid)
    elif os.path.exists(path_gl):
        _ensure_gl_extra_columns(path_gl, sheet_id_gl=None, sync_gsheet=False)


def push_gl_to_gsheet(path_gl, sheet_id_gl=None):
    sid = sheet_id_gl or _resolve_sheet_id("SHEET_ID_TIENMO")
    if sid:
        _push_local_gl_to_gsheet(path_gl, sid)


def _parse_int_formatted(val_raw):
    try:
        clean_str = str(val_raw or "").replace(",", "").strip()
        num_val = int(float(clean_str)) if clean_str else 0
        return max(0, num_val)
    except Exception:
        return 0


def get_list_accounts_from_gl(path_gl):
    accounts = []
    if os.path.exists(path_gl):
        try:
            wb = openpyxl.load_workbook(path_gl, data_only=True)
            ws = wb.active
            for r in range(3, ws.max_row + 1):
                ma_dv = ws.cell(row=r, column=1).value
                ten_dv = ws.cell(row=r, column=2).value
                if ma_dv is not None and str(ma_dv).strip() != "":
                    ma_clean = _format_ma_dv_display(ma_dv)
                    ten_clean = str(ten_dv).strip() if ten_dv else ""
                    if ma_clean:
                        accounts.append(f"{ma_clean} - {ten_clean}".strip(" -"))
        except Exception:
            pass
    return accounts


def _get_nop_kho_fund_options_from_gl(path_gl):
    """
    Lấy danh sách quỹ từ gl_tienmo (ví dụ 990.1.GDV, 990.3.GDV...) để chọn
    và map sang cột DON VI XL trên Ds_giaodichtienmoi.
    """
    fallback_funds = [
        "990.1.GDV - Quỹ GDV Cơ sở 1",
        "990.3.GDV - Quỹ GDV Cơ sở 2",
        "990.5.GDV - Quỹ GDV CS HP",
        "990.6.GDV - Quỹ GDV CS HĐ",
        "990.7.GDV - Quỹ GDV Hub NVC",
    ]
    accounts = get_list_accounts_from_gl(path_gl)
    funds = []
    seen = set()

    for acc in accounts:
        ma_part = acc.split(" - ")[0].strip()
        ma_norm = _norm_ma_dv(ma_part)
        if not ma_norm or ma_norm == "990" or ma_norm in seen:
            continue
        seen.add(ma_norm)
        funds.append(acc.strip(" -"))

    if not funds:
        return fallback_funds

    return funds


def get_donvi_denominations_from_gl(path_gl, kho_code):
    result = {mg: 0 for mg in DENOMINATIONS}
    if not kho_code or str(kho_code).strip() == "" or not os.path.exists(path_gl):
        return result

    try:
        wb = openpyxl.load_workbook(path_gl, data_only=True)
        ws = wb.active
        header_row = [ws.cell(row=2, column=c).value for c in range(1, ws.max_column + 1)]

        dv_to_cols = {}
        for col_idx_1based in range(22, ws.max_column + 1):
            val = header_row[col_idx_1based - 1]
            try:
                mg_val = int(float(val))
                if mg_val in DENOMINATIONS and mg_val not in dv_to_cols:
                    dv_to_cols[mg_val] = col_idx_1based
            except Exception:
                pass

        target_str = _norm_ma_dv(kho_code)
        target_row = None
        for r in range(3, ws.max_row + 1):
            cell_val = ws.cell(row=r, column=1).value
            if cell_val is not None and _norm_ma_dv(cell_val) == target_str:
                target_row = r
                break

        if target_row is not None:
            for mg in DENOMINATIONS:
                if mg in dv_to_cols:
                    val_to = ws.cell(row=target_row, column=dv_to_cols[mg]).value
                    so_to = int(round(_parse_vn_number(val_to)))
                    result[mg] = max(0, so_to)
    except Exception:
        pass

    return result


def apply_so_to_to_session_inputs(so_to_map, unit_mode="Số tờ"):
    for mg in DENOMINATIONS:
        so_to = int(so_to_map.get(mg, 0) or 0)
        if unit_mode.startswith("Số tờ"):
            st.session_state[f"to_{mg}"] = f"{so_to:,}"
        elif unit_mode.startswith("Theo Bó"):
            st.session_state[f"bo_{mg}"] = round(so_to / 1000.0, 2)
        else:
            st.session_state[f"bao_{mg}"] = round(so_to / 20000.0, 2)


def get_list_accounts_from_coso(path_coso):
    coso_accounts = []
    if os.path.exists(path_coso):
        try:
            df_cs = pd.read_excel(path_coso)
            df_cs.columns = [str(c).strip() for c in df_cs.columns]
            col_kho = next((c for c in df_cs.columns if "kho" in c.lower()), None)
            col_ten = next(
                (c for c in df_cs.columns if "tên" in c.lower() or "cơ sở" in c.lower() or "ten" in c.lower()),
                None,
            )

            if col_kho:
                for _, row in df_cs.iterrows():
                    m_kho = _format_ma_dv_display(row[col_kho])
                    t_kho = str(row[col_ten]).strip() if col_ten and pd.notna(row[col_ten]) else ""
                    if m_kho and _norm_ma_dv(m_kho) != "990":
                        coso_accounts.append(f"{m_kho} - {t_kho}".strip(" -"))
        except Exception:
            pass
    return coso_accounts


def get_canbo_info(param_dir, current_user):
    info = {"ma_nv": "", "ten_nv": "", "coso": "", "donvi": ""}
    path_canbo = os.path.join(param_dir, "Thamso_canbo.xlsx")
    if not os.path.exists(path_canbo):
        return info
    try:
        df_cb = pd.read_excel(path_canbo)
        df_cb.columns = [str(c).strip() for c in df_cb.columns]

        col_ma = next(
            (c for c in df_cb.columns if c.lower() in ["manv", "ma_nv", "ma cb", "macb", "mã cb", "mã cán bộ", "ma can bo"]),
            None,
        )
        col_ten = next(
            (c for c in df_cb.columns if c.lower() in ["tennv", "ten_nv", "ten cb", "tencb", "tên cb", "tên cán bộ", "ten can bo", "ho ten", "họ tên"]),
            None,
        )
        col_coso = next((c for c in df_cb.columns if c.lower() == "coso"), None)
        col_donvi = next(
            (c for c in df_cb.columns if c.lower() in ["donvi", "don_vi", "đơn vị", "ma_don_vi", "madonvi"]),
            None,
        )

        u_raw = str(current_user or "").strip()
        u_clean = u_raw.lower()
        u_code_part = u_raw.split(" - ")[0].strip().lower() if " - " in u_raw else u_clean

        for _, row in df_cb.iterrows():
            ma_val = str(row.get(col_ma, "")).strip() if col_ma else ""
            ten_val = str(row.get(col_ten, "")).strip() if col_ten else ""
            ma_low = ma_val.lower() if ma_val.lower() != "nan" else ""
            ten_low = ten_val.lower() if ten_val.lower() != "nan" else ""

            matched = False
            if u_clean and (
                u_clean == ma_low
                or u_clean == ten_low
                or (u_code_part and u_code_part == ma_low)
                or (u_low_check := (ma_low and ten_low and f"{ma_low} - {ten_low}" == u_clean))
                or (ten_low and u_clean in ten_low)
                or (u_clean and ten_low and ten_low in u_clean)
            ):
                matched = True

            if matched:
                if ma_val and ma_val.lower() != "nan":
                    info["ma_nv"] = ma_val
                if ten_val and ten_val.lower() != "nan":
                    info["ten_nv"] = ten_val
                if col_coso:
                    c_val = str(row.get(col_coso, "")).strip()
                    if c_val and c_val.lower() != "nan":
                        info["coso"] = _format_ma_dv_display(c_val) or c_val
                if col_donvi:
                    d_val = str(row.get(col_donvi, "")).strip()
                    if d_val and d_val.lower() != "nan":
                        info["donvi"] = _format_ma_dv_display(d_val) or d_val
                break
    except Exception:
        pass
    return info


def _format_actor_with_code(current_user, param_dir=None, canbo_info=None):
    """
    Trả về chuỗi định dạng 'MãCB - TênCB' để lưu vào Ds_giaodichtienmoi.
    Nếu không tìm thấy mã trong Thamso_canbo.xlsx thì giữ nguyên current_user.
    """
    u_str = "" if current_user is None else str(current_user).strip()
    if not u_str or u_str.lower() == "nan":
        return ""

    info = canbo_info if isinstance(canbo_info, dict) else {}
    if (not info.get("ma_nv") or not info.get("ten_nv")) and param_dir:
        fetched = get_canbo_info(param_dir, u_str)
        info = {
            "ma_nv": info.get("ma_nv") or fetched.get("ma_nv", ""),
            "ten_nv": info.get("ten_nv") or fetched.get("ten_nv", ""),
        }

    ma_nv = str(info.get("ma_nv") or "").strip()
    ten_nv = str(info.get("ten_nv") or "").strip()

    if ma_nv and ten_nv:
        if ma_nv.lower() in u_str.lower() and ten_nv.lower() in u_str.lower():
            return u_str
        return f"{ma_nv} - {ten_nv}"
    if ma_nv:
        if ma_nv.lower() == u_str.lower():
            return f"{ma_nv} - {u_str}"
        if u_str.lower().startswith(f"{ma_nv.lower()} -"):
            return u_str
        return f"{ma_nv} - {u_str}"
    return u_str


def _render_ng_info_card(ten_nv, ban_tt, dien_giai, title_prefix="🧾 Thông Tin NG"):
    """
    Hiển thị khối Thông tin NG ở đầu màn hình phê duyệt chia 2 dòng:
    - Dòng 1: Tên NV và Ban/TT
    - Dòng 2: Diễn Giải (hiển thị đầy đủ, xuống dòng rõ ràng, dễ đọc)
    """
    t_nv = str(ten_nv or "").strip()
    b_tt = str(ban_tt or "").strip()
    d_giai = str(dien_giai or "").strip()

    if not any([t_nv, b_tt, d_giai]):
        return

    safe_nv = html_lib.escape(t_nv or "—")
    safe_ban = html_lib.escape(b_tt or "—")
    safe_dg = html_lib.escape(d_giai or "—")

    st.markdown(
        f"""
        <div class="ng-review-card">
            <div class="ng-review-title">{html_lib.escape(title_prefix)}</div>
            <div class="ng-review-row-1">
                <div class="ng-review-field">
                    <span class="ng-review-label">👤 Tên NV:</span>
                    <span class="ng-review-val">{safe_nv}</span>
                </div>
                <div class="ng-review-field">
                    <span class="ng-review-label">🏛️ Ban/TT:</span>
                    <span class="ng-review-val">{safe_ban}</span>
                </div>
            </div>
            <div class="ng-review-row-2">
                <span class="ng-review-label">📝 Diễn Giải:</span>
                <div class="ng-review-dg-box">{safe_dg}</div>
            </div>
        </div>
        """,
        unsafe_allow_html=True,
    )


def _resolve_user_don_vi_xl(current_user, role_upper, canbo_info):
    raw_dv = str(canbo_info.get("donvi") or "").strip()
    raw_cs = str(canbo_info.get("coso") or "").strip()

    if raw_dv and raw_dv.lower() != "nan":
        return raw_dv
    if role_upper == "LĐ_HUB" and raw_cs and raw_cs.lower() != "nan":
        return raw_cs
    if raw_cs and raw_cs.lower() != "nan":
        base = _detect_base_code(raw_cs)
        if base:
            return f"{base}.GDV" if role_upper in ["NV", "GDV", "KSV"] else base
    return ""


def _filter_tx_report_by_role(df_tx, role_upper, canbo_info):
    if df_tx is None or df_tx.empty:
        return df_tx.copy() if df_tx is not None else pd.DataFrame()

    if role_upper in ["GIÁM ĐỐC", "LĐTT", "ADMIN"]:
        return df_tx.copy()

    col_dv = "DON VI XL" if "DON VI XL" in df_tx.columns else ("DON VI LY" if "DON VI LY" in df_tx.columns else None)
    if not col_dv:
        return df_tx.iloc[0:0].copy()

    if role_upper == "LĐ_HUB":
        base_code = _detect_base_code(canbo_info.get("coso") or canbo_info.get("donvi"))
        if base_code in ["990.1", "990.3", "990.5", "990.6", "990.7"]:
            allowed = {base_code, f"{base_code}.gdv"}
            return df_tx[df_tx[col_dv].apply(_norm_ma_dv).isin(allowed)].copy()
        return df_tx.iloc[0:0].copy()

    if role_upper == "NV":
        base_code = _detect_base_code(canbo_info.get("donvi") or canbo_info.get("coso"))
        if base_code in ["990.1", "990.3", "990.5", "990.6", "990.7"]:
            allowed = {base_code, f"{base_code}.gdv"}
            return df_tx[df_tx[col_dv].apply(_norm_ma_dv).isin(allowed)].copy()
        return df_tx.iloc[0:0].copy()

    raw_dv = _norm_ma_dv(canbo_info.get("donvi") or canbo_info.get("coso"))
    if raw_dv:
        base_code = _detect_base_code(raw_dv)
        allowed = {raw_dv, base_code, f"{base_code}.gdv"} - {""}
        return df_tx[df_tx[col_dv].apply(_norm_ma_dv).isin(allowed)].copy()
    return df_tx.iloc[0:0].copy()


def _filter_gl_rows_by_role(rows_data, headers, role_upper, canbo_info):
    if not rows_data:
        return rows_data

    if role_upper in ["GIÁM ĐỐC", "LĐTT", "ADMIN"]:
        return rows_data

    don_vi_ql_idx = None
    for idx, h in enumerate(headers):
        h_norm = str(h or "").strip().lower().replace("_", " ")
        if h_norm in ["don vi ql", "đơn vị ql", "donvi ql", "don vi xl", "đơn vị xl", "donvi xl"]:
            don_vi_ql_idx = idx
            break

    if role_upper == "LĐ_HUB":
        base_code = _detect_base_code(canbo_info.get("coso") or canbo_info.get("donvi"))
        if base_code not in ["990.1", "990.3", "990.5", "990.6", "990.7"]:
            return []
        if don_vi_ql_idx is not None:
            return [
                r for r in rows_data
                if don_vi_ql_idx < len(r) and _detect_base_code(r[don_vi_ql_idx]) == base_code
            ]
        allowed_codes = {base_code, f"{base_code}.gdv"}
        return [
            r for r in rows_data
            if len(r) > 0 and _norm_ma_dv(r[0]) in allowed_codes
        ]

    if role_upper == "NV":
        base_code = _detect_base_code(canbo_info.get("donvi") or canbo_info.get("coso"))
        if base_code in ["990.1", "990.3", "990.5", "990.6", "990.7"]:
            target_gdv = f"{base_code}.gdv"
            return [
                r for r in rows_data
                if len(r) > 0 and _norm_ma_dv(r[0]) == target_gdv
            ]
        return []

    if role_upper == "LĐCN":
        raw_dv = _norm_ma_dv(canbo_info.get("donvi") or canbo_info.get("coso"))
        base_code = _detect_base_code(raw_dv)
        allowed = {raw_dv, base_code} - {""}
        result_rows = []
        for r in rows_data:
            ma_dv_cell = _norm_ma_dv(r[0]) if len(r) > 0 else ""
            dv_ql_cell = _norm_ma_dv(r[don_vi_ql_idx]) if (don_vi_ql_idx is not None and don_vi_ql_idx < len(r)) else ""
            if ma_dv_cell in allowed or (dv_ql_cell and dv_ql_cell in allowed):
                result_rows.append(r)
        return result_rows

    raw_dv = _norm_ma_dv(canbo_info.get("donvi") or canbo_info.get("coso"))
    if raw_dv:
        return [r for r in rows_data if len(r) > 0 and _norm_ma_dv(r[0]) == raw_dv]
    return []


def _get_row_index_by_ma_dv(ws, kho_code):
    target = _norm_ma_dv(kho_code)
    if not target or target == "nan":
        return None
    for r in range(3, ws.max_row + 1):
        cell_val = ws.cell(row=r, column=1).value
        if cell_val is not None and _norm_ma_dv(cell_val) == target:
            return r
    return None


def _get_block_mg_cols(ws, start_col, end_col):
    header_row = [ws.cell(row=2, column=c).value for c in range(1, ws.max_column + 1)]
    cols_map = {}
    for col_idx in range(start_col, min(end_col, ws.max_column) + 1):
        val = header_row[col_idx - 1]
        try:
            mg_val = int(float(val))
            if mg_val in DENOMINATIONS:
                cols_map[mg_val] = {
                    "to_col": col_idx,
                    "tt_col": col_idx + 1,
                }
        except Exception:
            pass
    return cols_map


def _extract_row_ccmg(row_series):
    ccmg = {}
    for mg in DENOMINATIONS:
        val_to = 0.0
        if mg in row_series and pd.notna(row_series[mg]):
            val_to = row_series[mg]
        elif str(mg) in row_series and pd.notna(row_series[str(mg)]):
            val_to = row_series[str(mg)]
        ccmg[mg] = _parse_vn_number(val_to)
    return ccmg


def _get_outflow_dv_targets_8_cases(thu_chi_val, loai_nv_val, don_vi_xl_val, ma_kh_val):
    tc = str(thu_chi_val or "").strip().upper()
    lnv = str(loai_nv_val or "").strip()
    dvxl = _norm_ma_dv(don_vi_xl_val)
    makh = _norm_ma_dv(ma_kh_val)

    targets = []
    if tc != "CHI":
        return targets

    if lnv == "Điều chuyển CN":
        if dvxl and dvxl != "990":
            targets.append((dvxl, "DON VI XL", "DON VI"))
    elif lnv == "Chi nhánh":
        if dvxl and dvxl != "990":
            targets.append((dvxl, "DON VI XL", "TRONG KHO"))
        if makh:
            targets.append((makh, "MA KH CCCD", "DON VI"))
    elif lnv == "Nội bộ":
        if dvxl and dvxl != "990":
            targets.append((dvxl, "DON VI XL", "TRONG KHO"))
            targets.append((dvxl, "DON VI XL", "DON VI"))
    elif lnv == "Tạm ứng":
        if dvxl and dvxl != "990":
            targets.append((dvxl, "DON VI XL", "TRONG KHO"))
            targets.append((dvxl, "DON VI XL", "DON VI"))
    elif lnv in ["Cá Nhân", "NG"]:
        if dvxl and dvxl != "990":
            if _is_gdv_code(dvxl):
                targets.append((dvxl, "DON VI XL", "DON VI"))
            else:
                targets.append((dvxl, "DON VI XL", "TRONG KHO"))
                targets.append((dvxl, "DON VI XL", "DON VI"))

    return targets


def compute_pending_outflow_by_status(df_tx, exclude_seq=None):
    pending_duyet = {}
    pending_cho = {}

    if df_tx is None or df_tx.empty or "TRANG THAI" not in df_tx.columns:
        return pending_duyet, pending_cho

    for _, r in df_tx.iterrows():
        stt = str(r.get("TRANG THAI", "")).strip()
        if stt not in ["Duyệt", "Chờ Phê Duyệt"]:
            continue
        if exclude_seq is not None and pd.notna(r.get("SO SEQ")):
            try:
                if float(r.get("SO SEQ")) == float(exclude_seq):
                    continue
            except Exception:
                pass

        ccmg = _extract_row_ccmg(r)
        out_targets = _get_outflow_dv_targets_8_cases(
            r.get("THU CHI", ""),
            r.get("LOAI NV", ""),
            r.get("DON VI XL", ""),
            r.get("MA KH CCCD", ""),
        )
        bucket = pending_duyet if stt == "Duyệt" else pending_cho
        for code_norm, _, block_name in out_targets:
            if not code_norm:
                continue
            for mg in DENOMINATIONS:
                so_to = float(ccmg.get(mg, 0) or 0)
                if so_to > 0:
                    k = (code_norm, block_name, mg)
                    bucket[k] = bucket.get(k, 0.0) + so_to

    return pending_duyet, pending_cho


def validate_chi_kha_dung(
    path_gl,
    thu_chi_val,
    loai_nv_val,
    don_vi_xl_val,
    ma_kh_val,
    ccmg_data,
    df_all_tx=None,
    exclude_seq=None,
):
    tc = str(thu_chi_val or "").strip().upper()
    lnv = str(loai_nv_val or "").strip()
    dvxl = str(don_vi_xl_val or "").strip()
    makh = str(ma_kh_val or "").strip()

    if _norm_ma_dv(dvxl) == "990":
        return False, "❌ Không hợp lệ: '990' là kho tổng (tổng hợp các kho con), không thể là DON VI XL."

    if tc != "CHI":
        return True, ""

    if not os.path.exists(path_gl):
        return False, "❌ Không Đủ Chi: Không tìm thấy file Sổ cái gl_tienmo."

    try:
        wb = openpyxl.load_workbook(path_gl, data_only=True)
        ws = wb.active
    except Exception as e:
        return False, f"❌ Không thể đọc file Sổ cái gl_tienmo để kiểm tra tồn: {e}"

    tk_map = _get_block_mg_cols(ws, 3, 20)
    dv_map = _get_block_mg_cols(ws, 22, 39)
    pending_duyet, pending_cho = compute_pending_outflow_by_status(df_all_tx, exclude_seq=exclude_seq)

    idx_990 = _get_row_index_by_ma_dv(ws, "990")
    targets = _get_outflow_dv_targets_8_cases(tc, lnv, dvxl, makh)

    for code_norm, role_label, block_name in targets:
        raw_code = dvxl if role_label == "DON VI XL" else makh
        row_idx = _get_row_index_by_ma_dv(ws, raw_code)
        active_map = tk_map if block_name == "TRONG KHO" else dv_map

        check_list = [(code_norm, raw_code, row_idx, f"{role_label} '{raw_code}'")]
        affects_990 = False
        if _is_under_990(code_norm) and not _is_gdv_code(code_norm):
            if lnv in ["Điều chuyển CN", "Tạm ứng", "Cá Nhân", "NG"] and block_name == "DON VI":
                affects_990 = True
            elif lnv in ["Tạm ứng", "Cá Nhân", "NG"] and block_name == "TRONG KHO":
                affects_990 = True
        if affects_990:
            check_list.append(("990", "990", idx_990, f"Kho tổng '990' (do '{raw_code}' trừ)"))

        for chk_norm, chk_raw, chk_row, chk_label in check_list:
            for mg in DENOMINATIONS:
                yc = float(ccmg_data.get(mg, 0) or 0)
                if yc > 0:
                    if chk_row is None:
                        return False, (
                            f"❌ Không Đủ Chi tại {chk_label} (Khối {block_name}): "
                            f"Không tìm thấy dòng trên Sổ cái (Mệnh giá {mg:,} VNĐ: yêu cầu {int(yc):,} tờ)."
                        )
                    to_col = active_map.get(mg, {}).get("to_col")
                    if not to_col:
                        return False, f"❌ Không Đủ Chi tại {chk_label}: Thiếu cột {block_name} mệnh giá {mg:,} VNĐ."

                    hien_co = _parse_vn_number(ws.cell(row=chk_row, column=to_col).value)
                    da_duyet = float(pending_duyet.get((chk_norm, block_name, mg), 0.0))
                    da_cho = float(pending_cho.get((chk_norm, block_name, mg), 0.0))
                    kha_dung = hien_co - (da_duyet + da_cho)

                    if kha_dung < yc:
                        thieu = yc - max(0.0, kha_dung)
                        return False, (
                            f"❌ Không Đủ Chi tại {chk_label} - Khối {block_name} "
                            f"(Mệnh giá {mg:,} VNĐ: Tồn GL {int(hien_co):,} tờ; GD 'Duyệt' giữ {int(da_duyet):,} tờ + "
                            f"GD 'Chờ Phê Duyệt' giữ {int(da_cho):,} tờ => Khả dụng {int(kha_dung):,} tờ, "
                            f"yêu cầu {int(yc):,} tờ, thiếu {int(thieu):,} tờ)."
                        )

    return True, ""


def execute_hach_toan_kho(path_gl, row_item, ccmg_data, df_all_tx=None, current_seq=None, sheet_id_gl=None):
    if not os.path.exists(path_gl):
        return False, "File Sổ cái gl_tienmo không tồn tại!"

    try:
        wb = openpyxl.load_workbook(path_gl)
        ws = wb.active
    except Exception as e:
        return False, f"Không thể mở file Sổ cái gl_tienmo: {e}"

    header_row_2 = [ws.cell(row=2, column=c).value for c in range(1, ws.max_column + 1)]
    for r in range(3, ws.max_row + 1):
        for c in range(3, ws.max_column + 1):
            h_name = header_row_2[c - 1] if (c - 1) < len(header_row_2) else ""
            if _is_meta_text_header(h_name):
                continue
            cell = ws.cell(row=r, column=c)
            if cell.value is None or str(cell.value).strip() == "" or str(cell.value).strip().lower() == "nan":
                cell.value = 0
            else:
                cell.value = _clean_int_or_float(cell.value)

    thu_chi = str(row_item.get("THU CHI", "")).strip().upper()
    loai_nv = str(row_item.get("LOAI NV", "")).strip()
    don_vi_xl = str(row_item.get("DON VI XL", "")).strip()
    ma_kh = str(row_item.get("MA KH CCCD", "")).strip()

    if _norm_ma_dv(don_vi_xl) == "990":
        return False, "❌ Lỗi: '990' là kho tổng hợp (các kho con), không bao giờ là DON VI XL."

    ok_check, msg_check = validate_chi_kha_dung(
        path_gl,
        thu_chi_val=thu_chi,
        loai_nv_val=loai_nv,
        don_vi_xl_val=don_vi_xl,
        ma_kh_val=ma_kh,
        ccmg_data=ccmg_data,
        df_all_tx=df_all_tx,
        exclude_seq=current_seq,
    )
    if not ok_check:
        return False, msg_check

    tk_map = _get_block_mg_cols(ws, 3, 20)
    dv_map = _get_block_mg_cols(ws, 22, 39)

    idx_990 = _get_row_index_by_ma_dv(ws, "990")
    idx_dvxl = _get_row_index_by_ma_dv(ws, don_vi_xl)
    idx_makh = _get_row_index_by_ma_dv(ws, ma_kh)

    def apply_delta_block_wb(target_row, is_tang, delta_dict, kho_block_map, sum_col_idx):
        if target_row is None:
            return
        total_tt_delta = 0
        for mg in DENOMINATIONS:
            so_to = float(delta_dict.get(mg, 0) or 0)
            if so_to == 0:
                continue
            thanh_tien = so_to * mg
            total_tt_delta += thanh_tien if is_tang else -thanh_tien

            if mg in kho_block_map:
                to_col = kho_block_map[mg]["to_col"]
                tt_col = kho_block_map[mg]["tt_col"]

                cur_to = _parse_vn_number(ws.cell(row=target_row, column=to_col).value)
                new_to = (cur_to + so_to) if is_tang else max(0.0, cur_to - so_to)
                new_to_clean = int(round(new_to)) if float(new_to).is_integer() else new_to
                cell_to = ws.cell(row=target_row, column=to_col, value=new_to_clean)
                cell_to.number_format = "#,##0"

                cur_tt = _parse_vn_number(ws.cell(row=target_row, column=tt_col).value)
                new_tt = (cur_tt + thanh_tien) if is_tang else max(0.0, cur_tt - thanh_tien)
                new_tt_clean = int(round(new_tt)) if float(new_tt).is_integer() else new_tt
                cell_tt = ws.cell(row=target_row, column=tt_col, value=new_tt_clean)
                cell_tt.number_format = "#,##0"

        if sum_col_idx <= ws.max_column:
            cur_sum = _parse_vn_number(ws.cell(row=target_row, column=sum_col_idx).value)
            new_sum = max(0.0, cur_sum + total_tt_delta)
            new_sum_clean = int(round(new_sum)) if float(new_sum).is_integer() else new_sum
            cell_sum = ws.cell(row=target_row, column=sum_col_idx, value=new_sum_clean)
            cell_sum.number_format = "#,##0"

    dvxl_norm = _norm_ma_dv(don_vi_xl)
    is_dvxl_gdv = _is_gdv_code(dvxl_norm)
    is_dvxl_kho_con = dvxl_norm in HUB_CODES or (not is_dvxl_gdv and _is_under_990(dvxl_norm))

    # 1. THU + NHNN
    if thu_chi == "THU" and loai_nv == "NHNN":
        apply_delta_block_wb(idx_990, True, ccmg_data, tk_map, 21)
        apply_delta_block_wb(idx_990, True, ccmg_data, dv_map, 40)
        apply_delta_block_wb(idx_dvxl, True, ccmg_data, tk_map, 21)
        apply_delta_block_wb(idx_dvxl, True, ccmg_data, dv_map, 40)

    # 2. THU + Chi nhánh
    elif thu_chi == "THU" and loai_nv == "Chi nhánh":
        apply_delta_block_wb(idx_990, True, ccmg_data, tk_map, 21)
        apply_delta_block_wb(idx_dvxl, True, ccmg_data, tk_map, 21)
        if idx_makh is not None:
            apply_delta_block_wb(idx_makh, True, ccmg_data, dv_map, 40)

    # 3. CHI + Điều chuyển CN
    elif thu_chi == "CHI" and loai_nv == "Điều chuyển CN":
        if idx_dvxl is None:
            return False, f"Lỗi: Đơn vị xử lý '{don_vi_xl}' không có sẵn trên Sổ cái gl_tienmo!"
        apply_delta_block_wb(idx_dvxl, False, ccmg_data, dv_map, 40)
        if not is_dvxl_gdv and idx_990 is not None:
            apply_delta_block_wb(idx_990, False, ccmg_data, dv_map, 40)
        if idx_makh is not None:
            apply_delta_block_wb(idx_makh, True, ccmg_data, dv_map, 40)

    # 4. CHI + Chi nhánh
    elif thu_chi == "CHI" and loai_nv == "Chi nhánh":
        if idx_dvxl is None:
            return False, f"Lỗi: Đơn vị xử lý '{don_vi_xl}' không có sẵn trên Sổ cái gl_tienmo!"
        apply_delta_block_wb(idx_990, False, ccmg_data, tk_map, 21)
        apply_delta_block_wb(idx_dvxl, False, ccmg_data, tk_map, 21)
        if idx_makh is not None:
            apply_delta_block_wb(idx_makh, False, ccmg_data, dv_map, 40)

    # 5. CHI + Nội bộ
    elif thu_chi == "CHI" and loai_nv == "Nội bộ":
        if idx_dvxl is None:
            return False, f"Lỗi: Đơn vị xử lý '{don_vi_xl}' không có sẵn trên Sổ cái gl_tienmo!"
        apply_delta_block_wb(idx_dvxl, False, ccmg_data, tk_map, 21)
        apply_delta_block_wb(idx_dvxl, False, ccmg_data, dv_map, 40)
        if idx_makh is not None:
            apply_delta_block_wb(idx_makh, True, ccmg_data, tk_map, 21)
            apply_delta_block_wb(idx_makh, True, ccmg_data, dv_map, 40)

    # 6. CHI + Tạm ứng
    elif thu_chi == "CHI" and loai_nv == "Tạm ứng":
        if idx_dvxl is None:
            return False, f"Lỗi: Đơn vị xử lý '{don_vi_xl}' không có sẵn trên Sổ cái gl_tienmo!"
        apply_delta_block_wb(idx_990, False, ccmg_data, tk_map, 21)
        apply_delta_block_wb(idx_990, False, ccmg_data, dv_map, 40)
        apply_delta_block_wb(idx_dvxl, False, ccmg_data, tk_map, 21)
        apply_delta_block_wb(idx_dvxl, False, ccmg_data, dv_map, 40)
        if idx_makh is not None:
            apply_delta_block_wb(idx_makh, True, ccmg_data, dv_map, 40)

    # 7 & 8. CHI + Cá Nhân / NG
    elif thu_chi == "CHI" and loai_nv in ["Cá Nhân", "NG"]:
        if idx_dvxl is None:
            return False, f"Lỗi: Đơn vị xử lý '{don_vi_xl}' không có sẵn trên Sổ cái gl_tienmo!"
        if is_dvxl_gdv:
            apply_delta_block_wb(idx_dvxl, False, ccmg_data, dv_map, 40)
        elif is_dvxl_kho_con:
            apply_delta_block_wb(idx_990, False, ccmg_data, tk_map, 21)
            apply_delta_block_wb(idx_990, False, ccmg_data, dv_map, 40)
            apply_delta_block_wb(idx_dvxl, False, ccmg_data, tk_map, 21)
            apply_delta_block_wb(idx_dvxl, False, ccmg_data, dv_map, 40)
        else:
            apply_delta_block_wb(idx_dvxl, False, ccmg_data, dv_map, 40)

    # THU + Hoàn ứng
    elif thu_chi == "THU" and loai_nv == "Hoàn ứng":
        if idx_dvxl is None:
            return False, f"Lỗi: Đơn vị xử lý '{don_vi_xl}' không có sẵn trên Sổ cái gl_tienmo!"
        apply_delta_block_wb(idx_990, True, ccmg_data, tk_map, 21)
        apply_delta_block_wb(idx_990, True, ccmg_data, dv_map, 40)
        apply_delta_block_wb(idx_dvxl, True, ccmg_data, tk_map, 21)
        apply_delta_block_wb(idx_dvxl, True, ccmg_data, dv_map, 40)
        if idx_makh is not None:
            apply_delta_block_wb(idx_makh, False, ccmg_data, dv_map, 40)

    else:
        return False, f"Chưa hỗ trợ cặp nghiệp vụ THU CHI='{thu_chi}' và LOAI NV='{loai_nv}'."

    _ensure_gl_extra_columns(path_gl, sheet_id_gl=sheet_id_gl, sync_gsheet=False)
    wb.save(path_gl)
    push_gl_to_gsheet(path_gl, sheet_id_gl=sheet_id_gl)
    return True, "Hạch toán đúng dòng trên Sổ cái và cập nhật Google Sheet gl_tienmo thành công!"


def _aggregate_nop_kho_for_user(df_tx, don_vi_xl_user, ngay_lam_viec):
    """
    Chỉ lấy giao dịch có:
    - DON VI XL khớp với mã quỹ được chọn (don_vi_xl_user)
    - LOAI NV thuộc ['Cá Nhân', 'NG']
    - Cột NOP KHO đang trắng
    - NGAY HIEU LUC == ngay_lam_viec
    Không đụng tới sổ cái gl_tienmo. Đọc thẳng SỐ TỜ từ các cột {mg}_THU.
    """
    empty_to = {mg: 0 for mg in DENOMINATIONS}
    empty_tt = {mg: 0 for mg in DENOMINATIONS}

    dv_target = _norm_ma_dv(don_vi_xl_user)
    if df_tx is None or df_tx.empty or not dv_target:
        return pd.DataFrame(), empty_to, empty_tt, 0

    df_work = _ensure_ds_columns(df_tx.copy())

    dv_series = df_work.get("DON VI XL", pd.Series("", index=df_work.index)).apply(_norm_ma_dv)
    mask_dv = dv_series == dv_target

    loai_nv_series = df_work.get("LOAI NV", pd.Series("", index=df_work.index)).astype(str).str.strip().str.lower()
    mask_loai = loai_nv_series.isin(["cá nhân", "ca nhan", "ng"])

    if "NOP KHO" in df_work.columns:
        nop_kho_series = df_work["NOP KHO"].fillna("").astype(str).str.strip()
        mask_nop_trang = nop_kho_series.isin(["", "nan", "none", "nat"])
    else:
        mask_nop_trang = pd.Series(True, index=df_work.index)

    target_date = ngay_lam_viec.date() if isinstance(ngay_lam_viec, datetime) else ngay_lam_viec
    hl_dates = pd.to_datetime(df_work.get("NGAY HIEU LUC", pd.Series(dtype=str)), errors="coerce").dt.date
    mask_ngay = hl_dates == target_date

    df_matched = df_work[mask_dv & mask_loai & mask_nop_trang & mask_ngay].copy()

    so_to_nop_map = {mg: 0 for mg in DENOMINATIONS}
    thanh_tien_map = {mg: 0 for mg in DENOMINATIONS}
    tong_tien = 0

    if not df_matched.empty:
        for mg in DENOMINATIONS:
            col_thu = f"{mg}_THU"
            sum_so_to = sum(_parse_vn_number(v) for v in df_matched[col_thu].tolist()) if col_thu in df_matched.columns else 0.0
            so_to = max(0, int(round(sum_so_to)))
            tt = so_to * mg
            so_to_nop_map[mg] = so_to
            thanh_tien_map[mg] = tt
            tong_tien += tt

    return df_matched, so_to_nop_map, thanh_tien_map, tong_tien


def _build_nop_kho_a4_html(ngay_lam_viec, don_vi_xl_label, nguoi_lap, so_to_nop_map, thanh_tien_map, tong_tien, so_gd):
    sorted_denoms = sorted(DENOMINATIONS, reverse=True)
    rows_html = []
    for mg in sorted_denoms:
        so_to = int(_parse_vn_number(so_to_nop_map.get(mg, 0)))
        tt = int(_parse_vn_number(thanh_tien_map.get(mg, so_to * mg)))
        rows_html.append(
            f"""
            <tr>
                <td class="num-right">{mg:,}</td>
                <td class="num-right">{so_to:,}</td>
                <td class="num-right">{tt:,}</td>
            </tr>
            """
        )

    ngay_str = ngay_lam_viec.strftime("%d/%m/%Y") if hasattr(ngay_lam_viec, "strftime") else str(ngay_lam_viec)

    return f"""
<!DOCTYPE html>
<html lang="vi">
<head>
<meta charset="utf-8" />
<title>NỘP TIỀN VỀ KHO - {don_vi_xl_label} - {ngay_str}</title>
<style>
  @page {{
    size: A4 portrait;
    margin: 14mm 12mm;
  }}
  body {{
    font-family: "Times New Roman", Times, serif;
    color: #000000;
    margin: 0;
    padding: 12px;
    font-size: 13pt;
  }}
  .doc-title {{
    text-align: center;
    font-weight: 700;
    font-size: 18pt;
    margin: 0 0 8px 0;
    letter-spacing: 0.5px;
  }}
  .meta-line {{
    text-align: center;
    margin: 0 0 14px 0;
    font-size: 12.5pt;
  }}
  table {{
    width: 100%;
    border-collapse: collapse;
    font-size: 12.5pt;
  }}
  th, td {{
    border: 1px solid #000000;
    padding: 7px 10px;
  }}
  th {{
    text-align: center;
    font-weight: 700;
    background-color: #f3f4f6;
  }}
  .num-right {{
    text-align: right;
  }}
  .total-row td {{
    font-weight: 700;
    background-color: #fafafa;
  }}
  .sign-table {{
    width: 100%;
    border-collapse: collapse;
    border: none;
    margin-top: 24px;
    font-size: 13pt;
  }}
  .sign-table td {{
    border: none;
    padding: 4px 8px;
    text-align: center;
    vertical-align: top;
    width: 50%;
  }}
  .sign-space {{
    height: 64px;
  }}
  .print-btn-bar {{
    margin-bottom: 12px;
    text-align: right;
  }}
  .print-btn {{
    padding: 8px 16px;
    font-size: 12pt;
    font-weight: 600;
    cursor: pointer;
    background: #1d4ed8;
    color: #ffffff;
    border: none;
    border-radius: 6px;
  }}
  @media print {{
    .no-print {{
      display: none !important;
    }}
    body {{
      padding: 0;
    }}
  }}
</style>
</head>
<body>
  <div class="print-btn-bar no-print">
    <button class="print-btn" onclick="window.print()">🖨️ In Bảng Nộp Tiền Về Kho (A4 Dọc)</button>
  </div>
  <div class="doc-title">NỘP TIỀN VỀ KHO</div>
  <div class="meta-line">Quỹ / Đơn vị xử lý (DON VI XL): <strong>{don_vi_xl_label}</strong> | Ngày hiệu lực: <strong>{ngay_str}</strong> | Số GD: <strong>{so_gd:,}</strong> | Cán bộ: <strong>{nguoi_lap}</strong></div>
  <table>
    <thead>
      <tr>
        <th>MỆNH GIÁ</th>
        <th>SỐ TỜ</th>
        <th>THÀNH TIỀN</th>
      </tr>
    </thead>
    <tbody>
      {''.join(rows_html)}
      <tr class="total-row">
        <td colspan="2">TỔNG TIỀN</td>
        <td class="num-right">{int(round(tong_tien)):,}</td>
      </tr>
    </tbody>
  </table>
  <table class="sign-table">
    <tr>
      <td><strong>Người lập bảng kê</strong></td>
      <td><strong>Kiểm soát / Xác nhận</strong></td>
    </tr>
    <tr>
      <td class="sign-space"></td>
      <td class="sign-space"></td>
    </tr>
  </table>
</body>
</html>
"""


def _build_phieu_chi_a4_html(ten_kh, doi_so_to_map, nop_so_to_map, tong_nop_override=None):
    sorted_denoms = sorted(DENOMINATIONS, reverse=True)
    tong_doi_tt = 0
    tong_nop_tt = 0
    rows_html = []

    for mg in sorted_denoms:
        so_to_doi = int(_parse_vn_number(doi_so_to_map.get(mg, 0)))
        tt_doi = so_to_doi * mg
        tong_doi_tt += tt_doi

        so_to_nop = int(_parse_vn_number(nop_so_to_map.get(mg, 0)))
        tt_nop = so_to_nop * mg
        tong_nop_tt += tt_nop

        rows_html.append(
            f"""
            <tr>
                <td class="num-right">{mg:,}</td>
                <td class="num-right">{so_to_doi:,}</td>
                <td class="num-right">{tt_doi:,}</td>
                <td class="num-right">{so_to_nop:,}</td>
                <td class="num-right">{tt_nop:,}</td>
            </tr>
            """
        )

    tong_nop_hien_thi = int(round(tong_nop_override)) if tong_nop_override is not None else tong_nop_tt
    safe_ten_kh = str(ten_kh or "").strip()

    return f"""
<!DOCTYPE html>
<html lang="vi">
<head>
<meta charset="utf-8" />
<title>PHIẾU CHI - {safe_ten_kh}</title>
<style>
  @page {{
    size: A4 portrait;
    margin: 14mm 12mm;
  }}
  body {{
    font-family: "Times New Roman", Times, serif;
    color: #000000;
    margin: 0;
    padding: 12px;
    font-size: 13pt;
  }}
  .doc-title {{
    text-align: center;
    font-weight: 700;
    font-size: 18pt;
    margin: 0 0 12px 0;
    letter-spacing: 0.5px;
  }}
  .kh-line {{
    text-align: left;
    margin: 0 0 12px 0;
    font-size: 13pt;
  }}
  table {{
    width: 100%;
    border-collapse: collapse;
    font-size: 12pt;
  }}
  th, td {{
    border: 1px solid #000000;
    padding: 6px 8px;
  }}
  th {{
    text-align: center;
    font-weight: 700;
    background-color: #f3f4f6;
  }}
  .num-right {{
    text-align: right;
  }}
  .total-row td {{
    font-weight: 700;
    background-color: #fafafa;
  }}
  .sign-table {{
    width: 100%;
    border-collapse: collapse;
    border: none;
    margin-top: 22px;
    font-size: 13pt;
  }}
  .sign-table td {{
    border: none;
    padding: 4px 8px;
    vertical-align: top;
  }}
  .sign-col-left {{
    width: 50%;
    text-align: left;
  }}
  .sign-col-right {{
    width: 50%;
    text-align: left;
    padding-left: 24px;
  }}
  .sign-space {{
    height: 64px;
  }}
  .print-btn-bar {{
    margin-bottom: 12px;
    text-align: right;
  }}
  .print-btn {{
    padding: 8px 16px;
    font-size: 12pt;
    font-weight: 600;
    cursor: pointer;
    background: #1d4ed8;
    color: #ffffff;
    border: none;
    border-radius: 6px;
  }}
  @media print {{
    .no-print {{
      display: none !important;
    }}
    body {{
      padding: 0;
    }}
  }}
</style>
</head>
<body>
  <div class="print-btn-bar no-print">
    <button class="print-btn" onclick="window.print()">🖨️ In Phiếu Chi (A4 Dọc)</button>
  </div>
  <div class="doc-title">PHIẾU CHI</div>
  <div class="kh-line">Họ tên KH: {safe_ten_kh}</div>
  <table>
    <thead>
      <tr>
        <th colspan="3">Khối 1: Số tiền đổi</th>
        <th colspan="2">Khối 2: Số tiền nộp</th>
      </tr>
      <tr>
        <th>Mệnh giá</th>
        <th>Số Tờ</th>
        <th>Thành Tiền</th>
        <th>Số tờ</th>
        <th>Thành tiền</th>
      </tr>
    </thead>
    <tbody>
      {''.join(rows_html)}
      <tr class="total-row">
        <td colspan="2">Tổng cộng</td>
        <td class="num-right">{tong_doi_tt:,}</td>
        <td></td>
        <td class="num-right">{tong_nop_hien_thi:,}</td>
      </tr>
    </tbody>
  </table>
  <table class="sign-table">
    <tr>
      <td class="sign-col-left">Khối 1: Người chi Ký:</td>
      <td class="sign-col-right">Khối 2 Khách hàng Ký</td>
    </tr>
    <tr>
      <td class="sign-col-left sign-space"></td>
      <td class="sign-col-right sign-space"></td>
    </tr>
  </table>
</body>
</html>
"""


def show_nhap_tien_moi_page(base_dir, shared_data_dir, current_user="System", user_role="NV"):
    st.markdown(
        """
        <style>
            .app-header-banner {
                background: linear-gradient(135deg, #0f294a 0%, #1d4ed8 100%);
                color: #ffffff;
                padding: 15px 20px;
                border-radius: 12px;
                margin-bottom: 14px;
                box-shadow: 0 4px 12px rgba(15, 41, 74, 0.14);
            }
            .app-header-title {
                font-size: 1.2rem;
                font-weight: 700;
                margin: 0 0 6px 0;
                letter-spacing: 0.2px;
            }
            .app-header-meta {
                font-size: 0.88rem;
                opacity: 0.95;
                display: flex;
                flex-wrap: wrap;
                gap: 10px;
                align-items: center;
            }
            .role-pill {
                background: rgba(255, 255, 255, 0.18);
                padding: 2px 10px;
                border-radius: 999px;
                font-weight: 600;
                font-size: 0.8rem;
            }
            .mobile-selection-bar {
                background: #f0f7ff;
                border: 1px solid #bfdbfe;
                border-left: 4px solid #2563eb;
                padding: 10px 14px;
                border-radius: 8px;
                margin: 10px 0;
                font-size: 0.9rem;
            }
            .ng-review-card {
                background: #fffbeb;
                border: 1px solid #fcd34d;
                border-left: 5px solid #d97706;
                border-radius: 10px;
                padding: 12px 16px;
                margin: 8px 0 14px 0;
                box-shadow: 0 2px 6px rgba(217, 119, 6, 0.08);
            }
            .ng-review-title {
                font-size: 0.95rem;
                font-weight: 700;
                color: #92400e;
                margin-bottom: 8px;
            }
            .ng-review-row-1 {
                display: flex;
                flex-wrap: wrap;
                gap: 12px 24px;
                margin-bottom: 8px;
                padding-bottom: 8px;
                border-bottom: 1px dashed #fcd34d;
            }
            .ng-review-field {
                flex: 1 1 220px;
                font-size: 0.94rem;
                line-height: 1.45;
            }
            .ng-review-label {
                font-weight: 700;
                color: #78350f;
            }
            .ng-review-val {
                color: #111827;
                font-weight: 600;
            }
            .ng-review-row-2 {
                font-size: 0.94rem;
            }
            .ng-review-dg-box {
                margin-top: 5px;
                background: #ffffff;
                border: 1px solid #fde68a;
                border-radius: 8px;
                padding: 10px 12px;
                color: #111827;
                font-size: 0.96rem;
                line-height: 1.55;
                white-space: pre-wrap;
                word-break: break-word;
            }
            div.stButton > button:first-child {
                border-radius: 8px;
                font-weight: 600;
                min-height: 40px;
            }
            @media (max-width: 768px) {
                .block-container {
                    padding-left: 0.75rem !important;
                    padding-right: 0.75rem !important;
                    padding-top: 0.85rem !important;
                }
                .app-header-banner {
                    padding: 12px 14px;
                    border-radius: 10px;
                }
                .app-header-title {
                    font-size: 1.02rem;
                }
                .ng-review-card {
                    padding: 10px 12px;
                }
                .ng-review-field {
                    flex: 1 1 100%;
                }
                .stRadio > div[role="radiogroup"] {
                    display: flex !important;
                    flex-direction: row !important;
                    flex-wrap: nowrap !important;
                    overflow-x: auto !important;
                    -webkit-overflow-scrolling: touch;
                    gap: 6px !important;
                    padding-bottom: 6px;
                }
                .stRadio > div[role="radiogroup"] > label {
                    flex: 0 0 auto !important;
                    background: #f8fafc;
                    border: 1px solid #cbd5e1;
                    border-radius: 8px;
                    padding: 5px 10px !important;
                    font-size: 0.8rem !important;
                    white-space: nowrap;
                }
                [data-testid="stMetricValue"] {
                    font-size: 1.1rem !important;
                }
                div.stButton > button:first-child {
                    min-height: 44px;
                    font-size: 0.88rem;
                }
            }
        </style>
        """,
        unsafe_allow_html=True,
    )

    safe_shared_dir = _get_writable_dir(shared_data_dir, "tienmoi_shared_data")
    safe_base_dir = _get_writable_dir(base_dir, "tienmoi_app_base")
    param_dir = _get_writable_dir(os.path.join(safe_base_dir, "parameters"), "tienmoi_parameters")

    path_ds = os.path.join(safe_shared_dir, "Ds_giaodichtienmoi.xlsx")
    path_gl = os.path.join(safe_shared_dir, "gl_tienmo.xlsx")
    path_coso = os.path.join(param_dir, "Thamso_coso.xlsx")
    path_kh = os.path.join(param_dir, "Thamso_KH.xlsx")

    sheet_id_ds = _resolve_sheet_id("SHEET_ID_DS_GDTM")
    sheet_id_gl = _resolve_sheet_id("SHEET_ID_TIENMO")

    try:
        sync_gl_from_gsheet(path_gl, sheet_id_gl=sheet_id_gl)
    except Exception as e:
        st.warning(f"⚠️ Không thể đồng bộ gl_tienmo từ Google Sheets lúc khởi tạo: {e}")

    if os.path.exists(path_kh):
        try:
            df_kh_check = pd.read_excel(path_kh)
            df_kh_check.columns = [str(c).strip().upper() for c in df_kh_check.columns]
            needed_cols = ["MA CCCD", "TEN KH", "DIACHI KH"]
            changed = False
            for col in needed_cols:
                if col not in df_kh_check.columns:
                    found = False
                    for ec in df_kh_check.columns:
                        if col.replace(" ", "") in ec.replace(" ", ""):
                            df_kh_check.rename(columns={ec: col}, inplace=True)
                            found = True
                            break
                    if not found:
                        df_kh_check[col] = ""
                    changed = True
            if changed:
                df_kh_check.to_excel(path_kh, index=False)
        except Exception:
            pd.DataFrame(columns=["MA CCCD", "TEN KH", "DIACHI KH"]).to_excel(path_kh, index=False)
    else:
        pd.DataFrame(columns=["MA CCCD", "TEN KH", "DIACHI KH"]).to_excel(path_kh, index=False)

    role_upper = str(user_role).strip().upper()
    is_giam_doc = role_upper in ["GIÁM ĐỐC", "LĐTT"]
    is_ld_hub = role_upper == "LĐ_HUB"

    canbo_info = get_canbo_info(param_dir, current_user)
    actor_display = _format_actor_with_code(current_user, param_dir=param_dir, canbo_info=canbo_info)
    assigned_coso_ld_hub = canbo_info.get("coso", "") if is_ld_hub else ""
    user_don_vi_xl = _resolve_user_don_vi_xl(current_user, role_upper, canbo_info)

    coso_options = ["990.1 - Cơ sở 1", "990.3 - Cơ sở 2", "990.5 - CS HP", "990.6 - CS HĐ", "990.7 - Hub NVC"]
    if os.path.exists(path_coso):
        try:
            df_cs = pd.read_excel(path_coso)
            df_cs.columns = [str(c).strip() for c in df_cs.columns]
            col_kho = next((c for c in df_cs.columns if "kho" in c.lower()), None)
            col_ten = next(
                (c for c in df_cs.columns if "tên" in c.lower() or "cơ sở" in c.lower() or "ten" in c.lower()),
                None,
            )
            if col_kho:
                loaded_opts = []
                for _, row in df_cs.iterrows():
                    m_kho = _format_ma_dv_display(row[col_kho])
                    if _norm_ma_dv(m_kho) == "990":
                        continue
                    t_kho = str(row[col_ten]).strip() if col_ten and pd.notna(row[col_ten]) else ""
                    if m_kho:
                        loaded_opts.append(f"{m_kho} - {t_kho}".strip(" -"))
                if loaded_opts:
                    coso_options = loaded_opts
        except Exception:
            pass

    gl_accounts = get_list_accounts_from_gl(path_gl)
    coso_accounts = get_list_accounts_from_coso(path_coso)

    if "bind_cccd" not in st.session_state:
        st.session_state["bind_cccd"] = ""
    if "bind_ten" not in st.session_state:
        st.session_state["bind_ten"] = ""
    if "bind_dc" not in st.session_state:
        st.session_state["bind_dc"] = ""
    if "bind_ten_nv" not in st.session_state:
        st.session_state["bind_ten_nv"] = ""
    if "bind_ban_tt" not in st.session_state:
        st.session_state["bind_ban_tt"] = ""
    if "bind_dien_giai" not in st.session_state:
        st.session_state["bind_dien_giai"] = ""
    if "is_nhap_moi_active" not in st.session_state:
        st.session_state["is_nhap_moi_active"] = False
    if "last_hoan_ung_auto_key" not in st.session_state:
        st.session_state["last_hoan_ung_auto_key"] = ""

    if "persistent_msg" not in st.session_state:
        st.session_state["persistent_msg"] = None
    if "persistent_type" not in st.session_state:
        st.session_state["persistent_type"] = None
    if "phieu_chi_print_data" not in st.session_state:
        st.session_state["phieu_chi_print_data"] = None
    if "nop_kho_print_data" not in st.session_state:
        st.session_state["nop_kho_print_data"] = None

    for mg in DENOMINATIONS:
        if f"to_{mg}" not in st.session_state or isinstance(st.session_state[f"to_{mg}"], (int, float)):
            st.session_state[f"to_{mg}"] = f"{_parse_int_formatted(st.session_state.get(f'to_{mg}', 0)):,}"
        if f"bo_{mg}" not in st.session_state:
            st.session_state[f"bo_{mg}"] = 0.0
        if f"bao_{mg}" not in st.session_state:
            st.session_state[f"bao_{mg}"] = 0.0

    # =========================================================================
    # HEADER & THANH ĐIỀU HƯỚNG 5 CHỨC NĂNG
    # =========================================================================
    st.markdown(
        f"""
        <div class="app-header-banner">
            <div class="app-header-title">🏦 QUẢN LÝ QUỸ TIỀN MỚI & HẠCH TOÁN KHO</div>
            <div class="app-header-meta">
                <span>👤 Cán bộ: <strong>{actor_display}</strong></span>
                <span class="role-pill">🏷️ {user_role}</span>
            </div>
        </div>
        """,
        unsafe_allow_html=True,
    )

    tabs_list = [
        "📥 Giao Dịch Thu/Chi",
        "🏦 Nộp Kho",
        "🛡️ Phê Duyệt (LĐ)",
        "🔍 Tìm Kiếm & Xử Lý",
        "📊 Báo Cáo",
    ]
    default_tab_idx = 2 if (is_giam_doc or is_ld_hub) else 0

    current_tab = st.radio(
        "Chuyển Tab Chức Năng",
        tabs_list,
        index=default_tab_idx,
        horizontal=True,
        label_visibility="collapsed",
    )
    st.markdown("---")

    if st.session_state["persistent_msg"]:
        p_type = st.session_state["persistent_type"]
        p_msg = st.session_state["persistent_msg"]
        if p_type == "success":
            st.success(p_msg)
        elif p_type == "error":
            st.error(p_msg)
        elif p_type == "warning":
            st.warning(p_msg)

        if st.button("✖️ Đóng thông báo này", key="btn_close_persistent_msg"):
            st.session_state["persistent_msg"] = None
            st.session_state["persistent_type"] = None
            st.rerun()
        st.markdown("---")

    if st.session_state.get("phieu_chi_print_data"):
        p_data = st.session_state["phieu_chi_print_data"]
        html_phieu_chi = _build_phieu_chi_a4_html(
            ten_kh=p_data.get("ten_kh", ""),
            doi_so_to_map=p_data.get("doi_so_to_map", {}),
            nop_so_to_map=p_data.get("nop_so_to_map", {}),
            tong_nop_override=p_data.get("tong_nop", None),
        )
        with st.container(border=True):
            st.markdown(f"##### 🖨️ Phiếu Chi A4 Dọc — SEQ `{p_data.get('seq', '')}` ({p_data.get('loai_nv', '')})")
            st.components.v1.html(html_phieu_chi, height=620, scrolling=True)
            col_dl1, col_dl2 = st.columns(2)
            with col_dl1:
                st.download_button(
                    label="📄 Tải File Phiếu Chi (.html để mở/in A4)",
                    data=html_phieu_chi.encode("utf-8"),
                    file_name=f"PhieuChi_SEQ_{p_data.get('seq', 'GD')}.html",
                    mime="text/html",
                    use_container_width=True,
                )
            with col_dl2:
                if st.button("✖️ Đóng Phiếu Chi", key="btn_close_phieu_chi", use_container_width=True):
                    st.session_state["phieu_chi_print_data"] = None
                    st.rerun()
        st.markdown("---")

    if st.session_state.get("nop_kho_print_data"):
        nk_data = st.session_state["nop_kho_print_data"]
        html_nop_kho = _build_nop_kho_a4_html(
            ngay_lam_viec=nk_data.get("ngay_lam_viec", date.today()),
            don_vi_xl_label=nk_data.get("don_vi_xl", ""),
            nguoi_lap=nk_data.get("nguoi_lap", actor_display),
            so_to_nop_map=nk_data.get("so_to_nop_map", {}),
            thanh_tien_map=nk_data.get("thanh_tien_map", {}),
            tong_tien=nk_data.get("tong_tien", 0),
            so_gd=nk_data.get("so_gd", 0),
        )
        with st.container(border=True):
            st.markdown("##### 🖨️ Bảng Kê NỘP TIỀN VỀ KHO (A4 Dọc)")
            st.components.v1.html(html_nop_kho, height=580, scrolling=True)
            col_nk1, col_nk2 = st.columns(2)
            with col_nk1:
                st.download_button(
                    label="📄 Tải Bảng NỘP TIỀN VỀ KHO (.html để mở/in A4)",
                    data=html_nop_kho.encode("utf-8"),
                    file_name=f"NopTienVeKho_{nk_data.get('don_vi_xl', 'DV')}_{date.today().strftime('%Y%m%d')}.html",
                    mime="text/html",
                    use_container_width=True,
                )
            with col_nk2:
                if st.button("✖️ Đóng Bảng Nộp Tiền", key="btn_close_nop_kho_a4", use_container_width=True):
                    st.session_state["nop_kho_print_data"] = None
                    st.rerun()
        st.markdown("---")

    # =========================================================================
    # TAB 1: GIAO DỊCH THU / CHI
    # =========================================================================
    if current_tab == "📥 Giao Dịch Thu/Chi":
        if is_giam_doc or is_ld_hub or role_upper in ["LĐTT", "ADMIN"]:
            st.warning("⚠️ Tài khoản nhóm quản lý cấp cao / Lãnh đạo không có quyền lập hoặc nhập liệu giao dịch.")
        else:
            col_title, col_btn_nhapmoi = st.columns([3, 1])
            with col_title:
                st.markdown("#### 📝 Lập Giao Dịch Thu / Chi Tiền Mới")
            with col_btn_nhapmoi:
                if not st.session_state["is_nhap_moi_active"]:
                    if st.button("➕ Nhập Mới", type="primary", use_container_width=True):
                        st.session_state["is_nhap_moi_active"] = True
                        st.session_state["bind_cccd"] = ""
                        st.session_state["bind_ten"] = ""
                        st.session_state["bind_dc"] = ""
                        st.session_state["bind_ten_nv"] = ""
                        st.session_state["bind_ban_tt"] = ""
                        st.session_state["bind_dien_giai"] = ""
                        st.session_state["last_hoan_ung_auto_key"] = ""
                        st.session_state["persistent_msg"] = None
                        if "gd_select_kh_chung" in st.session_state:
                            st.session_state["gd_select_kh_chung"] = "-- Chọn khách hàng từ danh sách hoặc nhập mới --"
                        for mg in DENOMINATIONS:
                            st.session_state[f"to_{mg}"] = "0"
                            st.session_state[f"bo_{mg}"] = 0.0
                            st.session_state[f"bao_{mg}"] = 0.0
                        st.rerun()
                else:
                    if st.button("🔄 Làm Mới Form", type="secondary", use_container_width=True):
                        st.session_state["bind_cccd"] = ""
                        st.session_state["bind_ten"] = ""
                        st.session_state["bind_dc"] = ""
                        st.session_state["bind_ten_nv"] = ""
                        st.session_state["bind_ban_tt"] = ""
                        st.session_state["bind_dien_giai"] = ""
                        st.session_state["last_hoan_ung_auto_key"] = ""
                        st.session_state["persistent_msg"] = "✨ Đã làm mới màn hình nhập liệu thành công!"
                        st.session_state["persistent_type"] = "success"
                        if "gd_select_kh_chung" in st.session_state:
                            st.session_state["gd_select_kh_chung"] = "-- Chọn khách hàng từ danh sách hoặc nhập mới --"
                        for mg in DENOMINATIONS:
                            st.session_state[f"to_{mg}"] = "0"
                            st.session_state[f"bo_{mg}"] = 0.0
                            st.session_state[f"bao_{mg}"] = 0.0
                        st.rerun()

            if not st.session_state["is_nhap_moi_active"]:
                st.info("ℹ️ Vui lòng bấm vào nút **'➕ Nhập Mới'** ở góc trên bên phải để bắt đầu tạo giao dịch.")
            else:
                with st.container(border=True):
                    st.markdown("##### ⚙️ Thông Tin Cơ Bản Giao Dịch")
                    col1, col2, col3 = st.columns(3)
                    with col1:
                        ngay_hieu_luc = st.date_input("📅 Ngày Hiệu Lực", value=date.today(), key="gd_ngay")
                        loai_nv_options = [
                            "Cá Nhân",
                            "NG",
                            "Chi nhánh",
                            "NHNN",
                            "Nội bộ",
                            "Tạm ứng",
                            "Hoàn ứng",
                            "Điều chuyển CN",
                        ]
                        loai_nv = st.selectbox("📌 Loại Nghiệp Vụ", loai_nv_options, index=0, key="gd_loainv")
                    with col2:
                        chon_coso = st.selectbox("🏢 Đơn Vị Xử Lý (Kho)", coso_options, key="gd_donvixl")
                        don_vi_xl = _format_ma_dv_display(chon_coso.split(" - ")[0].strip())

                        if loai_nv in ["Tạm ứng", "Cá Nhân", "NG", "Nội bộ", "Điều chuyển CN"]:
                            thu_chi = "CHI"
                            st.selectbox("🔀 Loại Thu / Chi", ["CHI"], disabled=True, key="gd_thuchi_locked")
                        elif loai_nv == "Hoàn ứng":
                            thu_chi = "THU"
                            st.selectbox("🔀 Loại Thu / Chi", ["THU"], disabled=True, key="gd_thuchi_locked")
                        else:
                            thu_chi = st.selectbox("🔀 Loại Thu / Chi", ["THU", "CHI"], key="gd_thuchi")
                    with col3:
                        if loai_nv == "Nội bộ":
                            if coso_accounts:
                                sel_acc_cs = st.selectbox("🔍 Chọn Đơn Vị Nhận", ["-- Chọn đơn vị --"] + coso_accounts, key="gd_sel_acc_coso")
                                if sel_acc_cs != "-- Chọn đơn vị --":
                                    ma_kh = _format_ma_dv_display(sel_acc_cs.split(" - ")[0].strip())
                                    default_ten_kh = " - ".join(sel_acc_cs.split(" - ")[1:])
                                else:
                                    ma_kh = st.text_input("Mã Đơn Vị Nhận", key="gd_makh_coso_free")
                                    default_ten_kh = ""
                            else:
                                ma_kh = st.text_input("Mã Đơn Vị Nhận", key="gd_makh_coso_free")
                                default_ten_kh = ""
                            diachi_kh = st.text_input("📍 Địa Chỉ (Không bắt buộc)", key="gd_diachi_coso")
                            ten_kh = st.text_input("🏷️ Tên Đơn Vị Nhận", value=default_ten_kh.upper(), max_chars=30, key="gd_tenkh_coso")

                        elif loai_nv in ["Chi nhánh", "Hoàn ứng", "Tạm ứng", "Điều chuyển CN"]:
                            if gl_accounts:
                                sel_acc = st.selectbox("🔍 Chọn Mã Đơn Vị / KH từ Sổ Cái", ["-- Nhập tự do hoặc chọn --"] + gl_accounts, key="gd_sel_acc")
                                if sel_acc != "-- Nhập tự do hoặc chọn --":
                                    ma_kh = _format_ma_dv_display(sel_acc.split(" - ")[0].strip())
                                    default_ten_kh = " - ".join(sel_acc.split(" - ")[1:])
                                else:
                                    ma_kh = st.text_input("Mã KH / Mã Đơn Vị", key="gd_makh_free")
                                    default_ten_kh = ""
                            else:
                                ma_kh = st.text_input("Mã KH / Mã Đơn Vị", key="gd_makh_free")
                                default_ten_kh = ""
                            diachi_kh = st.text_input("📍 Địa Chỉ KH (Không bắt buộc)", key="gd_diachi_other")
                            ten_kh = st.text_input("🏷️ Tên Khách Hàng / Đơn Vị", value=default_ten_kh.upper(), max_chars=30, key="gd_tenkh")
                        else:
                            df_kh_all = pd.DataFrame(columns=["MA CCCD", "TEN KH", "DIACHI KH"])
                            if os.path.exists(path_kh):
                                try:
                                    df_kh_all = pd.read_excel(path_kh)
                                    df_kh_all.columns = [str(c).strip().upper() for c in df_kh_all.columns]
                                except Exception:
                                    pass

                            kh_options_dict = {"-- Chọn khách hàng từ danh sách hoặc nhập mới --": {"cccd": "", "ten": "", "dc": ""}}
                            if not df_kh_all.empty:
                                for _, row in df_kh_all.iterrows():
                                    m_cccd = str(row["MA CCCD"]).strip() if "MA CCCD" in df_kh_all.columns and pd.notna(row["MA CCCD"]) else ""
                                    t_kh = str(row["TEN KH"]).strip() if "TEN KH" in df_kh_all.columns and pd.notna(row["TEN KH"]) else ""
                                    d_kh = str(row["DIACHI KH"]).strip() if "DIACHI KH" in df_kh_all.columns and pd.notna(row["DIACHI KH"]) else ""
                                    if (m_cccd.lower() != "nan" and m_cccd) or (t_kh.lower() != "nan" and t_kh):
                                        label = f"{t_kh} - CCCD: {m_cccd} ({d_kh})"
                                        kh_options_dict[label] = {"cccd": m_cccd, "ten": t_kh, "dc": d_kh}

                            def on_change_chon_kh_v2():
                                sel_label = st.session_state.get("gd_select_kh_chung", "-- Chọn khách hàng từ danh sách hoặc nhập mới --")
                                info = kh_options_dict.get(sel_label, {"cccd": "", "ten": "", "dc": ""})
                                st.session_state["bind_cccd"] = info["cccd"]
                                st.session_state["bind_ten"] = info["ten"].upper()
                                st.session_state["bind_dc"] = info["dc"]

                            st.selectbox(
                                "🔍 Tìm và Chọn Khách Hàng",
                                list(kh_options_dict.keys()),
                                key="gd_select_kh_chung",
                                on_change=on_change_chon_kh_v2,
                            )

                            ma_kh = st.text_input("🆔 Mã CCCD / Mã KH", key="bind_cccd")
                            ten_kh = st.text_input("🏷️ Tên Khách Hàng (In hoa)", max_chars=30, key="bind_ten")
                            diachi_kh = st.text_input("📍 Địa Chỉ KH", key="bind_dc")

                    is_ng_mode = loai_nv == "NG"
                    with st.container(border=True):
                        if is_ng_mode:
                            st.markdown("##### 🧾 Thông Tin NG *(Bắt buộc nhập đầy đủ)*")
                        else:
                            st.markdown("##### 🧾 Thông Tin NG *(Chỉ kích hoạt khi chọn Loại Nghiệp Vụ = NG)*")
                        ng_c1, ng_c2, ng_c3 = st.columns(3)
                        with ng_c1:
                            ten_nv_ng = st.text_input(
                                "👤 Tên NV" + (" *" if is_ng_mode else ""),
                                key="bind_ten_nv",
                                disabled=not is_ng_mode,
                                placeholder="Nhập Tên NV...",
                            )
                        with ng_c2:
                            ban_tt_ng = st.text_input(
                                "🏛️ Ban/TT" + (" *" if is_ng_mode else ""),
                                key="bind_ban_tt",
                                disabled=not is_ng_mode,
                                placeholder="Nhập Ban/TT...",
                            )
                        with ng_c3:
                            dien_giai_ng = st.text_input(
                                "📝 Diễn giải" + (" *" if is_ng_mode else ""),
                                key="bind_dien_giai",
                                disabled=not is_ng_mode,
                                placeholder="Nhập Diễn giải...",
                            )

                with st.container(border=True):
                    col_ccmg_title, col_ccmg_btn = st.columns([3, 1])
                    with col_ccmg_title:
                        st.markdown("##### 🔢 Cơ Cấu Mệnh Giá Chi Tiết")
                    unit_mode = st.radio(
                        "Đơn vị tính nhập liệu:",
                        ["Số tờ (Tự do, ngăn hàng ngàn)", "Theo Bó (1 Bó = 1,000 tờ)", "Theo Bao (1 Bao = 20,000 tờ)"],
                        horizontal=True,
                        key="gd_unit_mode",
                    )

                    if loai_nv == "Hoàn ứng" and str(ma_kh).strip():
                        auto_key = f"{_norm_ma_dv(ma_kh)}|{unit_mode}"
                        if st.session_state.get("last_hoan_ung_auto_key") != auto_key:
                            gl_to_map = get_donvi_denominations_from_gl(path_gl, str(ma_kh).strip())
                            apply_so_to_to_session_inputs(gl_to_map, unit_mode)
                            st.session_state["last_hoan_ung_auto_key"] = auto_key

                    with col_ccmg_btn:
                        if loai_nv == "Hoàn ứng" and str(ma_kh).strip():
                            if st.button("📥 Lấy số tờ từ GL (DON VI)", key="btn_reload_gl_hoan_ung", use_container_width=True):
                                gl_to_map = get_donvi_denominations_from_gl(path_gl, str(ma_kh).strip())
                                apply_so_to_to_session_inputs(gl_to_map, unit_mode)
                                st.session_state["last_hoan_ung_auto_key"] = f"{_norm_ma_dv(ma_kh)}|{unit_mode}"
                                st.rerun()

                    if loai_nv == "Hoàn ứng" and str(ma_kh).strip():
                        st.caption(f"💡 Đã tự động tải số tờ từ khối **DON VI** của mã `{_format_ma_dv_display(ma_kh) or str(ma_kh).strip()}` trên `gl_tienmo`.")

                    mg_cols = st.columns(5)
                    ccmg_data = {}
                    tong_thanh_tien = 0

                    def make_callback_nhap_moi_to(denomination):
                        def cb():
                            num_val = _parse_int_formatted(st.session_state.get(f"to_{denomination}", "0"))
                            st.session_state[f"to_{denomination}"] = f"{num_val:,}"

                        return cb

                    for idx, mg in enumerate(DENOMINATIONS):
                        with mg_cols[idx % 5]:
                            if unit_mode.startswith("Số tờ"):
                                key_to = f"to_{mg}"
                                st.session_state[key_to] = f"{_parse_int_formatted(st.session_state.get(key_to, '0')):,}"
                                st.text_input(
                                    f"{mg:,} đ",
                                    key=key_to,
                                    on_change=make_callback_nhap_moi_to(mg),
                                )
                                so_to = _parse_int_formatted(st.session_state.get(key_to, "0"))
                            elif unit_mode.startswith("Theo Bó"):
                                so_bo = st.number_input(f"{mg:,} (Bó)", min_value=0.0, step=1.0, format="%.2f", key=f"bo_{mg}")
                                so_to = int(so_bo * 1000)
                            else:
                                so_bao = st.number_input(f"{mg:,} (Bao)", min_value=0.0, step=0.5, format="%.2f", key=f"bao_{mg}")
                                so_to = int(so_bao * 20000)

                            ccmg_data[mg] = so_to
                            tong_thanh_tien += so_to * mg

                    st.markdown("---")
                    st.metric(label="💰 Tổng Giá Trị Giao Dịch Khởi Tạo", value=f"{tong_thanh_tien:,.0f} VNĐ")

                if st.button("💾 Lưu và Gửi Bản Ghi (Chờ Phê Duyệt)", type="primary", use_container_width=True):
                    try:
                        df_ds_existing = load_ds_gdtm(path_ds, sheet_id_ds=sheet_id_ds)
                    except Exception:
                        df_ds_existing = pd.DataFrame()

                    raw_ma_kh = str(ma_kh).strip()
                    if loai_nv not in ["Cá Nhân", "NG"] and raw_ma_kh:
                        raw_ma_kh = _format_ma_dv_display(raw_ma_kh) or raw_ma_kh
                    effective_ma_kh = raw_ma_kh if raw_ma_kh else str(don_vi_xl).strip()

                    ok_chi, err_chi = validate_chi_kha_dung(
                        path_gl,
                        thu_chi_val=thu_chi,
                        loai_nv_val=loai_nv,
                        don_vi_xl_val=don_vi_xl,
                        ma_kh_val=effective_ma_kh,
                        ccmg_data=ccmg_data,
                        df_all_tx=df_ds_existing,
                        exclude_seq=None,
                    )

                    if _norm_ma_dv(don_vi_xl) == "990":
                        st.session_state["persistent_msg"] = "❌ '990' là kho tổng (các kho con), không bao giờ là DON VI XL!"
                        st.session_state["persistent_type"] = "error"
                        st.rerun()
                    elif not raw_ma_kh and loai_nv not in ["NHNN"]:
                        st.session_state["persistent_msg"] = "❌ Mã CCCD / Mã KH / Mã Đơn Vị nhận không được để trống!"
                        st.session_state["persistent_type"] = "error"
                        st.rerun()
                    elif not ten_kh.strip() and loai_nv not in ["NHNN"]:
                        st.session_state["persistent_msg"] = "❌ Tên khách hàng / Đơn vị nhận không được để trống!"
                        st.session_state["persistent_type"] = "error"
                        st.rerun()
                    elif is_ng_mode and (not str(ten_nv_ng).strip() or not str(ban_tt_ng).strip() or not str(dien_giai_ng).strip()):
                        st.session_state["persistent_msg"] = "❌ Nghiệp vụ NG bắt buộc nhập đầy đủ cả 3 trường: Tên NV, Ban/TT và Diễn giải!"
                        st.session_state["persistent_type"] = "error"
                        st.rerun()
                    elif tong_thanh_tien <= 0:
                        st.session_state["persistent_msg"] = "❌ Vui lòng nhập số lượng tiền giao dịch lớn hơn 0!"
                        st.session_state["persistent_type"] = "error"
                        st.rerun()
                    elif not ok_chi:
                        st.session_state["persistent_msg"] = f"{err_chi} — Chặn lưu đẩy duyệt, vui lòng điều chỉnh lại số tờ theo tồn khả dụng!"
                        st.session_state["persistent_type"] = "error"
                        st.rerun()
                    else:
                        try:
                            if loai_nv in ["Cá Nhân", "NG"] and raw_ma_kh:
                                if os.path.exists(path_kh):
                                    df_kh_file = pd.read_excel(path_kh)
                                    df_kh_file.columns = [str(c).strip().upper() for c in df_kh_file.columns]
                                else:
                                    df_kh_file = pd.DataFrame(columns=["MA CCCD", "TEN KH", "DIACHI KH"])

                                for col in ["MA CCCD", "TEN KH", "DIACHI KH"]:
                                    if col not in df_kh_file.columns:
                                        df_kh_file[col] = ""

                                exist_mask = df_kh_file["MA CCCD"].astype(str).str.strip() == raw_ma_kh

                                if not exist_mask.any():
                                    new_kh_row = pd.DataFrame(
                                        [
                                            {
                                                "MA CCCD": raw_ma_kh,
                                                "TEN KH": ten_kh.strip().upper(),
                                                "DIACHI KH": diachi_kh.strip(),
                                            }
                                        ]
                                    )
                                    df_kh_file = pd.concat([df_kh_file, new_kh_row], ignore_index=True)
                                    df_kh_file.to_excel(path_kh, index=False)

                            df_ds = load_ds_gdtm(path_ds, sheet_id_ds=sheet_id_ds)
                            if df_ds.empty and len(df_ds.columns) == 0:
                                cols = [
                                    "MA KH CCCD",
                                    "TEN KH",
                                    "DIA CHI",
                                    "DIA CHI KH",
                                    "DON VI XL",
                                    "LOAI NV",
                                    "SO SEQ",
                                    "NGAY HIEU LUC",
                                    "THU CHI",
                                    "TRANG THAI",
                                ]
                                for d in DENOMINATIONS:
                                    cols.extend([str(d), f"{d}_THANHTIEN"])
                                cols.extend(
                                    [
                                        "TONG THANH TIEN",
                                        "GDV TM",
                                        "NGUOI XL",
                                        "NGUOI PHE DUYET",
                                        "TEN NV",
                                        "BAN TT",
                                        "DIEN GIAI",
                                        "LOAI GD",
                                        "NOP KHO",
                                    ]
                                    + [f"{d}_THU" for d in DENOMINATIONS]
                                    + ["TONG THU"]
                                )
                                df_ds = pd.DataFrame(columns=cols)

                            df_ds = _ensure_ds_columns(df_ds)

                            if "SO SEQ" in df_ds.columns and not df_ds.empty:
                                valid_seqs = pd.to_numeric(df_ds["SO SEQ"], errors="coerce")
                                next_seq = int(valid_seqs.max() + 1) if not valid_seqs.isna().all() else 1
                            else:
                                next_seq = 1

                            new_row = {
                                "MA KH CCCD": effective_ma_kh,
                                "TEN KH": ten_kh.strip().upper(),
                                "DIA CHI": diachi_kh.strip(),
                                "DIA CHI KH": diachi_kh.strip(),
                                "DON VI XL": str(don_vi_xl).strip(),
                                "LOAI NV": loai_nv,
                                "SO SEQ": float(next_seq),
                                "NGAY HIEU LUC": ngay_hieu_luc.strftime("%Y-%m-%d"),
                                "THU CHI": thu_chi,
                                "TRANG THAI": "Chờ Phê Duyệt",
                                "GDV TM": actor_display,
                                "NGUOI XL": "",
                                "NGUOI PHE DUYET": "",
                                "TONG THANH TIEN": float(tong_thanh_tien),
                                "TEN NV": str(ten_nv_ng).strip() if is_ng_mode else "",
                                "BAN TT": str(ban_tt_ng).strip() if is_ng_mode else "",
                                "DIEN GIAI": str(dien_giai_ng).strip() if is_ng_mode else "",
                                "NOP KHO": "",
                            }

                            for idx_mg, mg in enumerate(DENOMINATIONS):
                                so_to_val = float(ccmg_data[mg])
                                thanh_tien_val = so_to_val * mg

                                if mg in df_ds.columns:
                                    new_row[mg] = so_to_val
                                if str(mg) in df_ds.columns:
                                    new_row[str(mg)] = so_to_val

                                if idx_mg == 0 and "THANH TIEN" in df_ds.columns:
                                    new_row["THANH TIEN"] = thanh_tien_val
                                else:
                                    tt_col_name = f"THANH TIEN.{idx_mg}"
                                    if tt_col_name in df_ds.columns:
                                        new_row[tt_col_name] = thanh_tien_val
                                    alt_tt_name = f"{mg}_THANHTIEN"
                                    if alt_tt_name in df_ds.columns:
                                        new_row[alt_tt_name] = thanh_tien_val

                            final_row = {}
                            for col in df_ds.columns:
                                val_item = new_row.get(col, None)
                                is_numeric_col = (
                                    col in DENOMINATIONS
                                    or str(col).isdigit()
                                    or "THANH TIEN" in str(col)
                                    or "TONG" in str(col)
                                    or "_THU" in str(col)
                                    or col == "SO SEQ"
                                )

                                if val_item is None or str(val_item).strip() == "" or str(val_item).lower() == "nan":
                                    final_row[col] = 0.0 if is_numeric_col else ""
                                else:
                                    if is_numeric_col:
                                        try:
                                            final_row[col] = float(val_item)
                                        except Exception:
                                            final_row[col] = 0.0
                                    else:
                                        final_row[col] = str(val_item)

                            df_ds = pd.concat([df_ds, pd.DataFrame([final_row])], ignore_index=True)
                            save_ds_gdtm(df_ds, path_ds, sheet_id_ds=sheet_id_ds)

                            st.session_state["is_nhap_moi_active"] = False
                            st.session_state["last_hoan_ung_auto_key"] = ""
                            st.session_state["persistent_msg"] = f"🎉 Lập bản ghi giao dịch thành công (Mã SEQ: {next_seq}) và lưu lên Google Sheet!"
                            st.session_state["persistent_type"] = "success"
                            st.rerun()
                        except Exception as e:
                            st.session_state["persistent_msg"] = f"❌ Lỗi lưu giao dịch lên Google Sheet: {e}"
                            st.session_state["persistent_type"] = "error"
                            st.rerun()

    # =========================================================================
    # TAB 2: NỘP KHO (CHỌN QUỸ TỪ GL_TIENMO -> MAP DON VI XL TRÊN DS_GDTM)
    # =========================================================================
    elif current_tab == "🏦 Nộp Kho":
        st.markdown("#### 🏦 Nộp Tiền Về Kho & In Bảng Kê A4")
        st.caption(
            "Tổng hợp số tờ thu từ `Ds_giaodichtienmoi` theo **Quỹ tiền nộp** (map với cột `DON VI XL`), "
            "cập nhật `NOP KHO` và xuất bảng kê A4 — **không hạch toán sổ cái `gl_tienmo`**."
        )

        fund_options = _get_nop_kho_fund_options_from_gl(path_gl)
        default_fund_idx = 0
        if user_don_vi_xl:
            u_dv_norm = _norm_ma_dv(user_don_vi_xl)
            for idx_f, f_label in enumerate(fund_options):
                f_code_norm = _norm_ma_dv(f_label.split(" - ")[0].strip())
                if f_code_norm == u_dv_norm:
                    default_fund_idx = idx_f
                    break

        try:
            df_ds_nk = load_ds_gdtm(path_ds, sheet_id_ds=sheet_id_ds)
        except Exception as e:
            st.error(f"❌ Không thể đọc Ds_giaodichtienmoi: {e}")
            df_ds_nk = pd.DataFrame()

        with st.container(border=True):
            nk_c1, nk_c2 = st.columns([2, 1])
            with nk_c1:
                selected_fund_label = st.selectbox(
                    "🏦 Quỹ tiền nộp (lấy từ gl_tienmo → map DON VI XL)",
                    fund_options,
                    index=default_fund_idx,
                    key="tab_nk_quy_tien_nop",
                )
            with nk_c2:
                ngay_nk_tab = st.date_input("📅 Ngày Hiệu Lực", value=date.today(), key="tab_nk_ngay_hl")

        selected_don_vi_xl = _format_ma_dv_display(selected_fund_label.split(" - ")[0].strip())

        df_nk_match, nk_to_map, nk_tt_map, nk_tong_tien = _aggregate_nop_kho_for_user(
            df_ds_nk,
            don_vi_xl_user=selected_don_vi_xl,
            ngay_lam_viec=ngay_nk_tab,
        )

        m_nk1, m_nk2, m_nk3 = st.columns(3)
        with m_nk1:
            st.metric("🏦 Quỹ / DON VI XL", selected_don_vi_xl)
        with m_nk2:
            st.metric("📑 Số Giao Dịch Khớp", f"{len(df_nk_match):,}")
        with m_nk3:
            st.metric("💰 Tổng Tiền Nộp Kho", f"{int(round(nk_tong_tien)):,} VNĐ")

        if df_nk_match.empty:
            st.info(
                f"ℹ️ Không có giao dịch `Cá Nhân` / `NG` nào có `DON VI XL` = **`{selected_don_vi_xl}`**, "
                f"cột `NOP KHO` trắng trong ngày **`{ngay_nk_tab.strftime('%d/%m/%Y')}`**."
            )
        else:
            with st.container(border=True):
                st.markdown("##### 📋 Bảng Kê Chi Tiết Theo Mệnh Giá")
                tbl_nk_rows = []
                for mg in sorted(DENOMINATIONS, reverse=True):
                    tbl_nk_rows.append(
                        {
                            "MỆNH GIÁ": f"{mg:,}",
                            "SỐ TỜ": f"{nk_to_map[mg]:,}",
                            "THÀNH TIỀN": f"{nk_tt_map[mg]:,}",
                        }
                    )
                tbl_nk_rows.append(
                    {
                        "MỆNH GIÁ": "TỔNG TIỀN",
                        "SỐ TỜ": "",
                        "THÀNH TIỀN": f"{int(round(nk_tong_tien)):,}",
                    }
                )
                st.table(pd.DataFrame(tbl_nk_rows))

                if st.button("✅ Xác Nhận Nộp Kho & In Bảng Kê A4", type="primary", key="btn_tab_confirm_nop_kho", use_container_width=True):
                    try:
                        df_save_nk = _ensure_ds_columns(df_ds_nk.copy())
                        if "NOP KHO" not in df_save_nk.columns:
                            df_save_nk["NOP KHO"] = ""
                        df_save_nk["NOP KHO"] = df_save_nk["NOP KHO"].astype(str)
                        df_save_nk.loc[df_nk_match.index, "NOP KHO"] = "NOP KHO"
                        save_ds_gdtm(df_save_nk, path_ds, sheet_id_ds=sheet_id_ds)

                        st.session_state["nop_kho_print_data"] = {
                            "ngay_lam_viec": ngay_nk_tab,
                            "don_vi_xl": selected_don_vi_xl,
                            "nguoi_lap": actor_display,
                            "so_to_nop_map": nk_to_map,
                            "thanh_tien_map": nk_tt_map,
                            "tong_tien": nk_tong_tien,
                            "so_gd": len(df_nk_match),
                        }
                        st.session_state["persistent_msg"] = (
                            f"🎉 Đã cập nhật trạng thái `NOP KHO` cho {len(df_nk_match):,} giao dịch "
                            f"(Quỹ `{selected_don_vi_xl}`) và mở bảng kê in A4!"
                        )
                        st.session_state["persistent_type"] = "success"
                        st.rerun()
                    except Exception as ex:
                        st.session_state["persistent_msg"] = f"❌ Lỗi cập nhật trạng thái NOP KHO: {ex}"
                        st.session_state["persistent_type"] = "error"
                        st.rerun()

    # =========================================================================
    # TAB 3: PHÊ DUYỆT (LĐ)
    # =========================================================================
    elif current_tab == "🛡️ Phê Duyệt (LĐ)":
        st.markdown("#### 🛡️ Phê Duyệt Giao Dịch & Sửa Cơ Cấu Mệnh Giá")
        st.caption("Giao diện tối ưu đồng nhất cho cả **Máy tính** và **Điện thoại / Máy tính bảng**.")

        if not is_giam_doc and not is_ld_hub:
            st.warning("⚠️ Tài khoản của bạn không có thẩm quyền phê duyệt. Chức năng này chỉ dành riêng cho nhóm quyền **GIÁM ĐỐC** và **LĐ_HUB**.")
        else:
            try:
                df_app = load_ds_gdtm(path_ds, sheet_id_ds=sheet_id_ds)
            except Exception as e:
                st.error(f"❌ Không thể tải Ds_giaodichtienmoi từ Google Sheets: {e}")
                df_app = pd.DataFrame()

            if not df_app.empty:
                if "TRANG THAI" not in df_app.columns:
                    df_app["TRANG THAI"] = "Chờ Phê Duyệt"

                df_cho = df_app[df_app["TRANG THAI"].astype(str).str.strip() == "Chờ Phê Duyệt"].copy()

                if is_giam_doc:
                    df_cho_filtered = df_cho
                elif is_ld_hub:
                    if not assigned_coso_ld_hub:
                        st.error(f"❌ Không tìm thấy giá trị `CoSo` trong file `Thamso_canbo.xlsx` cho tài khoản '{actor_display}'!")
                        df_cho_filtered = pd.DataFrame(columns=df_cho.columns)
                    else:
                        base_c = _detect_base_code(assigned_coso_ld_hub)
                        allowed_codes = {base_c, f"{base_c}.gdv"} if base_c else set()

                        def match_mapped_hub(val):
                            v_str = _norm_ma_dv(val)
                            if v_str in ["990.1", "990.1.gdv"] and base_c != "990.1":
                                return False
                            return v_str in allowed_codes

                        mask_hub = df_cho["DON VI XL"].apply(match_mapped_hub)
                        df_cho_filtered = df_cho[mask_hub]
                else:
                    df_cho_filtered = pd.DataFrame(columns=df_cho.columns)

                if df_cho_filtered.empty:
                    st.info(
                        f"ℹ️ Hiện không có bản ghi nào chờ phê duyệt thuộc thẩm quyền của bạn "
                        f"(Cơ sở đọc từ file: `{assigned_coso_ld_hub if is_ld_hub else role_upper}`)."
                    )
                else:
                    total_cho_val = pd.to_numeric(df_cho_filtered.get("TONG THANH TIEN", 0), errors="coerce").fillna(0).sum()
                    m_col1, m_col2, m_col3 = st.columns(3)
                    with m_col1:
                        st.metric("📌 Bản Ghi Chờ Duyệt", f"{len(df_cho_filtered):,}")
                    with m_col2:
                        st.metric("💰 Tổng Giá Trị Chờ Duyệt", f"{total_cho_val:,.0f} đ")
                    with m_col3:
                        st.metric("🏢 Phạm Vi Quản Lý", f"{assigned_coso_ld_hub if is_ld_hub else 'Toàn hệ thống'}")

                    with st.container(border=True):
                        f_app1, f_app2 = st.columns([2, 1])
                        with f_app1:
                            kw_app = st.text_input("🔎 Lọc nhanh theo Mã SEQ / Tên KH / Đơn vị XL", key="filter_app_kw", placeholder="Nhập từ khóa...")
                        with f_app2:
                            tc_opts_app = ["TẤT CẢ"] + sorted(list(df_cho_filtered.get("THU CHI", pd.Series(dtype=str)).dropna().astype(str).unique()))
                            tc_filter_app = st.selectbox("🔀 Lọc Thu / Chi", tc_opts_app, key="filter_app_tc")

                    df_cho_view_src = df_cho_filtered.copy()
                    if kw_app.strip():
                        k_low = kw_app.strip().lower()
                        k_norm = _norm_ma_dv(kw_app)
                        mask_kw = (
                            df_cho_view_src["SO SEQ"].astype(str).str.lower().str.contains(k_low, na=False)
                            | df_cho_view_src["TEN KH"].astype(str).str.lower().str.contains(k_low, na=False)
                            | df_cho_view_src["DON VI XL"].astype(str).apply(_norm_ma_dv).str.contains(k_norm, na=False)
                        )
                        df_cho_view_src = df_cho_view_src[mask_kw]
                    if tc_filter_app != "TẤT CẢ" and "THU CHI" in df_cho_view_src.columns:
                        df_cho_view_src = df_cho_view_src[df_cho_view_src["THU CHI"].astype(str) == tc_filter_app]

                    st.markdown(f"##### 📋 Danh sách chờ duyệt ({len(df_cho_view_src)} giao dịch):")

                    cols_to_show_app = ["SO SEQ", "TEN KH", "LOAI NV", "THU CHI", "DON VI XL", "MA KH CCCD", "TRANG THAI"]
                    for mg in DENOMINATIONS:
                        if mg in df_cho_view_src.columns:
                            cols_to_show_app.append(mg)
                        elif str(mg) in df_cho_view_src.columns:
                            cols_to_show_app.append(str(mg))
                    if "TONG THANH TIEN" in df_cho_view_src.columns:
                        cols_to_show_app.append("TONG THANH TIEN")

                    valid_view_cols_app = [c for c in cols_to_show_app if c in df_cho_view_src.columns]
                    df_cho_display = df_cho_view_src[valid_view_cols_app].copy()

                    for col in df_cho_display.columns:
                        try:
                            val_int_check = int(float(col))
                            if val_int_check in DENOMINATIONS or col == "TONG THANH TIEN":
                                df_cho_display[col] = pd.to_numeric(df_cho_display[col], errors="coerce").fillna(0).apply(lambda x: f"{int(x):,}")
                        except Exception:
                            if col == "TONG THANH TIEN":
                                df_cho_display[col] = pd.to_numeric(df_cho_display[col], errors="coerce").fillna(0).apply(lambda x: f"{int(x):,}")

                    rename_map_app = {}
                    for col in df_cho_display.columns:
                        try:
                            val_int = int(float(col))
                            if val_int in DENOMINATIONS:
                                rename_map_app[col] = f"{val_int:,}"
                        except Exception:
                            pass
                    df_cho_display.rename(columns=rename_map_app, inplace=True)

                    df_cho_display.insert(0, "Chọn", False)

                    edited_list_app = st.data_editor(
                        df_cho_display,
                        hide_index=True,
                        use_container_width=True,
                        key="editor_pheduyet_list_v103",
                    )

                    selected_rows_app = edited_list_app[edited_list_app["Chọn"] == True]
                    selected_seqs_app = selected_rows_app["SO SEQ"].tolist()

                    active_ng_row = None
                    if len(selected_seqs_app) == 1:
                        cand_rows = df_app[df_app["SO SEQ"] == selected_seqs_app[0]]
                        if not cand_rows.empty:
                            r_cand = cand_rows.iloc[0]
                            if str(r_cand.get("LOAI NV", "")).strip() == "NG" or any(
                                str(r_cand.get(c, "")).strip() not in ("", "nan", "None")
                                for c in ["TEN NV", "BAN TT", "DIEN GIAI"]
                                if c in r_cand.index
                            ):
                                active_ng_row = r_cand

                    if active_ng_row is not None:
                        _render_ng_info_card(
                            ten_nv=active_ng_row.get("TEN NV", ""),
                            ban_tt=active_ng_row.get("BAN TT", ""),
                            dien_giai=active_ng_row.get("DIEN GIAI", ""),
                            title_prefix=f"🧾 Thông Tin NG — SEQ {active_ng_row.get('SO SEQ', '')}",
                        )

                    if selected_seqs_app:
                        sel_src_df = df_cho_view_src[df_cho_view_src["SO SEQ"].isin(selected_seqs_app)]
                        sel_sum_amt = pd.to_numeric(sel_src_df.get("TONG THANH TIEN", 0), errors="coerce").fillna(0).sum()
                        st.markdown(
                            f"""
                            <div class="mobile-selection-bar">
                                ☑️ Đã chọn <strong>{len(selected_seqs_app)}</strong> giao dịch | Tổng giá trị đã chọn: <strong>{sel_sum_amt:,.0f} VNĐ</strong>
                            </div>
                            """,
                            unsafe_allow_html=True,
                        )
                    else:
                        st.caption("💡 Tích chọn vào ô **Chọn** ở dòng giao dịch cần thao tác, sau đó bấm nút bên dưới.")

                    st.markdown("---")
                    col_b1, col_b2, col_b3, col_b4 = st.columns(4)
                    with col_b1:
                        if st.button("✅ Phê Duyệt Nhanh", type="primary", key="btn_ld_duyet_nhanh", use_container_width=True):
                            if not selected_seqs_app:
                                st.warning("⚠️ Vui lòng tích chọn ít nhất một giao dịch!")
                            else:
                                try:
                                    blocked_msgs = []
                                    valid_approve_seqs = []
                                    for s_item in selected_seqs_app:
                                        r_match = df_app[df_app["SO SEQ"] == s_item]
                                        if not r_match.empty:
                                            r_one = r_match.iloc[0]
                                            ccmg_one = _extract_row_ccmg(r_one)
                                            ok_v, msg_v = validate_chi_kha_dung(
                                                path_gl,
                                                thu_chi_val=r_one.get("THU CHI", ""),
                                                loai_nv_val=r_one.get("LOAI NV", ""),
                                                don_vi_xl_val=r_one.get("DON VI XL", ""),
                                                ma_kh_val=r_one.get("MA KH CCCD", ""),
                                                ccmg_data=ccmg_one,
                                                df_all_tx=df_app,
                                                exclude_seq=s_item,
                                            )
                                            if ok_v:
                                                valid_approve_seqs.append(s_item)
                                            else:
                                                blocked_msgs.append(f"SEQ {s_item}: {msg_v}")

                                    if valid_approve_seqs:
                                        df_app["TRANG THAI"] = df_app["TRANG THAI"].astype(str)
                                        df_app["NGUOI PHE DUYET"] = df_app["NGUOI PHE DUYET"].astype(str)
                                        df_app.loc[df_app["SO SEQ"].isin(valid_approve_seqs), "TRANG THAI"] = "Duyệt"
                                        df_app.loc[df_app["SO SEQ"].isin(valid_approve_seqs), "NGUOI PHE DUYET"] = actor_display
                                        save_ds_gdtm(df_app, path_ds, sheet_id_ds=sheet_id_ds)

                                    if blocked_msgs:
                                        prefix = f"Đã duyệt {len(valid_approve_seqs)} GD. " if valid_approve_seqs else ""
                                        st.session_state["persistent_msg"] = prefix + "\n\n".join(blocked_msgs)
                                        st.session_state["persistent_type"] = "error"
                                    else:
                                        st.session_state["persistent_msg"] = f"🎉 Đã phê duyệt thành công {len(valid_approve_seqs)} giao dịch!"
                                        st.session_state["persistent_type"] = "success"
                                    st.rerun()
                                except Exception as ex:
                                    st.session_state["persistent_msg"] = f"❌ Lỗi phê duyệt: {ex}"
                                    st.session_state["persistent_type"] = "error"
                                    st.rerun()
                    with col_b2:
                        if st.button("✏️ Sửa Cơ Cấu", key="btn_ld_mo_sua_ccmg", use_container_width=True):
                            if len(selected_seqs_app) != 1:
                                st.warning("⚠️ Vui lòng tích chọn **chính xác 1 dòng duy nhất** để mở form sửa!")
                            else:
                                target_s = selected_seqs_app[0]
                                st.session_state["sua_seq_dang_chon_ld"] = target_s
                                r_init = df_cho_filtered[df_cho_filtered["SO SEQ"] == target_s].iloc[0]
                                for mg in DENOMINATIONS:
                                    val_mg = 0
                                    if mg in r_init and pd.notna(r_init[mg]):
                                        val_mg = int(r_init[mg])
                                    elif str(mg) in r_init and pd.notna(r_init[str(mg)]):
                                        val_mg = int(r_init[str(mg)])
                                    st.session_state[f"input_ld_{target_s}_{mg}"] = f"{val_mg:,}"
                                st.rerun()
                    with col_b3:
                        if st.button("🗑️ Xóa Bản Ghi", key="btn_ld_xoa", use_container_width=True):
                            if not selected_seqs_app:
                                st.warning("⚠️ Vui lòng tích chọn bản ghi cần xóa!")
                            else:
                                try:
                                    df_app["TRANG THAI"] = df_app["TRANG THAI"].astype(str)
                                    df_app.loc[df_app["SO SEQ"].isin(selected_seqs_app), "TRANG THAI"] = "Xóa"
                                    save_ds_gdtm(df_app, path_ds, sheet_id_ds=sheet_id_ds)
                                    st.session_state["persistent_msg"] = f"⚠️ Đã xóa {len(selected_seqs_app)} bản ghi."
                                    st.session_state["persistent_type"] = "warning"
                                    st.rerun()
                                except Exception as ex:
                                    st.session_state["persistent_msg"] = f"❌ Lỗi xóa: {ex}"
                                    st.session_state["persistent_type"] = "error"
                                    st.rerun()
                    with col_b4:
                        if st.button("❌ Từ Chối", key="btn_ld_tuchoi", use_container_width=True):
                            if not selected_seqs_app:
                                st.warning("⚠️ Vui lòng tích chọn ít nhất một giao dịch!")
                            else:
                                try:
                                    df_app["TRANG THAI"] = df_app["TRANG THAI"].astype(str)
                                    df_app["NGUOI PHE DUYET"] = df_app["NGUOI PHE DUYET"].astype(str)
                                    df_app.loc[df_app["SO SEQ"].isin(selected_seqs_app), "TRANG THAI"] = "Từ Chối Phê Duyệt"
                                    df_app.loc[df_app["SO SEQ"].isin(selected_seqs_app), "NGUOI PHE DUYET"] = actor_display
                                    save_ds_gdtm(df_app, path_ds, sheet_id_ds=sheet_id_ds)
                                    st.session_state["persistent_msg"] = f"⚠️ Đã từ chối {len(selected_seqs_app)} giao dịch."
                                    st.session_state["persistent_type"] = "warning"
                                    st.rerun()
                                except Exception as ex:
                                    st.session_state["persistent_msg"] = f"❌ Lỗi từ chối: {ex}"
                                    st.session_state["persistent_type"] = "error"
                                    st.rerun()

                    if "sua_seq_dang_chon_ld" in st.session_state and st.session_state["sua_seq_dang_chon_ld"] is not None:
                        target_seq = st.session_state["sua_seq_dang_chon_ld"]
                        row_target_df = df_app[df_app["SO SEQ"] == target_seq]

                        if not row_target_df.empty:
                            r_val = row_target_df.iloc[0]
                            with st.container(border=True):
                                st.markdown("#### ✍️ [LÃNH ĐẠO] Điều Chỉnh Cơ Cấu Mệnh Giá")
                                st.caption(
                                    f"Mã SEQ: **`{target_seq}`** | KH: **`{r_val['TEN KH']}`** | "
                                    f"Thu/Chi: **`{r_val.get('THU CHI', '')}`** | Kho XL: **`{r_val.get('DON VI XL', '')}`**"
                                )
                                _render_ng_info_card(
                                    ten_nv=r_val.get("TEN NV", ""),
                                    ban_tt=r_val.get("BAN TT", ""),
                                    dien_giai=r_val.get("DIEN GIAI", ""),
                                    title_prefix=f"🧾 Thông Tin NG — SEQ {target_seq}",
                                )

                                edit_mg_cols = st.columns(5)
                                new_ccmg_edited = {}
                                new_total_val = 0

                                def make_callback_ld(s_id, denomination):
                                    def cb():
                                        raw_text = st.session_state.get(f"input_ld_{s_id}_{denomination}", "0")
                                        try:
                                            clean_str = str(raw_text).replace(",", "").strip()
                                            num_val = int(float(clean_str)) if clean_str else 0
                                            st.session_state[f"input_ld_{s_id}_{denomination}"] = f"{num_val:,}"
                                        except Exception:
                                            st.session_state[f"input_ld_{s_id}_{denomination}"] = "0"

                                    return cb

                                for idx, mg in enumerate(DENOMINATIONS):
                                    with edit_mg_cols[idx % 5]:
                                        key_name = f"input_ld_{target_seq}_{mg}"
                                        if key_name not in st.session_state:
                                            old_to = 0
                                            if mg in r_val and pd.notna(r_val[mg]):
                                                old_to = int(r_val[mg])
                                            elif str(mg) in r_val and pd.notna(r_val[str(mg)]):
                                                old_to = int(r_val[str(mg)])
                                            st.session_state[key_name] = f"{old_to:,}"

                                        st.text_input(f"{mg:,} đ", key=key_name, on_change=make_callback_ld(target_seq, mg))

                                        try:
                                            c_str = str(st.session_state[key_name]).replace(",", "").strip()
                                            val_sua = int(float(c_str)) if c_str else 0
                                        except Exception:
                                            val_sua = 0

                                        new_ccmg_edited[mg] = val_sua
                                        new_total_val += val_sua * mg

                                st.metric(label="💰 Tổng Giá Trị Sau Khi Sửa", value=f"{new_total_val:,.0f} VNĐ")

                                col_f1, col_f2 = st.columns(2)
                                with col_f1:
                                    if st.button("💾 Lưu Sửa Đổi & Phê Duyệt Ngay", type="primary", key="btn_ld_save_approve", use_container_width=True):
                                        ok_v_ld, msg_v_ld = validate_chi_kha_dung(
                                            path_gl,
                                            thu_chi_val=r_val.get("THU CHI", ""),
                                            loai_nv_val=r_val.get("LOAI NV", ""),
                                            don_vi_xl_val=r_val.get("DON VI XL", ""),
                                            ma_kh_val=r_val.get("MA KH CCCD", ""),
                                            ccmg_data=new_ccmg_edited,
                                            df_all_tx=df_app,
                                            exclude_seq=target_seq,
                                        )
                                        if not ok_v_ld:
                                            st.session_state["persistent_msg"] = f"{msg_v_ld} — Không thể phê duyệt vượt số tờ tồn khả dụng!"
                                            st.session_state["persistent_type"] = "error"
                                            st.rerun()
                                        else:
                                            try:
                                                for mg in DENOMINATIONS:
                                                    so_to_moi = int(new_ccmg_edited[mg])
                                                    col_key = mg if mg in df_app.columns else (str(mg) if str(mg) in df_app.columns else None)
                                                    if col_key:
                                                        df_app.loc[df_app["SO SEQ"] == target_seq, col_key] = float(so_to_moi)
                                                    alt_t = f"{mg}_THANHTIEN"
                                                    if alt_t in df_app.columns:
                                                        df_app.loc[df_app["SO SEQ"] == target_seq, alt_t] = float(so_to_moi * mg)

                                                df_app.loc[df_app["SO SEQ"] == target_seq, "TONG THANH TIEN"] = float(new_total_val)
                                                df_app.loc[df_app["SO SEQ"] == target_seq, "TRANG THAI"] = "Duyệt"
                                                df_app.loc[df_app["SO SEQ"] == target_seq, "NGUOI PHE DUYET"] = actor_display
                                                save_ds_gdtm(df_app, path_ds, sheet_id_ds=sheet_id_ds)

                                                del st.session_state["sua_seq_dang_chon_ld"]
                                                st.session_state["persistent_msg"] = f"🎉 Đã cập nhật cơ cấu mệnh giá và phê duyệt thành công giao dịch SEQ {target_seq}!"
                                                st.session_state["persistent_type"] = "success"
                                                st.rerun()
                                            except Exception as ex:
                                                st.session_state["persistent_msg"] = f"❌ Lỗi: {ex}"
                                                st.session_state["persistent_type"] = "error"
                                                st.rerun()
                                with col_f2:
                                    if st.button("↩️ Hủy Bỏ", key="btn_ld_cancel_ccmg", use_container_width=True):
                                        del st.session_state["sua_seq_dang_chon_ld"]
                                        st.rerun()

    # =========================================================================
    # TAB 4: TÌM KIẾM & XỬ LÝ
    # =========================================================================
    elif current_tab == "🔍 Tìm Kiếm & Xử Lý":
        st.markdown("#### 🔍 Xử Lý Hạch Toán Kho (XL) & Quản Lý Bản Ghi (Nhân Viên)")

        if is_giam_doc or is_ld_hub:
            st.warning("⚠️ Tài khoản Lãnh đạo (Giám đốc / LĐ_HUB) tập trung thực hiện phê duyệt tại tab Phê Duyệt.")
        else:
            try:
                df_mgr = load_ds_gdtm(path_ds, sheet_id_ds=sheet_id_ds)
            except Exception as e:
                st.error(f"❌ Không thể tải Ds_giaodichtienmoi từ Google Sheets: {e}")
                df_mgr = pd.DataFrame()

            if not df_mgr.empty:
                if "TRANG THAI" not in df_mgr.columns:
                    df_mgr["TRANG THAI"] = "Chờ Phê Duyệt"

                df_editable_list = df_mgr[
                    df_mgr["TRANG THAI"].astype(str).str.strip().isin(["Chờ Phê Duyệt", "Từ Chối Phê Duyệt", "Duyệt", "Xóa"])
                ].copy()

                if df_editable_list.empty:
                    st.info("ℹ️ Hiện không có bản ghi giao dịch nào cần xử lý.")
                else:
                    st.markdown("##### ✏️ Quản Lý Xử Lý Hạch Toán Kho:")

                    cols_to_show_base = ["SO SEQ", "TEN KH", "LOAI NV", "THU CHI", "DON VI XL", "MA KH CCCD", "TRANG THAI"]
                    for mg in DENOMINATIONS:
                        if mg in df_editable_list.columns:
                            cols_to_show_base.append(mg)
                        elif str(mg) in df_editable_list.columns:
                            cols_to_show_base.append(str(mg))
                    if "TONG THANH TIEN" in df_editable_list.columns:
                        cols_to_show_base.append("TONG THANH TIEN")

                    valid_view_cols_mgr = [c for c in cols_to_show_base if c in df_editable_list.columns]
                    df_mgr_display = df_editable_list[valid_view_cols_mgr].copy()

                    for col in df_mgr_display.columns:
                        try:
                            val_int_check = int(float(col))
                            if val_int_check in DENOMINATIONS or col == "TONG THANH TIEN":
                                df_mgr_display[col] = pd.to_numeric(df_mgr_display[col], errors="coerce").fillna(0).apply(lambda x: f"{int(x):,}")
                        except Exception:
                            if col == "TONG THANH TIEN":
                                df_mgr_display[col] = pd.to_numeric(df_mgr_display[col], errors="coerce").fillna(0).apply(lambda x: f"{int(x):,}")

                    rename_map_mgr = {}
                    for col in df_mgr_display.columns:
                        try:
                            val_int = int(float(col))
                            if val_int in DENOMINATIONS:
                                rename_map_mgr[col] = f"{val_int:,}"
                        except Exception:
                            pass
                    df_mgr_display.rename(columns=rename_map_mgr, inplace=True)

                    df_mgr_display.insert(0, "Chọn", False)

                    edited_df_mgr = st.data_editor(
                        df_mgr_display,
                        hide_index=True,
                        use_container_width=True,
                        key="editor_nhanvien_suaxoa_v103",
                    )

                    selected_rows_mgr = edited_df_mgr[edited_df_mgr["Chọn"] == True]
                    selected_seqs_xl = selected_rows_mgr["SO SEQ"].tolist()

                    st.markdown("---")
                    col_act1, col_act2, col_act3 = st.columns(3)
                    with col_act1:
                        if st.button("✏️ Sửa Cơ Cấu Mệnh Giá", key="btn_gdv_mo_sua_ccmg", use_container_width=True):
                            if len(selected_seqs_xl) != 1:
                                st.warning("⚠️ Vui lòng tích chọn **chính xác 1 dòng duy nhất** để mở form sửa!")
                            else:
                                target_seq_gdv = selected_seqs_xl[0]
                                r_check = df_mgr.loc[df_mgr["SO SEQ"] == target_seq_gdv, "TRANG THAI"].values[0]
                                if str(r_check).strip() in ["Chờ Phê Duyệt", "Từ Chối Phê Duyệt"]:
                                    st.session_state["sua_seq_dang_chon_gdv"] = target_seq_gdv
                                    r_init_g = df_editable_list[df_editable_list["SO SEQ"] == target_seq_gdv].iloc[0]
                                    for mg in DENOMINATIONS:
                                        val_mg_g = 0
                                        if mg in r_init_g and pd.notna(r_init_g[mg]):
                                            val_mg_g = int(r_init_g[mg])
                                        elif str(mg) in r_init_g and pd.notna(r_init_g[str(mg)]):
                                            val_mg_g = int(r_init_g[str(mg)])
                                        st.session_state[f"input_gdv_{target_seq_gdv}_{mg}"] = f"{val_mg_g:,}"
                                    st.rerun()
                                else:
                                    st.error("❌ Bản ghi đã ở trạng thái 'Duyệt' hoặc 'XL', GDV không có quyền sửa!")
                    with col_act2:
                        if st.button("🗑️ Xóa Bản Ghi", key="btn_xoa_nv", use_container_width=True):
                            if not selected_seqs_xl:
                                st.warning("⚠️ Vui lòng tích chọn bản ghi cần xóa!")
                            else:
                                try:
                                    err_cnt = 0
                                    valid_seqs_to_delete = []
                                    for seq in selected_seqs_xl:
                                        r_curr_stt = df_mgr.loc[df_mgr["SO SEQ"] == seq, "TRANG THAI"].values[0]
                                        if str(r_curr_stt).strip() in ["Chờ Phê Duyệt", "Từ Chối Phê Duyệt"]:
                                            valid_seqs_to_delete.append(seq)
                                        else:
                                            err_cnt += 1

                                    if valid_seqs_to_delete:
                                        df_mgr["TRANG THAI"] = df_mgr["TRANG THAI"].astype(str)
                                        df_mgr.loc[df_mgr["SO SEQ"].isin(valid_seqs_to_delete), "TRANG THAI"] = "Xóa"
                                        save_ds_gdtm(df_mgr, path_ds, sheet_id_ds=sheet_id_ds)

                                    if err_cnt > 0:
                                        st.warning(f"⚠️ Đã xóa các dòng hợp lệ. Có {err_cnt} bản ghi đã được **Duyệt** nên GDV không có quyền xóa!")
                                    else:
                                        st.warning("⚠️ Đã chuyển các bản ghi sang trạng thái **Xóa** thành công.")
                                    st.rerun()
                                except Exception as ex:
                                    st.error(f"❌ Lỗi xóa: {ex}")
                    with col_act3:
                        if st.button("⚡ Thực Thi Hạch Toán Kho (XL)", type="primary", key="btn_xl_compact", use_container_width=True):
                            if not selected_seqs_xl:
                                st.warning("⚠️ Vui lòng tích chọn ít nhất một giao dịch trên bảng!")
                            else:
                                cn_ng_seqs = []
                                other_seqs = []
                                for seq in selected_seqs_xl:
                                    row_item = df_mgr[df_mgr["SO SEQ"] == seq]
                                    if not row_item.empty:
                                        r_d = row_item.iloc[0]
                                        stt_d = str(r_d.get("TRANG THAI", "")).strip()
                                        lnv_d = str(r_d.get("LOAI NV", "")).strip()
                                        if stt_d == "Duyệt" and lnv_d in ["Cá Nhân", "NG"]:
                                            cn_ng_seqs.append(seq)
                                        else:
                                            other_seqs.append(seq)

                                if len(cn_ng_seqs) == 1 and not other_seqs:
                                    target_cn_ng_seq = cn_ng_seqs[0]
                                    st.session_state["xl_cn_seq"] = target_cn_ng_seq
                                    st.session_state[f"xl_loaihinh_{target_cn_ng_seq}"] = "Tiền mặt"
                                    for mg in DENOMINATIONS:
                                        st.session_state[f"xl_to_{target_cn_ng_seq}_{mg}"] = "0"
                                    st.session_state[f"xl_sotien_{target_cn_ng_seq}"] = "0"
                                    st.rerun()
                                elif len(cn_ng_seqs) > 1:
                                    st.warning("⚠️ Với nghiệp vụ **Cá Nhân** hoặc **NG**, vui lòng tích chọn **1 giao dịch duy nhất**.")
                                else:
                                    try:
                                        df_mgr["TRANG THAI"] = df_mgr["TRANG THAI"].astype(str)
                                        df_mgr["NGUOI XL"] = df_mgr["NGUOI XL"].astype(str)

                                        count_success = 0
                                        err_messages = []

                                        for seq in selected_seqs_xl:
                                            row_item = df_mgr[df_mgr["SO SEQ"] == seq]
                                            if not row_item.empty:
                                                row_data_item = row_item.iloc[0]
                                                curr_stt = str(row_data_item["TRANG THAI"]).strip()

                                                if curr_stt == "Duyệt":
                                                    ccmg_dict = _extract_row_ccmg(row_data_item)

                                                    success, msg = execute_hach_toan_kho(
                                                        path_gl,
                                                        row_data_item,
                                                        ccmg_dict,
                                                        df_all_tx=df_mgr,
                                                        current_seq=seq,
                                                        sheet_id_gl=sheet_id_gl,
                                                    )
                                                    if success:
                                                        df_mgr.loc[df_mgr["SO SEQ"] == seq, "TRANG THAI"] = "XL"
                                                        df_mgr.loc[df_mgr["SO SEQ"] == seq, "NGUOI XL"] = actor_display
                                                        count_success += 1
                                                    else:
                                                        err_messages.append(f"SEQ {seq}: {msg}")
                                                else:
                                                    err_messages.append(f"SEQ {seq}: Giao dịch phải ở trạng thái 'Duyệt' mới được hạch toán kho.")

                                        save_ds_gdtm(df_mgr, path_ds, sheet_id_ds=sheet_id_ds)

                                        final_msg_parts = []
                                        if count_success > 0:
                                            final_msg_parts.append(f"🎉 Đã hạch toán kho thành công {count_success} giao dịch và cập nhật Google Sheet!")
                                        if err_messages:
                                            for err in err_messages:
                                                final_msg_parts.append(f"❌ {err}")

                                        st.session_state["persistent_msg"] = "\n\n".join(final_msg_parts)
                                        st.session_state["persistent_type"] = "error" if err_messages else "success"
                                        st.rerun()
                                    except Exception as ex:
                                        st.session_state["persistent_msg"] = f"❌ Lỗi thực hiện hạch toán kho: {ex}"
                                        st.session_state["persistent_type"] = "error"
                                        st.rerun()

                    if "xl_cn_seq" in st.session_state and st.session_state["xl_cn_seq"] is not None:
                        target_xl_seq = st.session_state["xl_cn_seq"]
                        row_xl_match = df_mgr[df_mgr["SO SEQ"] == target_xl_seq]
                        if not row_xl_match.empty:
                            r_xl = row_xl_match.iloc[0]
                            loai_nv_xl = str(r_xl.get("LOAI NV", "")).strip()
                            try:
                                tong_tt_goc = float(r_xl.get("TONG THANH TIEN", 0) or 0)
                            except Exception:
                                tong_tt_goc = 0.0

                            with st.container(border=True):
                                st.markdown(f"#### 🧾 Nhập Tiền Khách Đem Đến Đổi & Hoàn Thành GD ({loai_nv_xl})")
                                st.caption(
                                    f"Mã SEQ: **`{target_xl_seq}`** | KH: **`{r_xl.get('TEN KH', '')}`** | "
                                    f"Loại NV: **`{loai_nv_xl}`** | TONG THANH TIEN (tạo mới): **`{tong_tt_goc:,.0f} VNĐ`**"
                                )

                                c_lh, c_st = st.columns(2)
                                with c_lh:
                                    loai_hinh = st.selectbox(
                                        "💳 Loại hình",
                                        ["Tiền mặt", "CK"],
                                        key=f"xl_loaihinh_{target_xl_seq}",
                                    )
                                is_ck = loai_hinh == "CK"

                                mg_xl_cols = st.columns(5)
                                xl_nop_to_map = {}
                                xl_tong_nop_mg = 0

                                def make_cb_xl_to(s_id, denom):
                                    def cb():
                                        v = _parse_int_formatted(st.session_state.get(f"xl_to_{s_id}_{denom}", "0"))
                                        st.session_state[f"xl_to_{s_id}_{denom}"] = f"{v:,}"
                                        if st.session_state.get(f"xl_loaihinh_{s_id}", "Tiền mặt") == "Tiền mặt":
                                            calc_sum = 0
                                            for d_item in DENOMINATIONS:
                                                cnt = _parse_int_formatted(st.session_state.get(f"xl_to_{s_id}_{d_item}", "0"))
                                                calc_sum += cnt * d_item
                                            st.session_state[f"xl_sotien_{s_id}"] = f"{calc_sum:,}"

                                    return cb

                                for idx, mg in enumerate(DENOMINATIONS):
                                    with mg_xl_cols[idx % 5]:
                                        k_to_xl = f"xl_to_{target_xl_seq}_{mg}"
                                        if k_to_xl not in st.session_state:
                                            st.session_state[k_to_xl] = "0"
                                        st.text_input(
                                            f"{mg:,} đ",
                                            key=k_to_xl,
                                            disabled=is_ck,
                                            on_change=make_cb_xl_to(target_xl_seq, mg),
                                        )
                                        so_to_xl = _parse_int_formatted(st.session_state.get(k_to_xl, "0"))
                                        xl_nop_to_map[mg] = so_to_xl
                                        xl_tong_nop_mg += so_to_xl * mg

                                if not is_ck:
                                    st.session_state[f"xl_sotien_{target_xl_seq}"] = f"{xl_tong_nop_mg:,}"

                                def cb_xl_sotien(s_id):
                                    val_st = _parse_int_formatted(st.session_state.get(f"xl_sotien_{s_id}", "0"))
                                    st.session_state[f"xl_sotien_{s_id}"] = f"{val_st:,}"

                                with c_st:
                                    st.text_input(
                                        "💰 Số tiền",
                                        key=f"xl_sotien_{target_xl_seq}",
                                        disabled=not is_ck,
                                        on_change=cb_xl_sotien,
                                        args=(target_xl_seq,),
                                    )

                                so_tien_nhap = float(_parse_int_formatted(st.session_state.get(f"xl_sotien_{target_xl_seq}", "0")))
                                so_tien_doi_thuc_te = float(xl_tong_nop_mg) if not is_ck else so_tien_nhap

                                col_ht1, col_ht2 = st.columns(2)
                                with col_ht1:
                                    if st.button("✅ Hoàn Thành GD", type="primary", key=f"btn_hoan_thanh_gd_{target_xl_seq}", use_container_width=True):
                                        if abs(so_tien_doi_thuc_te - tong_tt_goc) > 0.5:
                                            st.session_state["persistent_msg"] = (
                                                f"❌ Số tiền đổi ({so_tien_doi_thuc_te:,.0f} VNĐ) không khớp với "
                                                f"TONG THANH TIEN ở màn hình tạo mới ({tong_tt_goc:,.0f} VNĐ). "
                                                f"Chỉ khi 2 số khớp mới cho thực hiện giao dịch!"
                                            )
                                            st.session_state["persistent_type"] = "error"
                                            st.rerun()
                                        else:
                                            try:
                                                ccmg_nhap_moi = _extract_row_ccmg(r_xl)
                                                ok_ht, msg_ht = execute_hach_toan_kho(
                                                    path_gl,
                                                    r_xl,
                                                    ccmg_nhap_moi,
                                                    df_all_tx=df_mgr,
                                                    current_seq=target_xl_seq,
                                                    sheet_id_gl=sheet_id_gl,
                                                )
                                                if not ok_ht:
                                                    st.session_state["persistent_msg"] = f"❌ {msg_ht}"
                                                    st.session_state["persistent_type"] = "error"
                                                    st.rerun()
                                                else:
                                                    df_mgr["TRANG THAI"] = df_mgr["TRANG THAI"].astype(str)
                                                    df_mgr["NGUOI XL"] = df_mgr["NGUOI XL"].astype(str)
                                                    if "LOAI GD" not in df_mgr.columns:
                                                        df_mgr["LOAI GD"] = ""
                                                    df_mgr["LOAI GD"] = df_mgr["LOAI GD"].astype(str)

                                                    df_mgr.loc[df_mgr["SO SEQ"] == target_xl_seq, "LOAI GD"] = loai_hinh
                                                    df_mgr.loc[df_mgr["SO SEQ"] == target_xl_seq, "TRANG THAI"] = "XL"
                                                    df_mgr.loc[df_mgr["SO SEQ"] == target_xl_seq, "NGUOI XL"] = actor_display
                                                    df_mgr.loc[df_mgr["SO SEQ"] == target_xl_seq, "TONG THU"] = float(so_tien_doi_thuc_te)

                                                    for mg in DENOMINATIONS:
                                                        so_to_thu = 0.0 if is_ck else float(xl_nop_to_map.get(mg, 0))
                                                        col_thu_name = f"{mg}_THU"
                                                        if col_thu_name in df_mgr.columns:
                                                            df_mgr.loc[df_mgr["SO SEQ"] == target_xl_seq, col_thu_name] = so_to_thu

                                                    save_ds_gdtm(df_mgr, path_ds, sheet_id_ds=sheet_id_ds)

                                                    nop_map_for_print = {mg: 0 for mg in DENOMINATIONS} if is_ck else xl_nop_to_map
                                                    st.session_state["phieu_chi_print_data"] = {
                                                        "seq": target_xl_seq,
                                                        "loai_nv": loai_nv_xl,
                                                        "ten_kh": str(r_xl.get("TEN KH", "")),
                                                        "doi_so_to_map": ccmg_nhap_moi,
                                                        "nop_so_to_map": nop_map_for_print,
                                                        "tong_nop": so_tien_doi_thuc_te,
                                                    }
                                                    del st.session_state["xl_cn_seq"]
                                                    st.session_state["persistent_msg"] = (
                                                        f"🎉 Hoàn Thành GD thành công cho SEQ {target_xl_seq} ({loai_nv_xl}): "
                                                        f"đã lưu số tờ các cột _THU và hạch toán kho thành công!"
                                                    )
                                                    st.session_state["persistent_type"] = "success"
                                                    st.rerun()
                                            except Exception as ex:
                                                st.session_state["persistent_msg"] = f"❌ Lỗi khi Hoàn Thành GD: {ex}"
                                                st.session_state["persistent_type"] = "error"
                                                st.rerun()
                                with col_ht2:
                                    if st.button("↩️ Đóng Form", key=f"btn_close_xl_cn_{target_xl_seq}", use_container_width=True):
                                        del st.session_state["xl_cn_seq"]
                                        st.rerun()

                    if "sua_seq_dang_chon_gdv" in st.session_state and st.session_state["sua_seq_dang_chon_gdv"] is not None:
                        target_seq_gdv = st.session_state["sua_seq_dang_chon_gdv"]
                        row_target_gdv = df_mgr[df_mgr["SO SEQ"] == target_seq_gdv]

                        if not row_target_gdv.empty:
                            r_val_g = row_target_gdv.iloc[0]
                            with st.container(border=True):
                                st.markdown(f"#### ✍️ [GDV] Điều Chỉnh Cơ Cấu Mệnh Giá (Mã SEQ: `{target_seq_gdv}` - KH: `{r_val_g['TEN KH']}`)")

                                edit_mg_cols_g = st.columns(5)
                                new_ccmg_gdv = {}
                                new_total_gdv = 0

                                def make_callback_gdv(s_id, denomination):
                                    def cb():
                                        raw_text = st.session_state.get(f"input_gdv_{s_id}_{denomination}", "0")
                                        try:
                                            clean_str = str(raw_text).replace(",", "").strip()
                                            num_val = int(float(clean_str)) if clean_str else 0
                                            st.session_state[f"input_gdv_{s_id}_{denomination}"] = f"{num_val:,}"
                                        except Exception:
                                            st.session_state[f"input_gdv_{s_id}_{denomination}"] = "0"

                                    return cb

                                for idx, mg in enumerate(DENOMINATIONS):
                                    with edit_mg_cols_g[idx % 5]:
                                        key_name_g = f"input_gdv_{target_seq_gdv}_{mg}"
                                        if key_name_g not in st.session_state:
                                            old_to_g = 0
                                            if mg in r_val_g and pd.notna(r_val_g[mg]):
                                                old_to_g = int(r_val_g[mg])
                                            elif str(mg) in r_val_g and pd.notna(r_val_g[str(mg)]):
                                                old_to_g = int(r_val_g[str(mg)])
                                            st.session_state[key_name_g] = f"{old_to_g:,}"

                                        st.text_input(f"{mg:,} đ", key=key_name_g, on_change=make_callback_gdv(target_seq_gdv, mg))

                                        try:
                                            c_str_g = str(st.session_state[key_name_g]).replace(",", "").strip()
                                            val_sua_g = int(float(c_str_g)) if c_str_g else 0
                                        except Exception:
                                            val_sua_g = 0

                                        new_ccmg_gdv[mg] = val_sua_g
                                        new_total_gdv += val_sua_g * mg

                                st.metric(label="💰 Tổng Giá Trị Sau Khi Sửa", value=f"{new_total_gdv:,.0f} VNĐ")

                                col_fg1, col_fg2 = st.columns(2)
                                with col_fg1:
                                    if st.button("💾 Lưu Sửa Đổi (Gửi Duyệt Lại)", type="primary", key="btn_gdv_save_ccmg", use_container_width=True):
                                        ok_v_gdv, msg_v_gdv = validate_chi_kha_dung(
                                            path_gl,
                                            thu_chi_val=r_val_g.get("THU CHI", ""),
                                            loai_nv_val=r_val_g.get("LOAI NV", ""),
                                            don_vi_xl_val=r_val_g.get("DON VI XL", ""),
                                            ma_kh_val=r_val_g.get("MA KH CCCD", ""),
                                            ccmg_data=new_ccmg_gdv,
                                            df_all_tx=df_mgr,
                                            exclude_seq=target_seq_gdv,
                                        )
                                        if not ok_v_gdv:
                                            st.session_state["persistent_msg"] = f"{msg_v_gdv} — Chặn gửi duyệt lại, vui lòng điều chỉnh lại số tờ theo tồn khả dụng!"
                                            st.session_state["persistent_type"] = "error"
                                            st.rerun()
                                        else:
                                            try:
                                                for mg in DENOMINATIONS:
                                                    so_to_moi_g = int(new_ccmg_gdv[mg])
                                                    col_key = mg if mg in df_mgr.columns else (str(mg) if str(mg) in df_mgr.columns else None)
                                                    if col_key:
                                                        df_mgr.loc[df_mgr["SO SEQ"] == target_seq_gdv, col_key] = float(so_to_moi_g)
                                                    alt_t = f"{mg}_THANHTIEN"
                                                    if alt_t in df_mgr.columns:
                                                        df_mgr.loc[df_mgr["SO SEQ"] == target_seq_gdv, alt_t] = float(so_to_moi_g * mg)

                                                df_mgr.loc[df_mgr["SO SEQ"] == target_seq_gdv, "TONG THANH TIEN"] = float(new_total_gdv)
                                                df_mgr.loc[df_mgr["SO SEQ"] == target_seq_gdv, "TRANG THAI"] = "Chờ Phê Duyệt"
                                                save_ds_gdtm(df_mgr, path_ds, sheet_id_ds=sheet_id_ds)

                                                del st.session_state["sua_seq_dang_chon_gdv"]
                                                st.session_state["persistent_msg"] = (
                                                    f"🎉 Đã cập nhật cơ cấu mệnh giá và chuyển giao dịch SEQ {target_seq_gdv} "
                                                    f"về trạng thái **Chờ Phê Duyệt** thành công!"
                                                )
                                                st.session_state["persistent_type"] = "success"
                                                st.rerun()
                                            except Exception as ex:
                                                st.session_state["persistent_msg"] = f"❌ Lỗi: {ex}"
                                                st.session_state["persistent_type"] = "error"
                                                st.rerun()
                                with col_fg2:
                                    if st.button("↩️ Hủy Bỏ", key="btn_gdv_cancel_ccmg", use_container_width=True):
                                        del st.session_state["sua_seq_dang_chon_gdv"]
                                        st.rerun()

    # =========================================================================
    # TAB 5: BÁO CÁO
    # =========================================================================
    elif current_tab == "📊 Báo Cáo":
        st.markdown("#### 📊 Báo Cáo Giao Dịch & Tồn Quỹ Kho")
        st.caption(f"Đang áp dụng phân quyền theo nhóm **`{user_role}`** (`CoSo`: `{canbo_info.get('coso') or '—'}` | `DonVi`: `{canbo_info.get('donvi') or '—'}`)")
        bc_type = st.radio("Chọn loại báo cáo:", ["1. Báo cáo Giao dịch tiền mới", "2. Báo cáo Tồn quỹ kho (GL)"], horizontal=True)
        st.markdown("---")

        if bc_type.startswith("1"):
            st.markdown("##### 🔍 Bộ Lọc Dữ Liệu Báo Cáo Giao Dịch")
            try:
                df_bc1_raw = load_ds_gdtm(path_ds, sheet_id_ds=sheet_id_ds)
            except Exception as e:
                st.error(f"❌ Không thể đọc báo cáo giao dịch từ Google Sheets: {e}")
                df_bc1_raw = pd.DataFrame()

            if not df_bc1_raw.empty:
                df_bc1 = _filter_tx_report_by_role(df_bc1_raw, role_upper, canbo_info)

                if df_bc1.empty:
                    st.info("ℹ️ Không có giao dịch nào thuộc phạm vi phân quyền của tài khoản hiện tại.")
                else:
                    with st.container(border=True):
                        f_col1, f_col2, f_col3 = st.columns(3)
                        with f_col1:
                            min_dt = pd.to_datetime(df_bc1["NGAY HIEU LUC"], errors="coerce").min()
                            max_dt = pd.to_datetime(df_bc1["NGAY HIEU LUC"], errors="coerce").max()
                            if pd.isna(min_dt):
                                min_dt = date.today()
                            if pd.isna(max_dt):
                                max_dt = date.today()

                            tu_ngay = st.date_input("📅 Từ Ngày", value=min_dt, key="bc_tungay")
                        with f_col2:
                            den_ngay = st.date_input("📅 Đến Ngày", value=max_dt, key="bc_denngay")
                        with f_col3:
                            dv_col_name = "DON VI XL" if "DON VI XL" in df_bc1.columns else "DON VI LY"
                            all_dv = ["TẤT CẢ"] + sorted(list(df_bc1[dv_col_name].dropna().astype(str).unique()))
                            chon_dv = st.selectbox("🏢 Đơn Vị Xử Lý", all_dv, key="bc_donvi")

                        f_col4, _ = st.columns(2)
                        with f_col4:
                            all_tt = ["TẤT CẢ"] + sorted(list(df_bc1["TRANG THAI"].dropna().astype(str).unique()))
                            chon_tt = st.selectbox("📌 Trạng Thái", all_tt, key="bc_trangthai")

                    df_filtered_bc1 = df_bc1.copy()
                    df_filtered_bc1["NGAY_DT"] = pd.to_datetime(df_filtered_bc1["NGAY HIEU LUC"], errors="coerce").dt.date

                    df_filtered_bc1 = df_filtered_bc1[
                        (df_filtered_bc1["NGAY_DT"] >= tu_ngay) & (df_filtered_bc1["NGAY_DT"] <= den_ngay)
                    ]
                    if chon_dv != "TẤT CẢ":
                        df_filtered_bc1 = df_filtered_bc1[df_filtered_bc1[dv_col_name].astype(str) == chon_dv]
                    if chon_tt != "TẤT CẢ":
                        df_filtered_bc1 = df_filtered_bc1[df_filtered_bc1["TRANG THAI"].astype(str) == chon_tt]

                    df_filtered_bc1 = df_filtered_bc1.drop(columns=["NGAY_DT"], errors="ignore")

                    st.markdown(f"##### 📋 Danh Sách Giao Dịch (Hiển thị {len(df_filtered_bc1)} bản ghi)")

                    df_display = df_filtered_bc1.copy()
                    num_cols_bc = [
                        c
                        for c in df_display.columns
                        if isinstance(c, (int, float))
                        or str(c).isdigit()
                        or "THANH TIEN" in str(c)
                        or "TONG" in str(c)
                        or "_THU" in str(c)
                    ]
                    for col in num_cols_bc:
                        df_display[col] = (
                            pd.to_numeric(pd.Series(df_display[col].values.ravel()), errors="coerce")
                            .fillna(0)
                            .apply(lambda x: f"{int(x):,}" if x == int(x) else f"{x:,.2f}")
                        )

                    st.dataframe(df_display, use_container_width=True)

                    output = BytesIO()
                    with pd.ExcelWriter(output, engine="openpyxl") as writer:
                        df_filtered_bc1.to_excel(writer, index=False, sheet_name="GiaoDichTienMoi")
                    processed_data = output.getvalue()

                    st.download_button(
                        label="📥 Tải Xuống Báo Cáo Giao Dịch Đã Lọc (Excel .xlsx)",
                        data=processed_data,
                        file_name=f"BaoCao_GiaoDich_{date.today().strftime('%Y%m%d')}.xlsx",
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        use_container_width=True,
                    )
        else:
            st.markdown("##### 📦 Báo Cáo Tồn Quỹ Kho (GL) - Cấu Trúc 2 Khối (TRONG KHO & DON VI)")
            try:
                sync_gl_from_gsheet(path_gl, sheet_id_gl=sheet_id_gl)
            except Exception:
                pass

            if os.path.exists(path_gl):
                wb_gl_view = openpyxl.load_workbook(path_gl, data_only=True)
                ws_gl_view = wb_gl_view.active

                data_gl = []
                for r in range(1, ws_gl_view.max_row + 1):
                    row_vals = [ws_gl_view.cell(row=r, column=c).value for c in range(1, ws_gl_view.max_column + 1)]
                    data_gl.append(row_vals)

                if len(data_gl) >= 2:
                    raw_headers = data_gl[1]
                    unique_headers = []
                    seen_counts = {}

                    for idx, h in enumerate(raw_headers):
                        h_str = str(h).strip() if pd.notna(h) and str(h).strip() else f"Col_{idx+1}"
                        if idx < 2 or _is_meta_text_header(h_str):
                            unique_headers.append(h_str)
                        else:
                            block_suffix = " (Kho)" if idx < 21 else " (ĐV)"
                            full_name = f"{h_str}{block_suffix}"
                            if full_name in seen_counts:
                                seen_counts[full_name] += 1
                                full_name = f"{full_name} {seen_counts[full_name]}"
                            else:
                                seen_counts[full_name] = 0
                            unique_headers.append(full_name)

                    filtered_body_rows = _filter_gl_rows_by_role(data_gl[2:], raw_headers, role_upper, canbo_info)
                    df_gl_display = pd.DataFrame(filtered_body_rows, columns=unique_headers)

                    search_dv = st.text_input("🔍 Tìm kiếm theo Mã Đơn Vị hoặc Tên Đơn Vị", key="search_gl_dv")
                    if search_dv.strip() and not df_gl_display.empty:
                        q_norm = _norm_ma_dv(search_dv)
                        mask = (
                            df_gl_display.iloc[:, 0].astype(str).apply(_norm_ma_dv).str.contains(q_norm, case=False, na=False)
                            | df_gl_display.iloc[:, 1].astype(str).str.contains(search_dv.strip(), case=False, na=False)
                        )
                        df_gl_display = df_gl_display[mask]

                    st.markdown("---")
                    st.markdown(f"###### 📊 Bảng Số Dư Tồn Quỹ ({df_gl_display.shape[1]} cột):")

                    df_gl_formatted = df_gl_display.copy()
                    for col_idx in range(2, df_gl_formatted.shape[1]):
                        col_name = df_gl_formatted.columns[col_idx]
                        raw_h_name = raw_headers[col_idx] if col_idx < len(raw_headers) else ""
                        if _is_meta_text_header(raw_h_name):
                            continue
                        col_vals = df_gl_formatted[col_name].tolist()
                        df_gl_formatted[col_name] = [
                            f"{int(round(_parse_vn_number(v))):,}"
                            if _parse_vn_number(v).is_integer()
                            else f"{_parse_vn_number(v):,.2f}"
                            for v in col_vals
                        ]

                    st.dataframe(df_gl_formatted, use_container_width=True)

                    output_gl = BytesIO()
                    wb_gl_out = openpyxl.Workbook()
                    ws_gl_out = wb_gl_out.active
                    ws_gl_out.title = "TonQuyKho"

                    export_matrix = data_gl[:2] + filtered_body_rows
                    for r_idx, row in enumerate(export_matrix, start=1):
                        for c_idx, val in enumerate(row, start=1):
                            cell = ws_gl_out.cell(row=r_idx, column=c_idx, value=val)
                            h_name_c = raw_headers[c_idx - 1] if (c_idx - 1) < len(raw_headers) else ""
                            if r_idx >= 3 and c_idx > 2 and val is not None and not _is_meta_text_header(h_name_c):
                                num_v = _parse_vn_number(val)
                                cell.value = int(round(num_v)) if num_v.is_integer() else num_v
                                cell.number_format = "#,##0"

                    wb_gl_out.save(output_gl)
                    gl_excel_data = output_gl.getvalue()

                    st.download_button(
                        label="📥 Tải Xuống Báo Cáo Tồn Quỹ Kho (Excel .xlsx)",
                        data=gl_excel_data,
                        file_name=f"BaoCao_TonQuyKho_GL_{date.today().strftime('%Y%m%d')}.xlsx",
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        use_container_width=True,
                    )