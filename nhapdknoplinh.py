import streamlit as st
import pandas as pd
import numpy as np
import os
import re
import tempfile
from datetime import datetime, date, timedelta, timezone
import gspread
from google.oauth2.service_account import Credentials

GSHEET_SCOPES = [
    "https://www.googleapis.com/auth/spreadsheets",
    "https://www.googleapis.com/auth/drive",
]

BASE_COLS = [
    "Cơ sở",
    "Ngày lập",
    "Ngày hiệu lực",
    "Giờ Nộp Rút",
    "Tên khách hàng",
    "Loại GD",
    "Số Dư Khả Dụng",
    "Số tiền",
    "Loại tiền",
    "Trạng thái",
    "NguoiNhap",
    "NguoiXL",
    "Loại bản ghi",
    "Tổng Khả Dụng",
]

NUMERIC_COLS = {"Số Dư Khả Dụng", "Số tiền", "Tổng Khả Dụng"}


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


def _resolve_dk_sheet_id():
    candidate_keys = [
        "SHEET_ID_DS_DKNOPLINH",
        "SHEET_ID_DANGKYNOPLINH",
        "SHEET_ID_NOP_LINH",
        "SHEET_ID_DKNOPLINH",
    ]
    try:
        for k in candidate_keys:
            if k in st.secrets and str(st.secrets[k]).strip():
                return str(st.secrets[k]).strip()
        for sec_name in ["gsheets", "sheets", "google_sheets"]:
            if sec_name in st.secrets:
                for k in candidate_keys:
                    if k in st.secrets[sec_name] and str(st.secrets[sec_name][k]).strip():
                        return str(st.secrets[sec_name][k]).strip()
    except Exception:
        pass
    return ""


def _open_dk_spreadsheet(gc, sheet_id=""):
    sid = str(sheet_id or _resolve_dk_sheet_id()).strip()
    if sid:
        return gc.open_by_key(sid)
    return gc.open("Ds_dangkynoplinh")


@st.cache_data(ttl=60, show_spinner=False)
def _fetch_dk_sheet_matrix_cached(sheet_id_key):
    gc = _get_gspread_client()
    sh = _open_dk_spreadsheet(gc, sheet_id=sheet_id_key)
    return sh.sheet1.get_all_values()


def clear_dk_gsheet_cache():
    _fetch_dk_sheet_matrix_cached.clear()


def _ensure_dk_columns(df):
    if df is None or df.empty:
        out = pd.DataFrame(columns=BASE_COLS)
    else:
        out = df.copy()
        out.columns = [str(c).strip() for c in out.columns]
        for col in BASE_COLS:
            if col not in out.columns:
                out[col] = 0.0 if col in NUMERIC_COLS else ""
        # Giữ các cột chuẩn trước, sau đó giữ thêm cột phụ nếu có
        extra_cols = [c for c in out.columns if c not in BASE_COLS]
        out = out[BASE_COLS + extra_cols]

    if "Loại bản ghi" not in out.columns:
        out["Loại bản ghi"] = "GiaoDich"
    else:
        out["Loại bản ghi"] = out["Loại bản ghi"].fillna("").astype(str).apply(
            lambda x: "GiaoDich" if not x.strip() or x.strip().lower() == "nan" else x.strip()
        )

    for col in NUMERIC_COLS:
        if col in out.columns:
            out[col] = out[col].apply(_parse_vn_number)

    if "Tổng Khả Dụng" in out.columns and "Loại bản ghi" in out.columns:
        mask_sd = out["Loại bản ghi"] == "SoDuKhaDung"
        if mask_sd.any():
            for idx in out[mask_sd].index:
                tkd = _parse_vn_number(out.loc[idx, "Tổng Khả Dụng"])
                st_val = _parse_vn_number(out.loc[idx, "Số tiền"])
                if tkd == 0 and st_val != 0:
                    out.loc[idx, "Tổng Khả Dụng"] = st_val
                elif st_val == 0 and tkd != 0:
                    out.loc[idx, "Số tiền"] = tkd

    return out


def _matrix_to_dk_df(values):
    if not values:
        return _ensure_dk_columns(pd.DataFrame(columns=BASE_COLS))
    headers = [str(h).strip() if str(h).strip() else f"Col_{i+1}" for i, h in enumerate(values[0])]
    rows = values[1:]
    if not rows:
        return _ensure_dk_columns(pd.DataFrame(columns=headers))

    n_cols = len(headers)
    norm_rows = []
    for r in rows:
        if len(r) < n_cols:
            r = r + [""] * (n_cols - len(r))
        elif len(r) > n_cols:
            r = r[:n_cols]
        norm_rows.append(r)

    df = pd.DataFrame(norm_rows, columns=headers)
    return _ensure_dk_columns(df)


def _df_to_dk_worksheet(ws, df):
    df_out = _ensure_dk_columns(df)
    headers = [str(c) for c in df_out.columns]
    rows_out = []

    for _, row in df_out.iterrows():
        r_vals = []
        for col in df_out.columns:
            val = row[col]
            if col in NUMERIC_COLS:
                fval = _parse_vn_number(val)
                r_vals.append(int(round(fval)) if float(fval).is_integer() else float(fval))
            elif col == "Ngày hiệu lực":
                if pd.isna(val) or str(val).strip() == "" or str(val).strip().lower() == "nat":
                    r_vals.append("")
                elif isinstance(val, (datetime, pd.Timestamp)):
                    r_vals.append(val.strftime("%Y-%m-%d %H:%M:%S"))
                else:
                    r_vals.append(str(val).strip())
            else:
                if pd.isna(val) or str(val).strip().lower() in ["nan", "none", "nat"]:
                    r_vals.append("")
                else:
                    r_vals.append(str(val).strip())
        rows_out.append(r_vals)

    payload = [headers] + rows_out
    ws.clear()
    ws.update("A1", payload, value_input_option="USER_ENTERED")
    clear_dk_gsheet_cache()


def load_ds_dk_nop_linh(path_data_ds, sheet_id=""):
    sid = str(sheet_id or _resolve_dk_sheet_id()).strip()
    cache_key = sid or "__BY_TITLE__"
    try:
        values = _fetch_dk_sheet_matrix_cached(cache_key)
        df_gs = _matrix_to_dk_df(values)
        try:
            df_gs.to_excel(path_data_ds, index=False)
        except Exception:
            pass
        return df_gs
    except Exception as e_gs:
        if os.path.exists(path_data_ds):
            df_loc = pd.read_excel(path_data_ds)
            return _ensure_dk_columns(df_loc)
        raise e_gs


def save_ds_dk_nop_linh(df, path_data_ds, sheet_id=""):
    df_clean = _ensure_dk_columns(df)
    sid = str(sheet_id or _resolve_dk_sheet_id()).strip()

    gc = _get_gspread_client()
    sh = _open_dk_spreadsheet(gc, sheet_id=sid)
    _df_to_dk_worksheet(sh.sheet1, df_clean)

    try:
        df_clean.to_excel(path_data_ds, index=False)
    except Exception:
        pass


def show_dang_ky_nop_linh_page(base_dir, shared_data_dir, current_user="System"):
    st.subheader("📝 QUẢN LÝ ĐĂNG KÝ NỘP LĨNH TIỀN MẶT & SỐ DƯ KHẢ DỤNG")
    st.markdown(f"👤 **Cán bộ thao tác hiện tại:** `{current_user}`")

    safe_base_dir = _get_writable_dir(base_dir, "dk_nop_linh_base")
    safe_shared_dir = _get_writable_dir(shared_data_dir, "dk_nop_linh_shared")
    param_dir = _get_writable_dir(os.path.join(safe_base_dir, "parameters"), "dk_nop_linh_params")

    path_thamso_km = os.path.join(param_dir, "Thamso_KM.xlsx")
    path_thamso_tiente = os.path.join(param_dir, "Thamso_tiente.xlsx")
    path_data_ds = os.path.join(safe_shared_dir, "Ds_dangkynoplinh.xlsx")
    sheet_id_dk = _resolve_dk_sheet_id()

    TZ_VN = timezone(timedelta(hours=7))

    # 1. Danh sách Cơ sở cố định
    list_coso = ["Cơ sở 1", "Cơ sở 2", "CS HĐ", "CS HP", "Hub NVC"]

    # 2. Đọc danh sách Khách hàng từ Thamso_KM.xlsx
    list_kh = []
    if os.path.exists(path_thamso_km):
        try:
            df_km = pd.read_excel(path_thamso_km)
            col_kh = next(
                (c for c in df_km.columns if "tenkhachhang" in str(c).lower() or "khách hàng" in str(c).lower()),
                df_km.columns[0],
            )
            list_kh = df_km[col_kh].dropna().astype(str).tolist()
        except Exception:
            pass
    if not list_kh:
        list_kh = ["CN Ba Đình", "PGD Hoàn Kiếm", "CN Đống Đa"]

    # 3. Đọc danh sách Tiền tệ từ Thamso_tiente.xlsx
    list_tiente = []
    if os.path.exists(path_thamso_tiente):
        try:
            df_tt = pd.read_excel(path_thamso_tiente)
            col_tt = next(
                (c for c in df_tt.columns if "loai_tien" in str(c).lower() or "tiền" in str(c).lower() or "tiente" in str(c).lower()),
                df_tt.columns[0],
            )
            list_tiente = df_tt[col_tt].dropna().astype(str).tolist()
        except Exception:
            pass
    if not list_tiente:
        list_tiente = ["VND", "USD", "EUR", "JPY"]

    # Khởi tạo dữ liệu nếu chưa có trên Google Sheet & file local
    try:
        df_init_check = load_ds_dk_nop_linh(path_data_ds, sheet_id=sheet_id_dk)
        if df_init_check.empty and not os.path.exists(path_data_ds):
            save_ds_dk_nop_linh(pd.DataFrame(columns=BASE_COLS), path_data_ds, sheet_id=sheet_id_dk)
    except Exception as e:
        st.warning(f"⚠️ Chưa kết nối được Google Sheet Ds_dangkynoplinh lúc khởi tạo: {e}")
        if not os.path.exists(path_data_ds):
            try:
                pd.DataFrame(columns=BASE_COLS).to_excel(path_data_ds, index=False)
            except Exception as ex_loc:
                st.error(f"❌ Không thể tạo file dữ liệu cục bộ: {ex_loc}")

    action = st.radio(
        "Chọn chức năng:",
        [
            "Thêm mới giao dịch",
            "Nhập Số Dư Khả Dụng",
            "Xóa bản ghi (Chờ XL)",
            "Hoàn tất GD (Chờ XL)",
            "Báo cáo Đăng ký Nộp Lĩnh",
        ],
        horizontal=True,
    )
    st.markdown("---")

    # ---------------- 1. THÊM MỚI GIAO DỊCH ----------------
    if action == "Thêm mới giao dịch":
        st.markdown("#### ➕ Nhập liệu đăng ký Nộp / Lĩnh mới")

        if "form_data" not in st.session_state:
            st.session_state.form_data = None
        if "confirm_ghi" not in st.session_state:
            st.session_state.confirm_ghi = False

        col1, col2 = st.columns(2)
        with col1:
            t_coso = st.selectbox("1. Tên Cơ sở", list_coso, key="inp_coso")
            t_ngay_dk = datetime.now(TZ_VN).date()
            st.text(f"2. Ngày Đăng ký: {t_ngay_dk.strftime('%d/%m/%Y')}")

            t_ngay_hl = st.date_input("3. Ngày hiệu lực", value=t_ngay_dk, key="inp_ngay_hl")

            t_gio_nop_rut_str = st.text_input(
                "4. Giờ Nộp / Rút (Gõ liền số, vd: 930 hoặc 1430)",
                value="",
                key="inp_gio",
                placeholder="Ví dụ: 930",
            )

            raw_g = "".join([c for c in t_gio_nop_rut_str if c.isdigit()])
            if len(raw_g) == 3:
                formatted_gio = f"0{raw_g[0]}:{raw_g[1:]}:00"
                h, m, s = 0, int(raw_g[0]), int(raw_g[1:])
            elif len(raw_g) == 4:
                formatted_gio = f"{raw_g[:2]}:{raw_g[2:]}:00"
                h, m, s = int(raw_g[:2]), int(raw_g[2:4]), 0
            elif len(raw_g) >= 6:
                formatted_gio = f"{raw_g[:2]}:{raw_g[2:4]}:{raw_g[4:6]}"
                h, m, s = int(raw_g[:2]), int(raw_g[2:4]), int(raw_g[4:6])
            else:
                formatted_gio = "08:30:00"
                h, m, s = 8, 30, 0

            st.caption(f"💡 Giờ nhận diện tự động: **{formatted_gio}**")

            st.markdown("---")
            st.markdown("**5. Chọn Tên CN/PGD:**")
            search_box = st.text_input("🔍 Gõ từ khóa lọc nhanh PGD:", "", key="pgd_search_input")

            filtered_kh = [kh for kh in list_kh if search_box.lower() in kh.lower()] if search_box.strip() else list_kh
            if not filtered_kh:
                filtered_kh = ["Không tìm thấy kết quả phù hợp"]

            t_kh = st.selectbox(
                f"Kết quả lọc ({len(filtered_kh)} PGD):",
                filtered_kh,
                label_visibility="collapsed",
                key="inp_kh",
            )
            st.markdown("---")

        with col2:
            t_loai_gd = st.selectbox("6. Loại giao dịch", ["Nộp", "Lĩnh"], key="inp_loai_gd")
            t_loai_tien = st.selectbox("7. Loại tiền", list_tiente, key="inp_tiente")

            raw_sotien_input = st.text_input("8. Số tiền", value="0", key="inp_sotien")

            try:
                clean_chars = "".join([c for c in raw_sotien_input if c.isdigit()])
                numeric_val = float(clean_chars) if clean_chars else 0.0
                formatted_display = f"{numeric_val:,.0f}"
            except Exception:
                numeric_val = 0.0
                formatted_display = "0"

            st.markdown(
                f"💡 **Số tiền hiển thị chính xác:** <span style='color: #D4849D; font-size: 1.2em; font-weight: bold;'>{formatted_display}</span>",
                unsafe_allow_html=True,
            )

        submitted = st.button("💾 Ghi dữ liệu", type="primary", use_container_width=True)

        if submitted:
            try:
                ngay_gio_hl_dt = datetime.combine(t_ngay_hl, datetime.min.time().replace(hour=h, minute=m, second=s))

                st.session_state.form_data = {
                    "Cơ sở": t_coso,
                    "Ngày lập": t_ngay_dk.strftime("%Y-%m-%d"),
                    "Ngày hiệu lực": ngay_gio_hl_dt.strftime("%Y-%m-%d %H:%M:%S"),
                    "Giờ Nộp Rút": formatted_gio,
                    "Tên khách hàng": t_kh,
                    "Loại GD": t_loai_gd,
                    "Số Dư Khả Dụng": 0.0,
                    "Số tiền": float(numeric_val),
                    "Loại tiền": t_loai_tien,
                    "Trạng thái": "Chờ XL",
                    "NguoiNhap": str(current_user),
                    "NguoiXL": str(current_user),
                    "Loại bản ghi": "GiaoDich",
                    "Tổng Khả Dụng": 0.0,
                }
                st.session_state.confirm_ghi = True
            except Exception as e:
                st.error(f"❌ Lỗi dữ liệu hoặc định dạng giờ: {e}")

        if st.session_state.get("confirm_ghi", False) and st.session_state.get("form_data") is not None:
            st.warning("⚠️ **Bạn có chắc chắn muốn ghi bản ghi đăng ký nộp lĩnh này vào Google Sheet Ds_dangkynoplinh không?**")

            c_yes, c_no = st.columns(2)
            with c_yes:
                if st.button("✅ Yes (Đồng ý ghi)", use_container_width=True, key="btn_yes_ghi"):
                    try:
                        new_row = st.session_state.form_data
                        df_current = load_ds_dk_nop_linh(path_data_ds, sheet_id=sheet_id_dk)
                        df_updated = pd.concat([df_current, pd.DataFrame([new_row])], ignore_index=True)
                        save_ds_dk_nop_linh(df_updated, path_data_ds, sheet_id=sheet_id_dk)

                        st.success(f"🎉 Ghi lên Google Sheet Ds_dangkynoplinh thành công bởi `{current_user}`! Trạng thái: [Chờ XL]")
                        st.session_state.confirm_ghi = False
                        st.session_state.form_data = None
                        st.rerun()
                    except Exception as e:
                        st.error(f"❌ Lỗi khi ghi lên Google Sheet Ds_dangkynoplinh: {e}")
            with c_no:
                if st.button("❌ No (Hủy bỏ)", use_container_width=True, key="btn_no_ghi"):
                    st.info("ℹ️ Đã hủy thao tác ghi dữ liệu.")
                    st.session_state.confirm_ghi = False
                    st.session_state.form_data = None
                    st.rerun()

    # ---------------- 2. NHẬP SỐ DƯ KHẢ DỤNG (QUÉT TÌM VÀ GHI ĐÈ) ----------------
    elif action == "Nhập Số Dư Khả Dụng":
        st.markdown("#### 💰 Màn Hình Nhập Số Dư Khả Dụng")

        with st.container(border=True):
            col_sk1, col_sk2, col_sk3 = st.columns(3)
            with col_sk1:
                sd_ngay_hl = st.date_input("📅 Ngày hiệu lực", value=datetime.now(TZ_VN).date(), key="sd_ngay_hl")
            with col_sk2:
                sd_coso = st.selectbox("🏢 Cơ sở", list_coso, key="sd_coso")
            with col_sk3:
                sd_tiente = st.selectbox("💵 Loại tiền", list_tiente, key="sd_tiente")

            st.markdown("---")
            raw_sodu_input = st.text_input("💵 Nhập tổng số tiền Số Dư Khả Dụng", value="0", key="sd_sotien_input")

            try:
                clean_sodu_chars = "".join([c for c in raw_sodu_input if c.isdigit()])
                numeric_sodu = float(clean_sodu_chars) if clean_sodu_chars else 0.0
                formatted_sodu_disp = f"{numeric_sodu:,.0f}"
            except Exception:
                numeric_sodu = 0.0
                formatted_sodu_disp = "0"

            st.markdown(
                f"💡 **Số dư khả dụng xác nhận:** <span style='color: #2E8B57; font-size: 1.3em; font-weight: bold;'>{formatted_sodu_disp}</span>",
                unsafe_allow_html=True,
            )

        if st.button("💾 Lưu Số Dư Khả Dụng", type="primary", use_container_width=True):
            try:
                df_all = load_ds_dk_nop_linh(path_data_ds, sheet_id=sheet_id_dk)
                date_str = sd_ngay_hl.strftime("%Y-%m-%d")

                found_idx = -1
                if not df_all.empty and "Loại bản ghi" in df_all.columns:
                    tmp_dates = pd.to_datetime(df_all["Ngày hiệu lực"], errors="coerce").dt.strftime("%Y-%m-%d")
                    for idx, row in df_all.iterrows():
                        if (
                            str(row.get("Loại bản ghi", "")).strip() == "SoDuKhaDung"
                            and str(row.get("Cơ sở", "")).strip() == str(sd_coso).strip()
                            and str(tmp_dates.loc[idx]) == date_str
                            and str(row.get("Loại tiền", "")).strip() == str(sd_tiente).strip()
                        ):
                            found_idx = idx
                            break

                if found_idx != -1:
                    df_all.loc[found_idx, "Số tiền"] = float(numeric_sodu)
                    df_all.loc[found_idx, "Tổng Khả Dụng"] = float(numeric_sodu)
                    df_all.loc[found_idx, "Số Dư Khả Dụng"] = float(numeric_sodu)
                    df_all.loc[found_idx, "Ngày lập"] = datetime.now(TZ_VN).strftime("%Y-%m-%d")
                    df_all.loc[found_idx, "NguoiNhap"] = str(current_user)
                    msg = f"Đã ghi đè cập nhật số dư khả dụng cơ sở `{sd_coso}` ngày `{sd_ngay_hl.strftime('%d/%m/%Y')}` trên Google Sheet thành công!"
                else:
                    new_sodu_row = {
                        "Cơ sở": sd_coso,
                        "Ngày lập": datetime.now(TZ_VN).strftime("%Y-%m-%d"),
                        "Ngày hiệu lực": datetime.combine(sd_ngay_hl, datetime.min.time()).strftime("%Y-%m-%d %H:%M:%S"),
                        "Giờ Nộp Rút": "00:00:00",
                        "Tên khách hàng": "ĐIỀU CHỈNH SỐ DƯ KHẢ DỤNG",
                        "Loại GD": "Số Dư Khả Dụng",
                        "Số Dư Khả Dụng": float(numeric_sodu),
                        "Số tiền": float(numeric_sodu),
                        "Loại tiền": sd_tiente,
                        "Trạng thái": "HT",
                        "NguoiNhap": str(current_user),
                        "NguoiXL": str(current_user),
                        "Loại bản ghi": "SoDuKhaDung",
                        "Tổng Khả Dụng": float(numeric_sodu),
                    }
                    df_all = pd.concat([df_all, pd.DataFrame([new_sodu_row])], ignore_index=True)
                    msg = f"Đã thêm mới số dư khả dụng cơ sở `{sd_coso}` ngày `{sd_ngay_hl.strftime('%d/%m/%Y')}` lên Google Sheet thành công!"

                save_ds_dk_nop_linh(df_all, path_data_ds, sheet_id=sheet_id_dk)
                st.success(f"🎉 {msg}")
                st.rerun()
            except Exception as e:
                st.error(f"❌ Lỗi lưu số dư khả dụng lên Google Sheet: {e}")

    # ---------------- 3. XÓA BẢN GHI ----------------
    elif action == "Xóa bản ghi (Chờ XL)":
        st.markdown("#### 🗑️ Quản lý Xóa bản ghi (Chờ XL)")
        try:
            df_all = load_ds_dk_nop_linh(path_data_ds, sheet_id=sheet_id_dk)
        except Exception as e:
            st.error(f"❌ Không thể tải dữ liệu từ Google Sheet: {e}")
            return

        if df_all.empty:
            st.info("ℹ️ Không có dữ liệu trên Google Sheet Ds_dangkynoplinh.")
            return

        df_cho = df_all[(df_all["Trạng thái"].astype(str).str.strip() == "Chờ XL") & (df_all["Loại bản ghi"] == "GiaoDich")].copy()

        if df_cho.empty:
            st.info("ℹ️ Không có giao dịch nào đang ở trạng thái 'Chờ XL'.")
        else:
            df_cho.insert(0, "Chọn", False)
            edited_df = st.data_editor(
                df_cho,
                column_config={"Chọn": st.column_config.CheckboxColumn("Tích chọn", required=True)},
                disabled=[c for c in df_cho.columns if c != "Chọn"],
                use_container_width=True,
                key="editor_xoa",
            )

            if st.button("⚠️ Xác nhận Xóa các dòng đã tích chọn", type="primary"):
                selected_rows = edited_df[edited_df["Chọn"] == True]
                if selected_rows.empty:
                    st.warning("⚠️ Bạn chưa tích chọn dòng nào để xóa!")
                else:
                    success_count = 0
                    error_messages = []
                    now_vn = datetime.now(TZ_VN)

                    for real_idx, row in selected_rows.iterrows():
                        try:
                            raw_val = row["Ngày hiệu lực"]
                            dt_hieu_luc = (
                                raw_val.to_pydatetime()
                                if hasattr(raw_val, "to_pydatetime")
                                else (raw_val if isinstance(raw_val, datetime) else pd.to_datetime(str(raw_val), errors="coerce").to_pydatetime())
                            )
                            ngay_hieu_luc = dt_hieu_luc.date()
                            ngay_hien_hanh = now_vn.date()

                            du_dieu_kien_xoa = False
                            if ngay_hieu_luc > ngay_hien_hanh:
                                du_dieu_kien_xoa = True
                            elif ngay_hieu_luc == ngay_hien_hanh:
                                base_dt = datetime.combine(ngay_hieu_luc, datetime.min.time())
                                if now_vn.replace(tzinfo=None) <= base_dt + timedelta(hours=3):
                                    du_dieu_kien_xoa = True

                            if du_dieu_kien_xoa:
                                df_all.loc[real_idx, "Trạng thái"] = "Xóa"
                                df_all.loc[real_idx, "NguoiXL"] = str(current_user)
                                success_count += 1
                            else:
                                error_messages.append(f"Dòng {real_idx} đã quá hạn 3 tiếng so với giờ hiệu lực.")
                        except Exception as e:
                            error_messages.append(f"Dòng {real_idx} lỗi: {e}")

                    if success_count > 0:
                        try:
                            save_ds_dk_nop_linh(df_all, path_data_ds, sheet_id=sheet_id_dk)
                            st.success(f"✅ Đã xóa thành công {success_count} bản ghi trên Google Sheet bởi `{current_user}`!")
                        except Exception as e_save:
                            st.error(f"❌ Lỗi cập nhật Google Sheet khi xóa: {e_save}")
                    for err in error_messages:
                        st.error(f"❌ {err}")
                    if success_count > 0:
                        st.rerun()

    # ---------------- 4. HOÀN TẤT GD (ĐỐI NỘP + / TRỪ LĨNH - THEO NGUYÊN TẮC) ----------------
    elif action == "Hoàn tất GD (Chờ XL)":
        st.markdown("#### ✅ Hoàn tất Giao dịch & Cập Nhật Số Dư Khả Dụng (+ Nộp / - Lĩnh)")
        try:
            df_all = load_ds_dk_nop_linh(path_data_ds, sheet_id=sheet_id_dk)
        except Exception as e:
            st.error(f"❌ Không thể tải dữ liệu từ Google Sheet: {e}")
            return

        if df_all.empty:
            st.info("ℹ️ Không có dữ liệu trên Google Sheet Ds_dangkynoplinh.")
            return

        df_cho = df_all[(df_all["Trạng thái"].astype(str).str.strip() == "Chờ XL") & (df_all["Loại bản ghi"] == "GiaoDich")].copy()

        if df_cho.empty:
            st.info("ℹ️ Không có giao dịch 'Chờ XL' nào.")
        else:
            df_cho.insert(0, "Chọn", False)
            edited_df_ht = st.data_editor(
                df_cho,
                column_config={"Chọn": st.column_config.CheckboxColumn("Tích chọn", required=True)},
                disabled=[c for c in df_cho.columns if c != "Chọn"],
                use_container_width=True,
                key="editor_hoantat",
            )

            if st.button("🚀 Xác nhận Hoàn tất (+ Nộp / - Lĩnh số dư khả dụng)", type="primary"):
                selected_rows_ht = edited_df_ht[edited_df_ht["Chọn"] == True]
                if selected_rows_ht.empty:
                    st.warning("⚠️ Bạn chưa tích chọn dòng nào để hoàn tất!")
                else:
                    success_count = 0
                    error_messages_ht = []
                    now_vn = datetime.now(TZ_VN)

                    for real_idx, row in selected_rows_ht.iterrows():
                        try:
                            coso_gd = str(row["Cơ sở"]).strip()
                            loai_gd = str(row["Loại GD"]).strip()
                            sotien_gd = _parse_vn_number(row.get("Số tiền", 0))
                            loaitien_gd = str(row["Loại tiền"]).strip()

                            raw_date = row["Ngày hiệu lực"]
                            date_str = pd.to_datetime(raw_date, errors="coerce").strftime("%Y-%m-%d")
                            if not date_str or date_str == "NaT":
                                date_str = now_vn.strftime("%Y-%m-%d")

                            found_sd_idx = -1
                            for idx_row, r_data in df_all.iterrows():
                                if str(r_data.get("Loại bản ghi", "")).strip() == "SoDuKhaDung":
                                    r_coso = str(r_data.get("Cơ sở", "")).strip()
                                    r_tiente = str(r_data.get("Loại tiền", "")).strip()
                                    r_ngay = pd.to_datetime(r_data.get("Ngày hiệu lực", ""), errors="coerce").strftime("%Y-%m-%d")
                                    if r_coso == coso_gd and r_tiente == loaitien_gd and r_ngay == date_str:
                                        found_sd_idx = idx_row
                                        break

                            if found_sd_idx != -1:
                                cur_kd = _parse_vn_number(df_all.loc[found_sd_idx, "Tổng Khả Dụng"])
                                if loai_gd == "Nộp":
                                    new_kd = cur_kd + sotien_gd
                                else:
                                    new_kd = max(0.0, cur_kd - sotien_gd)

                                df_all.loc[found_sd_idx, "Tổng Khả Dụng"] = new_kd
                                df_all.loc[found_sd_idx, "Số tiền"] = new_kd
                                df_all.loc[found_sd_idx, "Số Dư Khả Dụng"] = new_kd
                            else:
                                init_kd = sotien_gd if loai_gd == "Nộp" else 0.0
                                new_sodu_row = {
                                    "Cơ sở": coso_gd,
                                    "Ngày lập": datetime.now(TZ_VN).strftime("%Y-%m-%d"),
                                    "Ngày hiệu lực": pd.to_datetime(date_str).strftime("%Y-%m-%d %H:%M:%S"),
                                    "Giờ Nộp Rút": "00:00:00",
                                    "Tên khách hàng": "ĐIỀU CHỈNH TỰ ĐỘNG KHI HOÀN TẤT",
                                    "Loại GD": "Số Dư Khả Dụng",
                                    "Số Dư Khả Dụng": float(init_kd),
                                    "Số tiền": float(init_kd),
                                    "Loại tiền": loaitien_gd,
                                    "Trạng thái": "HT",
                                    "NguoiNhap": str(current_user),
                                    "NguoiXL": str(current_user),
                                    "Loại bản ghi": "SoDuKhaDung",
                                    "Tổng Khả Dụng": float(init_kd),
                                }
                                df_all = pd.concat([df_all, pd.DataFrame([new_sodu_row])], ignore_index=True)

                            df_all.loc[real_idx, "Trạng thái"] = "HT"
                            df_all.loc[real_idx, "NguoiXL"] = str(current_user)
                            success_count += 1
                        except Exception as e:
                            error_messages_ht.append(f"Dòng {real_idx} lỗi: {e}")

                    if success_count > 0:
                        try:
                            save_ds_dk_nop_linh(df_all, path_data_ds, sheet_id=sheet_id_dk)
                            st.success(f"🎉 Hoàn tất thành công {success_count} giao dịch trên Google Sheet theo nguyên tắc (+ Nộp / - Lĩnh)!")
                        except Exception as e_save:
                            st.error(f"❌ Lỗi cập nhật Google Sheet khi hoàn tất: {e_save}")
                    for err in error_messages_ht:
                        st.error(f"❌ {err}")
                    if success_count > 0:
                        st.rerun()

    # ---------------- 5. BÁO CÁO ----------------
    elif action == "Báo cáo Đăng ký Nộp Lĩnh":
        st.markdown("#### 📊 Báo Cáo Tổng Hợp Đăng Ký Nộp Lĩnh & Số Dư Khả Dụng Thực Tế (TL)")
        try:
            df_rep = load_ds_dk_nop_linh(path_data_ds, sheet_id=sheet_id_dk)
        except Exception as e:
            st.error(f"❌ Không thể đọc báo cáo từ Google Sheet Ds_dangkynoplinh: {e}")
            return

        if df_rep.empty:
            st.warning("⚠️ Dữ liệu trên Google Sheet Ds_dangkynoplinh đang trống.")
            return

        col_f1, col_f2, col_f3 = st.columns(3)
        with col_f1:
            rep_start = st.date_input("Từ ngày hiệu lực", value=datetime.now(TZ_VN).date(), key="rep_start")
        with col_f2:
            rep_end = st.date_input("Đến ngày hiệu lực", value=datetime.now(TZ_VN).date(), key="rep_end")
        with col_f3:
            rep_coso = st.selectbox("Chọn Cơ sở", ["All"] + list_coso, key="rep_coso")

        col_f4, col_f5 = st.columns(2)
        available_tt = (
            df_rep["Trạng thái"].dropna().astype(str).unique().tolist()
            if "Trạng thái" in df_rep.columns
            else ["Chờ XL", "HT"]
        )
        with col_f4:
            rep_tt = st.multiselect("Chọn Trạng thái", available_tt, default=available_tt, key="rep_sel_tt")
        with col_f5:
            rep_tiente = st.selectbox("Chọn Loại tiền tệ báo cáo", list_tiente, key="rep_sel_tiente")

        if st.button("⚡ Chạy Báo Cáo", type="primary", key="btn_run_bc"):
            df_rep_work = _ensure_dk_columns(df_rep)
            df_rep_work["Clean_Date"] = pd.to_datetime(df_rep_work["Ngày hiệu lực"], errors="coerce").dt.date
            df_rep_work = df_rep_work.dropna(subset=["Clean_Date"])

            start_d = pd.to_datetime(rep_start).date()
            end_d = pd.to_datetime(rep_end).date()

            mask = (df_rep_work["Clean_Date"] >= start_d) & (df_rep_work["Clean_Date"] <= end_d)
            if rep_coso != "All":
                mask = mask & (df_rep_work["Cơ sở"].astype(str).str.strip() == str(rep_coso).strip())
            if rep_tt:
                mask = mask & (df_rep_work["Trạng thái"].astype(str).isin(rep_tt))
            mask = mask & (df_rep_work["Loại tiền"].astype(str).str.strip() == str(rep_tiente).strip())

            df_filtered = df_rep_work[mask].copy()

            if df_filtered.empty:
                st.info("ℹ️ Không tìm thấy dữ liệu phù hợp với các tiêu chí lọc.")
            else:
                mask_sd = df_filtered["Loại bản ghi"] == "SoDuKhaDung"
                base_sodu = df_filtered.loc[mask_sd, "Số tiền"].sum() if mask_sd.any() else 0.0

                mask_cho_xl = (df_filtered["Trạng thái"] == "Chờ XL") & (df_filtered["Loại bản ghi"] == "GiaoDich")
                thu_cho_xl = df_filtered.loc[mask_cho_xl & (df_filtered["Loại GD"] == "Nộp"), "Số tiền"].sum()
                chi_cho_xl = df_filtered.loc[mask_cho_xl & (df_filtered["Loại GD"] == "Lĩnh"), "Số tiền"].sum()

                so_du_kha_dung_tl = base_sodu + thu_cho_xl - chi_cho_xl

                st.markdown("---")
                c1, c2, c3, c4 = st.columns(4)
                c1.metric("💰 Số Dư Khả Dụng Gốc", f"{base_sodu:,.0f}")
                c2.metric("📈 Thu (Chờ XL)", f"{thu_cho_xl:,.0f}")
                c3.metric("📉 Chi (Chờ XL)", f"{chi_cho_xl:,.0f}")
                c4.metric(f"🌟 Số Dư Khả Dụng TL ({rep_tiente})", f"{so_du_kha_dung_tl:,.0f}")
                st.markdown("---")

                df_gd_only = df_filtered[df_filtered["Loại bản ghi"] == "GiaoDich"].copy()
                if not df_gd_only.empty:
                    df_gd_only["Số tiền Nộp"] = df_gd_only.apply(
                        lambda r: r["Số tiền"] if str(r["Loại GD"]).strip() == "Nộp" else 0, axis=1
                    )
                    df_gd_only["Số tiền Lĩnh"] = df_gd_only.apply(
                        lambda r: r["Số tiền"] if str(r["Loại GD"]).strip() == "Lĩnh" else 0, axis=1
                    )

                    table_out = pd.DataFrame(
                        {
                            "Cơ sở": df_gd_only["Cơ sở"],
                            "Người nhập": df_gd_only["NguoiNhap"].fillna("").astype(str),
                            "Người xử lý": df_gd_only["NguoiXL"].fillna("").astype(str),
                            "Ngày Đăng ký": df_gd_only["Ngày lập"],
                            "Ngày hiệu lực": df_gd_only["Ngày hiệu lực"],
                            "Giờ Nộp Rút": df_gd_only["Giờ Nộp Rút"],
                            "CN/PGD": df_gd_only["Tên khách hàng"],
                            "Trạng thái": df_gd_only["Trạng thái"],
                            f"Số tiền Nộp ({rep_tiente})": df_gd_only["Số tiền Nộp"],
                            f"Số tiền Lĩnh ({rep_tiente})": df_gd_only["Số tiền Lĩnh"],
                        }
                    )
                    st.dataframe(
                        table_out.style.format(
                            {
                                f"Số tiền Nộp ({rep_tiente})": "{:,.0f}",
                                f"Số tiền Lĩnh ({rep_tiente})": "{:,.0f}",
                            }
                        ),
                        use_container_width=True,
                    )
                else:
                    st.info("ℹ️ Không có giao dịch phát sinh nào trong khoảng thời gian và bộ lọc đã chọn.")