import os
import re
import json
import uuid
import numpy as np
import pandas as pd
from datetime import datetime
from pathlib import Path
import openpyxl
from openpyxl import load_workbook
from openpyxl.styles import Font, Alignment, PatternFill
from openpyxl.utils import get_column_letter

from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls


# ==============================================================================
# 1. CÁC HÀM TIỀN XỬ LÝ & TỔNG HỢP DỮ LIỆU GỐC (BC_th.py)
# ==============================================================================

def no_accent_vietnamese(s):
    s = str(s).lower()
    s = re.sub(r'[àáạảãâầấậẩẫăằắặẳẵ]', 'a', s)
    s = re.sub(r'[èéẹẻẽêềếệểễ]', 'e', s)
    s = re.sub(r'[òóọỏõôồốộổổơờớợởỡ]', 'o', s)
    s = re.sub(r'[ùúụủũưừứựửữ]', 'u', s)
    s = re.sub(r'[ìíịỉĩ]', 'i', s)
    s = re.sub(r'[ỳýỵỷỹ]', 'y', s)
    s = re.sub(r'[đ]', 'd', s)
    return re.sub(r'\s+', '', s)


def process_flat_header(file_path):
    try:
        df = pd.read_excel(file_path, header=[0, 1])
    except Exception:
        df = pd.read_excel(file_path, header=0)

    new_columns = []
    current_currency = "VND"

    for col in df.columns:
        try:
            if isinstance(col, tuple):
                c1 = str(col[0]).strip() if len(col) > 0 and pd.notnull(col[0]) else ""
                c2 = str(col[1]).strip() if len(col) > 1 and pd.notnull(col[1]) else ""
            else:
                c1 = str(col).strip()
                c2 = ""

            c1_upper = c1.upper()
            if any(curr in c1_upper for curr in ['VND', 'USD', 'EUR', 'JPY']):
                for curr in ['VND', 'USD', 'EUR', 'JPY']:
                    if curr in c1_upper:
                        current_currency = curr
                        break
            elif "Unnamed" not in c1 and c1 != "" and "nan" not in c1.lower():
                current_currency = c1.upper().strip()

            clean1, clean2 = no_accent_vietnamese(c1), no_accent_vietnamese(c2)
            c_combined = clean1 + "_" + clean2

            if "sodien" in c_combined or "so_dien" in c_combined:
                new_columns.append(f"IGNORE_COL_{len(new_columns)}")
                continue

            if "ngayhieuluc" in c_combined or ("ngay" in c_combined and "luc" in c_combined) or "ngay" in clean2:
                new_columns.append("NgayHieuLuc")
            elif "loainghiepvu" in c_combined or "nghiepvu" in c_combined or "nghiep" in clean2:
                new_columns.append("LoaiNghiepVu")
            elif "thuquy" in c_combined or "thu quy" in clean2:
                new_columns.append("ThuQuy")
            elif "laixe" in c_combined or "lai xe" in clean2:
                new_columns.append("LaiXe")
            elif "tuyentiepquy" in c_combined or "tuyen" in c_combined:
                new_columns.append("TuyenTiepQuy")
            elif "khachhang" in c_combined or "tenkh" in c_combined or "khach" in clean2:
                new_columns.append("KhachHang")
            elif "coso" in c_combined or "co so" in clean2:
                new_columns.append("CoSo")
            elif "diadiem" in c_combined or "noplinh" in c_combined:
                new_columns.append("DiaDiemNopLinh")
            elif "thanh tien" in c2.lower() or "thanhtien" in clean1 or "thanhtien" in clean2:
                matched_cc = next((cc for cc in ['VND', 'USD', 'EUR', 'JPY'] if cc in current_currency or cc in c1.upper()), "VND")
                new_columns.append(f"{matched_cc}_ThanhTien")
            else:
                denom_clean = re.sub(r'[.,\s]', '', c2)
                if denom_clean.isdigit():
                    new_columns.append(f"{current_currency}_{denom_clean}")
                else:
                    if "Unnamed" in c2 or c2 == "":
                        new_columns.append(f"{current_currency}_{c1}")
                    else:
                        new_columns.append(f"{current_currency}_{c2}")
        except Exception:
            new_columns.append(f"Col_{len(new_columns)}")

    counts = {}
    final_cols = []
    for c in new_columns:
        counts[c] = counts.get(c, -1) + 1
        final_cols.append(f"{c}.{counts[c]}" if counts[c] > 0 else c)
    df.columns = final_cols
    return df


def clean_and_prepare_file1(file_path):
    if not os.path.exists(file_path):
        return pd.DataFrame()
    df = process_flat_header(file_path)
    str_cols = ['NgayHieuLuc', 'LoaiNghiepVu', 'ThuQuy', 'LaiXe', 'TuyenTiepQuy', 'KhachHang', 'CoSo']
    for col in str_cols:
        if col in df.columns:
            df[col] = df[col].astype(str).str.strip()
    if 'NgayHieuLuc' in df.columns:
        df['NgayHieuLuc'] = pd.to_datetime(df['NgayHieuLuc'], errors='coerce')

    if 'CoSo' in df.columns:
        df['CoSo'] = df['CoSo'].apply(lambda x: "Hub NVC" if "hub" in str(x).lower() and "nvc" in str(x).lower() else str(x).strip())
    if 'KhachHang' in df.columns:
        df['LoaiDoiTuong'] = df['KhachHang'].apply(lambda x: "Chi nhánh" if str(x)[:3] == "000" else "Phòng giao dịch")

    df['Is_Count_Turn'] = 1
    return _finalize_file_data(df, is_file2=False)


def clean_and_prepare_file2(file_path):
    if not os.path.exists(file_path):
        return pd.DataFrame()
    df = process_flat_header(file_path)

    info_fields = ['LoaiNghiepVu', 'DiaDiemNopLinh', 'TuyenTiepQuy', 'KhachHang', 'CoSo']
    for f in info_fields:
        if f in df.columns:
            df[f] = df[f].astype(str).str.strip()
    if 'NgayHieuLuc' in df.columns:
        df['NgayHieuLuc'] = pd.to_datetime(df['NgayHieuLuc'], errors='coerce')

    if 'CoSo' in df.columns:
        df['CoSo'] = df['CoSo'].apply(lambda x: "Hub NVC" if "hub" in str(x).lower() and "nvc" in str(x).lower() else str(x).strip())

    if 'LoaiNghiepVu' in df.columns:
        records_to_add = []
        for idx, row in df.iterrows():
            nv = str(row.get('LoaiNghiepVu', '')).strip()
            nv_clean = " ".join(nv.lower().split())
            dc = str(row.get('DiaDiemNopLinh', '')).strip()

            if nv_clean in ["thu tiền ( thu hộ kh(có tk)", "thu tiền (thu hộ khác)", "chi tiền(chi hộ khác)", "chi tiền (chi hộ kh (co tk)"]:
                continue

            if "cơ sở khác" in nv_clean or "co so khac" in nv_clean:
                r_chi = row.copy()
                r_chi['LoaiNghiepVu'] = 'Chi tiền cơ sở khác'
                cs_val = str(r_chi.get('CoSo', '')).strip()
                if cs_val and cs_val.lower() != 'nan':
                    r_chi['CoSo'] = cs_val
                r_chi['Is_Count_Turn'] = 1
                records_to_add.append(r_chi)

                r_thu = row.copy()
                r_thu['LoaiNghiepVu'] = 'Thu tiền cơ sở khác'
                kh_val = str(r_thu.get('KhachHang', '')).strip()
                if kh_val and kh_val.lower() != 'nan':
                    r_thu['CoSo'] = kh_val
                r_thu['Is_Count_Turn'] = 1
                records_to_add.append(r_thu)

            elif "thu tiền" in nv_clean and ("thu hộ" in nv_clean or "thu hộ kh" in nv_clean):
                row['LoaiNghiepVu'] = 'Thu hộ KH tại địa chỉ'
                row['Is_Count_Turn'] = 1
                records_to_add.append(row)
            elif "chi tiền" in nv_clean and ("chi hộ" in nv_clean or "chi hộ kh" in nv_clean):
                row['LoaiNghiepVu'] = 'Chi hộ KH tại địa chỉ'
                row['Is_Count_Turn'] = 1
                records_to_add.append(row)
            elif "tctd nop tien" in nv_clean or "tctd nộp tiền" in nv.lower():
                r_root = row.copy()
                r_root['LoaiNghiepVu'] = 'Thu tiền (TCTD Nộp tiền)'
                r_root['Is_Count_Turn'] = 1
                records_to_add.append(r_root)

                r_child = row.copy()
                r_child['LoaiNghiepVu'] = 'TCTD nộp' if dc == 'Tại trung tâm' else 'Thu quỹ TCTD'
                r_child['Is_Count_Turn'] = 1
                r_child['Is_Child_Tag'] = '_CHILD_CON_'
                records_to_add.append(r_child)
            elif "tctd linh tien" in nv_clean or "tctd lĩnh tiền" in nv.lower():
                r_root = row.copy()
                r_root['LoaiNghiepVu'] = 'Chi tiền (TCTD Lĩnh tiền)'
                r_root['Is_Count_Turn'] = 1
                records_to_add.append(r_root)

                r_child = row.copy()
                r_child['LoaiNghiepVu'] = 'TCTD lĩnh' if dc == 'Tại trung tâm' else 'Tiếp quỹ'
                r_child['Is_Count_Turn'] = 1
                r_child['Is_Child_Tag'] = '_CHILD_CON_'
                records_to_add.append(r_child)
            else:
                row['Is_Count_Turn'] = 1
                records_to_add.append(row)

        df = pd.DataFrame(records_to_add)

    df['LoaiDoiTuong'] = "Toàn bộ"
    return _finalize_file_data(df, is_file2=True)


def _finalize_file_data(df, is_file2=False):
    if df.empty:
        return df
    str_cols = ['NgayHieuLuc', 'LoaiNghiepVu', 'KhachHang', 'CoSo']
    for col in str_cols:
        if col in df.columns:
            df[col] = df[col].astype(str).str.strip()
    if 'NgayHieuLuc' in df.columns:
        df['NgayHieuLuc'] = pd.to_datetime(df['NgayHieuLuc'], errors='coerce')

    if 'KhachHang' in df.columns and not is_file2:
        df['LoaiDoiTuong'] = df['KhachHang'].apply(lambda x: "Chi nhánh" if str(x)[:3] == "000" else "Phòng giao dịch")
    else:
        df['LoaiDoiTuong'] = "Toàn bộ"

    cac_tien_chinh = ['VND', 'USD', 'EUR', 'JPY']
    main_money_cols = {cc: [] for cc in cac_tien_chinh}
    all_numeric_money_cols = []

    for col in df.columns:
        if "_" in col and "IGNORE_COL" not in col and not any(k in col for k in ['NgayHieuLuc', 'LoaiNghiepVu', 'ThuQuy', 'LaiXe', 'TuyenTiepQuy', 'KhachHang', 'CoSo', 'Chuyen_Key', 'LoaiDoiTuong', 'DiaDiemNopLinh', 'Is_Count_Turn', 'Is_Child_Tag']):
            parts = col.split("_")
            if len(parts) >= 2:
                prefix = str(parts[0]).upper().strip()
                suffix = str(parts[-1]).split(".")[0].lower().strip()

                if "thanhtien" not in suffix and suffix.isdigit():
                    all_numeric_money_cols.append(col)
                    matched_cc = next((cc for cc in cac_tien_chinh if cc in prefix), None)
                    if matched_cc:
                        main_money_cols[matched_cc].append(col)

    for cc in cac_tien_chinh:
        m_cols = main_money_cols[cc]
        df[f'To_Sum_{cc}'] = df[m_cols].fillna(0).apply(pd.to_numeric, errors='coerce').fillna(0).sum(axis=1) if m_cols else 0
        t_col = next((c for c in df.columns if f"{cc}_ThanhTien" in c or c.upper() == f"{cc}_THANHTIEN"), None)
        df[f'{cc}_ThanhTien_Raw'] = pd.to_numeric(df.get(t_col, 0), errors='coerce').fillna(0) if t_col else 0

    flat_main_cols = [c for cols in main_money_cols.values() for c in cols]
    khac_cols = [c for c in all_numeric_money_cols if c not in flat_main_cols]
    df['To_Sum_Khac'] = df[khac_cols].fillna(0).apply(pd.to_numeric, errors='coerce').fillna(0).sum(axis=1) if khac_cols else 0

    date_str = df['NgayHieuLuc'].dt.strftime('%Y-%m-%d') if not df['NgayHieuLuc'].isna().all() else ''

    if is_file2:
        is_ho = df['LoaiNghiepVu'].isin(['Thu hộ KH tại địa chỉ', 'Chi hộ KH tại địa chỉ'])
        base_uuid = [str(uuid.uuid4()) for _ in range(len(df))]
        child_tag = df.get('Is_Child_Tag', '').fillna('')
        df['Chuyen_Key'] = np.where(is_ho, date_str + "_" + df['LoaiNghiepVu'] + "_" + df.get('TuyenTiepQuy', ''), base_uuid) + child_tag
    else:
        is_tn = df['LoaiNghiepVu'].isin(['Tiếp quỹ trong ngày', 'Thu gom trong ngày'])
        df['Chuyen_Key'] = np.where(is_tn, date_str + "_" + df.get('TuyenTiepQuy', ''), date_str + "_" + df['LoaiNghiepVu'] + "_" + df.get('ThuQuy', '') + "_" + df.get('LaiXe', ''))
    return df


def aggregate_center_summary(df_period):
    if df_period.empty:
        return pd.DataFrame()
    agg_d = {
        'Tinh_Luot': 'sum', 'Tinh_Phong': 'sum',
        'To_Sum_VND': 'sum', 'VND_ThanhTien_Raw': 'sum',
        'To_Sum_USD': 'sum', 'USD_ThanhTien_Raw': 'sum',
        'To_Sum_EUR': 'sum', 'EUR_ThanhTien_Raw': 'sum',
        'To_Sum_JPY': 'sum', 'JPY_ThanhTien_Raw': 'sum',
        'To_Sum_Khac': 'sum', 'Tinh_KM_Tuyen': 'sum', 'Tinh_KM_Phong': 'sum'
    }

    def process_division(df_grouped):
        for cc in ['VND', 'USD', 'EUR', 'JPY', 'Khac']:
            df_grouped[f'Bo_{cc}'] = (df_grouped[f'To_Sum_{cc}'] / 1000).round(2)
        df_grouped['VND_ThanhTien'] = df_grouped['VND_ThanhTien_Raw']
        df_grouped['USD_ThanhTien'] = df_grouped['USD_ThanhTien_Raw']
        df_grouped['EUR_ThanhTien'] = df_grouped['EUR_ThanhTien_Raw']
        df_grouped['JPY_ThanhTien'] = df_grouped['JPY_ThanhTien_Raw']
        return df_grouped

    thu_filters = ['Thu gom cuối ngày', 'Thu gom trong ngày', 'CN Nộp tiền', 'Thu tiền (CN Nộp tiền)']
    chi_filters = ['Tiếp quỹ đầu ngày', 'Tiếp quỹ trong ngày', 'CN Lĩnh tiền', 'Chi tiền (CN Lĩnh tiền)']
    thu_nb_filters = ['Thu gom cuối ngày', 'Thu gom trong ngày', 'CN Nộp tiền', 'Thu tiền (CN Nộp tiền)', 'Thu tiền cơ sở khác']
    chi_nb_filters = ['Tiếp quỹ đầu ngày', 'Tiếp quỹ trong ngày', 'CN Lĩnh tiền', 'Chi tiền (CN Lĩnh tiền)', 'Chi tiền cơ sở khác']

    coso_list = df_period['CoSo'].dropna().unique()
    list_per_coso = []

    for cs in coso_list:
        df_cs = df_period[df_period['CoSo'] == cs]
        df_cs_nv = df_cs.groupby(['LoaiNghiepVu', 'CoSo', 'LoaiDoiTuong'], as_index=False).agg(agg_d)

        df_cs_thu = df_cs[df_cs['LoaiNghiepVu'].isin(thu_filters)]
        if not df_cs_thu.empty:
            s_thu = df_cs_thu.agg(agg_d).to_dict()
            s_thu['LoaiNghiepVu'] = 'Tổng Thu'
            s_thu['CoSo'] = cs
            s_thu['LoaiDoiTuong'] = 'Toàn bộ'
            df_cs_nv = pd.concat([df_cs_nv, pd.DataFrame([s_thu])], ignore_index=True)

        df_cs_chi = df_cs[df_cs['LoaiNghiepVu'].isin(chi_filters)]
        if not df_cs_chi.empty:
            s_chi = df_cs_chi.agg(agg_d).to_dict()
            s_chi['LoaiNghiepVu'] = 'Tổng Chi'
            s_chi['CoSo'] = cs
            s_chi['LoaiDoiTuong'] = 'Toàn bộ'
            df_cs_nv = pd.concat([df_cs_nv, pd.DataFrame([s_chi])], ignore_index=True)

        df_cs_thunb = df_cs[df_cs['LoaiNghiepVu'].isin(thu_nb_filters)]
        if not df_cs_thunb.empty:
            s_thunb = df_cs_thunb.agg(agg_d).to_dict()
            s_thunb['LoaiNghiepVu'] = 'Tổng thu nội bộ'
            s_thunb['CoSo'] = cs
            s_thunb['LoaiDoiTuong'] = 'Toàn bộ'
            df_cs_nv = pd.concat([df_cs_nv, pd.DataFrame([s_thunb])], ignore_index=True)

        df_cs_chinb = df_cs[df_cs['LoaiNghiepVu'].isin(chi_nb_filters)]
        if not df_cs_chinb.empty:
            s_chinb = df_cs_chinb.agg(agg_d).to_dict()
            s_chinb['LoaiNghiepVu'] = 'Tổng chi nội bộ'
            s_chinb['CoSo'] = cs
            s_chinb['LoaiDoiTuong'] = 'Toàn bộ'
            df_cs_nv = pd.concat([df_cs_nv, pd.DataFrame([s_chinb])], ignore_index=True)

        list_per_coso.append(df_cs_nv)

    df_all_coso = pd.concat(list_per_coso, ignore_index=True) if list_per_coso else pd.DataFrame()
    if not df_all_coso.empty:
        df_all_coso = process_division(df_all_coso)

    center_rows = []
    df_center_thu = df_period[df_period['LoaiNghiepVu'].isin(thu_filters)]
    if not df_center_thu.empty:
        s_cthu = df_center_thu.agg(agg_d).to_dict()
        s_cthu['LoaiNghiepVu'] = 'Tổng Thu'
        s_cthu['CoSo'] = 'Toàn trung tâm'
        s_cthu['LoaiDoiTuong'] = 'Toàn bộ'
        center_rows.append(s_cthu)

    df_center_chi = df_period[df_period['LoaiNghiepVu'].isin(chi_filters)]
    if not df_center_chi.empty:
        s_cchi = df_center_chi.agg(agg_d).to_dict()
        s_cchi['LoaiNghiepVu'] = 'Tổng Chi'
        s_cchi['CoSo'] = 'Toàn trung tâm'
        s_cchi['LoaiDoiTuong'] = 'Toàn bộ'
        center_rows.append(s_cchi)

    df_center_thunb = df_period[df_period['LoaiNghiepVu'].isin(thu_nb_filters)]
    if not df_center_thunb.empty:
        s_cthunb = df_center_thunb.agg(agg_d).to_dict()
        s_cthunb['LoaiNghiepVu'] = 'Tổng thu nội bộ'
        s_cthunb['CoSo'] = 'Toàn trung tâm'
        s_cthunb['LoaiDoiTuong'] = 'Toàn bộ'
        center_rows.append(s_cthunb)

    df_center_chinb = df_period[df_period['LoaiNghiepVu'].isin(chi_nb_filters)]
    if not df_center_chinb.empty:
        s_cchinb = df_center_chinb.agg(agg_d).to_dict()
        s_cchinb['LoaiNghiepVu'] = 'Tổng chi nội bộ'
        s_cchinb['CoSo'] = 'Toàn trung tâm'
        s_cchinb['LoaiDoiTuong'] = 'Toàn bộ'
        center_rows.append(s_cchinb)

    df_center_final = pd.DataFrame(center_rows) if center_rows else pd.DataFrame(columns=['LoaiNghiepVu', 'CoSo', 'LoaiDoiTuong'])
    if not df_center_final.empty:
        df_center_final = process_division(df_center_final)

    return pd.concat([df_all_coso, df_center_final], ignore_index=True)


def aggregate_period(df_all, start_date, end_date, df_param_km):
    df_all['Clean_Date'] = pd.to_datetime(df_all['NgayHieuLuc']).dt.normalize()
    s_date = pd.to_datetime(start_date).normalize()
    e_date = pd.to_datetime(end_date).normalize()

    df_period = df_all[(df_all['Clean_Date'] >= s_date) & (df_all['Clean_Date'] <= e_date)].copy()
    if df_period.empty:
        return pd.DataFrame(columns=['LoaiNghiepVu', 'CoSo', 'LoaiDoiTuong'])

    df_param = df_param_km.copy()
    df_param.columns = [no_accent_vietnamese(c) for c in df_param.columns]
    p_cols = {c: 'KhachHang' for c in df_param.columns if c in ['khachhang', 'tenkhachhang']}
    p_cols.update({c: 'KM_PGD' for c in df_param.columns if 'kmpgd' in c})
    p_cols.update({c: 'KM_Tuyen' for c in df_param.columns if 'kmtuyen' in c})
    df_param = df_param.rename(columns=p_cols)[['KhachHang', 'KM_PGD', 'KM_Tuyen']].drop_duplicates(subset=['KhachHang']).copy()

    df_param['Join_Key'] = df_param['KhachHang'].astype(str).apply(no_accent_vietnamese)
    df_period['Join_Key'] = df_period['KhachHang'].astype(str).apply(no_accent_vietnamese)

    df_period = pd.merge(df_period, df_param, on='Join_Key', how='left')
    df_period['KM_PGD'] = pd.to_numeric(df_period['KM_PGD'], errors='coerce').fillna(0)
    df_period['KM_Tuyen'] = pd.to_numeric(df_period['KM_Tuyen'], errors='coerce').fillna(0)

    df_period['Is_First'] = ~df_period['Chuyen_Key'].duplicated()
    df_period['Tinh_Luot'] = np.where((df_period['Is_First']) & (df_period.get('Is_Count_Turn', 1) == 1), 1, 0)

    df_period['Tinh_KM_Tuyen'] = np.where((df_period['Is_First']) & (df_period['LoaiNghiepVu'].isin(['Tiếp quỹ đầu ngày', 'Thu gom cuối ngày', 'Thu hộ KH tại địa chỉ', 'Chi hộ KH tại địa chỉ'])), df_period['KM_Tuyen'], 0)
    df_period['Tinh_KM_Phong'] = df_period['KM_PGD']
    df_period['Tinh_Phong'] = 1

    agg_d = {'Tinh_Luot': 'sum', 'Tinh_Phong': 'sum', 'To_Sum_VND': 'sum', 'VND_ThanhTien_Raw': 'sum', 'To_Sum_USD': 'sum', 'USD_ThanhTien_Raw': 'sum', 'To_Sum_EUR': 'sum', 'EUR_ThanhTien_Raw': 'sum', 'To_Sum_JPY': 'sum', 'JPY_ThanhTien_Raw': 'sum', 'To_Sum_Khac': 'sum', 'Tinh_KM_Tuyen': 'sum', 'Tinh_KM_Phong': 'sum'}

    def process_division(df_grouped):
        for cc in ['VND', 'USD', 'EUR', 'JPY', 'Khac']:
            df_grouped[f'Bo_{cc}'] = (df_grouped[f'To_Sum_{cc}'] / 1000).round(2)
        df_grouped['VND_ThanhTien'] = df_grouped['VND_ThanhTien_Raw']
        df_grouped['USD_ThanhTien'] = df_grouped['USD_ThanhTien_Raw']
        df_grouped['EUR_ThanhTien'] = df_grouped['EUR_ThanhTien_Raw']
        df_grouped['JPY_ThanhTien'] = df_grouped['JPY_ThanhTien_Raw']
        return df_grouped

    sd = df_period.groupby(['LoaiNghiepVu', 'CoSo', 'LoaiDoiTuong'], as_index=False).agg(agg_d)
    sd = process_division(sd)

    file1_nv = ['Tiếp quỹ đầu ngày', 'Thu gom cuối ngày', 'Tiếp quỹ trong ngày', 'Thu gom trong ngày']
    df_f1_records = df_period[df_period['LoaiNghiepVu'].isin(file1_nv)].copy()
    if not df_f1_records.empty:
        st = df_f1_records.groupby(['LoaiNghiepVu', 'CoSo'], as_index=False).agg(agg_d)
        st['LoaiDoiTuong'] = "Toàn bộ"
        st = process_division(st)
        sd = pd.concat([sd, st], ignore_index=True).drop_duplicates(subset=['LoaiNghiepVu', 'CoSo', 'LoaiDoiTuong'])

    df_center = aggregate_center_summary(df_period)
    final_combined = pd.concat([sd, df_center], ignore_index=True)
    return final_combined.drop_duplicates(subset=['LoaiNghiepVu', 'CoSo', 'LoaiDoiTuong'])


def format_summary_dataframe(df_prev, df_curr, all_nghiep_vu, all_coso):
    rows = []
    file1_nv = ['Tiếp quỹ đầu ngày', 'Thu gom cuối ngày', 'Tiếp quỹ trong ngày', 'Thu gom trong ngày']

    desired_nv_order = [
        'Tiếp quỹ đầu ngày', 'Tiếp quỹ trong ngày', 'Thu gom trong ngày', 'Thu gom cuối ngày',
        'Thu hộ KH tại địa chỉ', 'Chi hộ KH tại địa chỉ', 'Thu khách hàng khác', 'Chi khách hàng khác',
        'Thu tiền (TCTD Nộp tiền)', 'Thu quỹ TCTD', 'TCTD nộp', 'Chi tiền (TCTD Lĩnh tiền)', 'Tiếp quỹ', 'TCTD lĩnh',
        'Chi nhánh nộp tiền', 'Chi nhánh lĩnh', 'Chi tiền (chi nhánh lĩnh tiền)',
        'Thu tiền cơ sở khác', 'Chi tiền cơ sở khác',
        'Tổng thu nội bộ', 'Tổng chi nội bộ'
    ]

    combined_nv = [nv for nv in desired_nv_order if nv in all_nghiep_vu]
    for nv in all_nghiep_vu:
        if nv not in combined_nv and nv not in ['Tổng Thu', 'Tổng Chi', 'Tổng thu nội bộ', 'Tổng chi nội bộ']:
            combined_nv.append(nv)

    for nv in combined_nv:
        for cs in all_coso:
            if cs == "Toàn trung tâm":
                continue
            if nv in file1_nv:
                for dt in ['Toàn bộ', 'Chi nhánh', 'Phòng giao dịch']:
                    rows.append({'LoaiNghiepVu': nv, 'CoSo': cs, 'LoaiDoiTuong': dt})
            else:
                rows.append({'LoaiNghiepVu': nv, 'CoSo': cs, 'LoaiDoiTuong': 'Toàn bộ'})

    for cs in all_coso:
        if cs != "Toàn trung tâm":
            for tong_nv in ['Tổng Thu', 'Tổng Chi', 'Tổng thu nội bộ', 'Tổng chi nội bộ']:
                rows.append({'LoaiNghiepVu': tong_nv, 'CoSo': cs, 'LoaiDoiTuong': 'Toàn bộ'})

    for tong_nv in ['Tổng Thu', 'Tổng Chi', 'Tổng thu nội bộ', 'Tổng chi nội bộ']:
        rows.append({'LoaiNghiepVu': tong_nv, 'CoSo': 'Toàn trung tâm', 'LoaiDoiTuong': 'Toàn bộ'})

    key_cols = ['LoaiNghiepVu', 'CoSo', 'LoaiDoiTuong']
    metrics = [
        'Tinh_Luot', 'Tinh_Phong', 'Bo_VND', 'VND_ThanhTien',
        'Bo_USD', 'USD_ThanhTien', 'Bo_EUR', 'EUR_ThanhTien',
        'Bo_JPY', 'JPY_ThanhTien', 'Bo_Khac', 'Tinh_KM_Tuyen', 'Tinh_KM_Phong'
    ]

    base_df = pd.DataFrame(rows).drop_duplicates(subset=key_cols)
    for k in key_cols:
        base_df[k] = base_df[k].astype(str).str.strip()

    def _chuan_hoa_ky(df_ky, hau_to):
        cols_out = {m: f"{m}{hau_to}" for m in metrics}
        if df_ky is None or df_ky.empty or not set(key_cols).issubset(df_ky.columns):
            empty_res = base_df[key_cols].copy()
            for new_c in cols_out.values():
                empty_res[new_c] = 0.0
            return empty_res

        tmp = df_ky.copy()
        for k in key_cols:
            tmp[k] = tmp[k].astype(str).str.strip()
        tmp = tmp.drop_duplicates(subset=key_cols)

        merged = pd.merge(base_df[key_cols], tmp, on=key_cols, how='left')
        res = merged[key_cols].copy()
        for m, new_c in cols_out.items():
            if m in merged.columns:
                res[new_c] = pd.to_numeric(merged[m], errors='coerce').fillna(0.0)
            else:
                res[new_c] = 0.0
        return res

    prev_part = _chuan_hoa_ky(df_prev, '_Kỳ Trước')
    curr_part = _chuan_hoa_ky(df_curr, '_Kỳ Báo Cáo')

    f_df = pd.merge(base_df, prev_part, on=key_cols, how='left')
    f_df = pd.merge(f_df, curr_part, on=key_cols, how='left')

    final_cols = key_cols.copy()
    for m in metrics:
        final_cols.extend([f"{m}_Kỳ Trước", f"{m}_Kỳ Báo Cáo"])
    f_df = f_df.reindex(columns=final_cols, fill_value=0.0)

    check_cols = [c for c in f_df.columns if c not in key_cols]
    f_df = f_df[(f_df[check_cols] != 0).any(axis=1)].copy()
    return f_df


def write_to_template(final_table, template_path, output_path, start_prev=None, end_prev=None, start_curr=None, end_curr=None):
    wb = None
    if os.path.exists(template_path):
        try:
            wb = load_workbook(template_path)
            ws = wb.active
        except Exception:
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.title = "BaoCao_TongHop"
    else:
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "BaoCao_TongHop"

    center_align = Alignment(horizontal='center', vertical='center', wrap_text=True)
    left_align = Alignment(horizontal='left', vertical='center')
    right_align = Alignment(horizontal='right', vertical='center')

    if start_prev and end_prev and start_curr and end_curr:
        ws.insert_rows(1, amount=4)

        ws['A1'] = "HỆ THỐNG TRUNG TÂM TIẾP QUỸ & NHNN - BÁO CÁO TỔNG HỢP HOẠT ĐỘNG"
        ws['A1'].font = Font(bold=True, size=13, color="1F4E78")
        ws['A1'].alignment = center_align

        ws['A2'] = f"• Kỳ trước: Từ ngày {start_prev.strftime('%d/%m/%Y')} đến {end_prev.strftime('%d/%m/%Y')}"
        ws['A2'].font = Font(italic=True, size=11, color="555555")
        ws['A2'].alignment = center_align

        ws['A3'] = f"• Kỳ báo cáo: Từ ngày {start_curr.strftime('%d/%m/%Y')} đến {end_curr.strftime('%d/%m/%Y')}"
        ws['A3'].font = Font(bold=True, size=11, color="1F4E78")
        ws['A3'].alignment = center_align

    data_rows = final_table.to_dict(orient='records')

    try:
        start_row = 6 if (start_prev and end_prev) else 4

        if not os.path.exists(template_path) or ws.max_row <= start_row:
            with pd.ExcelWriter(output_path, engine='openpyxl') as writer:
                final_table.to_excel(writer, index=False, startrow=start_row - 1)
            wb = load_workbook(output_path)
            ws = wb.active
            if start_prev and end_prev:
                ws['A1'] = "HỆ THỐNG TRUNG TÂM TIẾP QUỸ & NHNN - BÁO CÁO TỔNG HỢP HOẠT ĐỘNG"
                ws['A1'].alignment = center_align
                ws['A2'] = f"• Kỳ trước: Từ ngày {start_prev.strftime('%d/%m/%Y')} đến {end_prev.strftime('%d/%m/%Y')}"
                ws['A2'].alignment = center_align
                ws['A3'] = f"• Kỳ báo cáo: Từ ngày {start_curr.strftime('%d/%m/%Y')} đến {end_curr.strftime('%d/%m/%Y')}"
                ws['A3'].alignment = center_align
        else:
            for r in range(start_row, ws.max_row + 1):
                cell_val_1 = ws.cell(row=r, column=1).value
                cell_val_2 = ws.cell(row=r, column=2).value
                cell_val_3 = ws.cell(row=r, column=3).value

                if not cell_val_1:
                    continue

                nv = str(cell_val_1).strip()
                cs = str(cell_val_2).strip() if cell_val_2 else ""
                dt = str(cell_val_3).strip() if cell_val_3 else ""

                m = next((d for d in data_rows if str(d.get('LoaiNghiepVu', '')).strip() == nv and str(d.get('CoSo', '')).strip() == cs and str(d.get('LoaiDoiTuong', '')).strip() == dt), None)
                if m:
                    v_keys = [k for k in m.keys() if k not in ['LoaiNghiepVu', 'CoSo', 'LoaiDoiTuong']]
                    for idx, k in enumerate(v_keys):
                        target_col = 4 + idx
                        ws.cell(row=r, column=target_col).value = m[k]

        header_row_idx = start_row - 1

        for col_idx in range(1, ws.max_column + 1):
            col_letter = get_column_letter(col_idx)
            max_len = 0

            for row_idx in range(header_row_idx, ws.max_row + 1):
                cell = ws.cell(row=row_idx, column=col_idx)
                val = cell.value

                if row_idx == header_row_idx:
                    cell.alignment = center_align
                    cell.font = Font(bold=True, size=10, color="FFFFFF")
                    cell.fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
                else:
                    if col_idx <= 3:
                        cell.alignment = left_align
                    else:
                        cell.alignment = right_align
                        if isinstance(val, (int, float)) and pd.notnull(val):
                            cell.number_format = '#,##0'
                            cell.value = round(float(val))

                val_str = str(val or '')
                if len(val_str) > max_len:
                    max_len = len(val_str)

            ws.column_dimensions[col_letter].width = max(max_len + 4, 14)

    except Exception as e:
        print(f"⚠️ Cảnh báo định dạng Excel: {e}")

    wb.save(output_path)
    wb.close()


# ==============================================================================
# 2. ĐỘNG CƠ PHÂN TÍCH THÔNG MINH, SO SÁNH ĐƠN VỊ, THU - CHI & XUẤT WORD AI
# ==============================================================================

def _calc_pct_change(curr_val, prev_val):
    curr_v = float(curr_val or 0.0)
    prev_v = float(prev_val or 0.0)
    if abs(prev_v) < 1e-9:
        return None if abs(curr_v) < 1e-9 else 100.0
    return (curr_v - prev_v) / abs(prev_v) * 100.0


def _fmt_num(val, decimals=0):
    if val is None or (isinstance(val, float) and np.isnan(val)):
        return "-"
    if decimals == 0:
        return f"{val:,.0f}"
    return f"{val:,.{decimals}f}"


def _fmt_pct(val):
    if val is None or (isinstance(val, float) and np.isnan(val)):
        return "Mới phát sinh"
    sign = "+" if val > 0 else ""
    return f"{sign}{val:,.1f}%"


def analyze_smart_report_data(final_table: pd.DataFrame) -> dict:
    """
    Phân tích biến động các chỉ số từng cơ sở, so sánh chéo giữa các cơ sở,
    đánh giá cân đối Thu - Chi và chấm điểm thông minh.
    """
    if final_table is None or final_table.empty:
        return {
            "df_don_vi": pd.DataFrame(),
            "df_thu_chi": pd.DataFrame(),
            "df_bien_dong_nv": pd.DataFrame(),
            "center_metrics": {},
        }

    df = final_table.copy()
    for col in df.columns:
        if col not in ["LoaiNghiepVu", "CoSo", "LoaiDoiTuong"]:
            df[col] = pd.to_numeric(df[col], errors="coerce").fillna(0.0)

    df_dv_base = df[
        (df["CoSo"] != "Toàn trung tâm")
        & (~df["LoaiNghiepVu"].isin(["Tổng Thu", "Tổng Chi", "Tổng thu nội bộ", "Tổng chi nội bộ"]))
        & (df["LoaiDoiTuong"] == "Toàn bộ")
    ].copy()

    if df_dv_base.empty:
        df_dv_base = df[
            (df["CoSo"] != "Toàn trung tâm")
            & (~df["LoaiNghiepVu"].isin(["Tổng Thu", "Tổng Chi", "Tổng thu nội bộ", "Tổng chi nội bộ"]))
        ].copy()

    agg_cols = [
        "Tinh_Luot_Kỳ Trước", "Tinh_Luot_Kỳ Báo Cáo",
        "Tinh_Phong_Kỳ Trước", "Tinh_Phong_Kỳ Báo Cáo",
        "VND_ThanhTien_Kỳ Trước", "VND_ThanhTien_Kỳ Báo Cáo",
        "USD_ThanhTien_Kỳ Trước", "USD_ThanhTien_Kỳ Báo Cáo",
        "Bo_VND_Kỳ Trước", "Bo_VND_Kỳ Báo Cáo",
        "Tinh_KM_Tuyen_Kỳ Trước", "Tinh_KM_Tuyen_Kỳ Báo Cáo",
    ]
    existing_agg = {c: "sum" for c in agg_cols if c in df_dv_base.columns}
    df_don_vi = df_dv_base.groupby("CoSo", as_index=False).agg(existing_agg)

    df_tc_raw = df[df["LoaiNghiepVu"].isin(["Tổng Thu", "Tổng Chi", "Tổng thu nội bộ", "Tổng chi nội bộ"])].copy()
    all_coso_tc = [c for c in df["CoSo"].unique() if str(c).strip() != ""]

    tc_rows = []
    for cs in all_coso_tc:
        sub = df_tc_raw[df_tc_raw["CoSo"] == cs]

        def _get_val(nv_name, col_name):
            r = sub[sub["LoaiNghiepVu"] == nv_name]
            return float(r[col_name].sum()) if (not r.empty and col_name in r.columns) else 0.0

        thu_prev = _get_val("Tổng Thu", "VND_ThanhTien_Kỳ Trước")
        thu_curr = _get_val("Tổng Thu", "VND_ThanhTien_Kỳ Báo Cáo")
        chi_prev = _get_val("Tổng Chi", "VND_ThanhTien_Kỳ Trước")
        chi_curr = _get_val("Tổng Chi", "VND_ThanhTien_Kỳ Báo Cáo")

        thu_nb_curr = _get_val("Tổng thu nội bộ", "VND_ThanhTien_Kỳ Báo Cáo")
        chi_nb_curr = _get_val("Tổng chi nội bộ", "VND_ThanhTien_Kỳ Báo Cáo")

        net_prev = thu_prev - chi_prev
        net_curr = thu_curr - chi_curr
        ratio_tc = (thu_curr / chi_curr) if chi_curr > 0 else np.nan

        if thu_curr == 0 and chi_curr == 0:
            trang_thai_tc = "Không phát sinh"
        elif net_curr > 0:
            trang_thai_tc = "Thu ròng (Thặng dư tiền mặt)"
        elif net_curr < 0:
            trang_thai_tc = "Chi ròng (Nhu cầu tiếp quỹ lớn)"
        else:
            trang_thai_tc = "Cân bằng Thu - Chi"

        tc_rows.append({
            "CoSo": cs,
            "Thu_KyTruoc": thu_prev,
            "Thu_KyBaoCao": thu_curr,
            "BienDong_Thu_Pct": _calc_pct_change(thu_curr, thu_prev),
            "Chi_KyTruoc": chi_prev,
            "Chi_KyBaoCao": chi_curr,
            "BienDong_Chi_Pct": _calc_pct_change(chi_curr, chi_prev),
            "ChenhLech_ThuChi_KyTruoc": net_prev,
            "ChenhLech_ThuChi_KyBaoCao": net_curr,
            "TyLe_Thu_Chi": ratio_tc,
            "Thu_NoiBo_KyBaoCao": thu_nb_curr,
            "Chi_NoiBo_KyBaoCao": chi_nb_curr,
            "TrangThai_ThuChi": trang_thai_tc,
        })

    df_thu_chi = pd.DataFrame(tc_rows)

    mask_unit = df_thu_chi["CoSo"] != "Toàn trung tâm"
    tong_thu_units = df_thu_chi.loc[mask_unit, "Thu_KyBaoCao"].sum()
    tong_chi_units = df_thu_chi.loc[mask_unit, "Chi_KyBaoCao"].sum()

    df_thu_chi["TyTrong_Thu_Pct"] = np.where(
        mask_unit & (tong_thu_units > 0),
        df_thu_chi["Thu_KyBaoCao"] / tong_thu_units * 100.0,
        np.where(~mask_unit, 100.0, 0.0),
    )
    df_thu_chi["TyTrong_Chi_Pct"] = np.where(
        mask_unit & (tong_chi_units > 0),
        df_thu_chi["Chi_KyBaoCao"] / tong_chi_units * 100.0,
        np.where(~mask_unit, 100.0, 0.0),
    )

    df_unit_eval = pd.merge(
        df_don_vi,
        df_thu_chi[df_thu_chi["CoSo"] != "Toàn trung tâm"],
        on="CoSo",
        how="outer",
    ).fillna(0.0)

    if not df_unit_eval.empty:
        df_unit_eval["BienDong_Luot_Pct"] = df_unit_eval.apply(
            lambda r: _calc_pct_change(r.get("Tinh_Luot_Kỳ Báo Cáo", 0), r.get("Tinh_Luot_Kỳ Trước", 0)), axis=1
        )
        df_unit_eval["BienDong_VND_Pct"] = df_unit_eval.apply(
            lambda r: _calc_pct_change(r.get("VND_ThanhTien_Kỳ Báo Cáo", 0), r.get("VND_ThanhTien_Kỳ Trước", 0)), axis=1
        )
        df_unit_eval["BienDong_KM_Pct"] = df_unit_eval.apply(
            lambda r: _calc_pct_change(r.get("Tinh_KM_Tuyen_Kỳ Báo Cáo", 0), r.get("Tinh_KM_Tuyen_Kỳ Trước", 0)), axis=1
        )

        df_unit_eval["DoanhSo_MoiChuyen_Ty"] = np.where(
            df_unit_eval["Tinh_Luot_Kỳ Báo Cáo"] > 0,
            (df_unit_eval["VND_ThanhTien_Kỳ Báo Cáo"] / df_unit_eval["Tinh_Luot_Kỳ Báo Cáo"]) / 1e9,
            0.0,
        )
        df_unit_eval["Diem_MoiChuyen"] = np.where(
            df_unit_eval["Tinh_Luot_Kỳ Báo Cáo"] > 0,
            df_unit_eval["Tinh_Phong_Kỳ Báo Cáo"] / df_unit_eval["Tinh_Luot_Kỳ Báo Cáo"],
            0.0,
        )

        max_vnd = max(df_unit_eval["VND_ThanhTien_Kỳ Báo Cáo"].max(), 1.0)
        max_ds_chuyen = max(df_unit_eval["DoanhSo_MoiChuyen_Ty"].max(), 1.0)
        max_diem_chuyen = max(df_unit_eval["Diem_MoiChuyen"].max(), 1.0)
        max_abs_net = max(df_unit_eval["ChenhLech_ThuChi_KyBaoCao"].abs().max(), 1.0)

        s_quymo = 35.0 * (df_unit_eval["VND_ThanhTien_Kỳ Báo Cáo"] / max_vnd)
        s_thuchi = (17.5 + 17.5 * (df_unit_eval["ChenhLech_ThuChi_KyBaoCao"] / max_abs_net)).clip(0.0, 35.0)
        s_hieusuat = (
            15.0 * (df_unit_eval["DoanhSo_MoiChuyen_Ty"] / max_ds_chuyen)
            + 15.0 * (df_unit_eval["Diem_MoiChuyen"] / max_diem_chuyen)
        )

        df_unit_eval["Diem_ThongMinh"] = (s_quymo + s_thuchi + s_hieusuat).round(1)
        df_unit_eval = df_unit_eval.sort_values("Diem_ThongMinh", ascending=False).reset_index(drop=True)
        df_unit_eval["XepHang"] = df_unit_eval.index + 1

        def _nhan_xet_ngan(r):
            notes = []
            bd_chi = r.get("BienDong_Chi_Pct")
            bd_thu = r.get("BienDong_Thu_Pct")
            if bd_chi is not None and not np.isnan(bd_chi) and bd_chi > 20:
                notes.append(f"Chi tăng mạnh ({bd_chi:+.1f}%)")
            if bd_thu is not None and not np.isnan(bd_thu) and bd_thu > 20:
                notes.append(f"Thu tăng tốt ({bd_thu:+.1f}%)")
            if r["ChenhLech_ThuChi_KyBaoCao"] < 0:
                notes.append("Chi vượt Thu (cần cân đối nguồn tiếp quỹ)")
            elif r["ChenhLech_ThuChi_KyBaoCao"] > 0:
                notes.append("Thu vượt Chi (nguồn tiền mặt dồi dào)")
            return "; ".join(notes) if notes else "Vận hành ổn định"

        df_unit_eval["NhanXet_TuDong"] = df_unit_eval.apply(_nhan_xet_ngan, axis=1)

    df_nv = df[
        (df["CoSo"] != "Toàn trung tâm")
        & (~df["LoaiNghiepVu"].isin(["Tổng Thu", "Tổng Chi", "Tổng thu nội bộ", "Tổng chi nội bộ"]))
        & (df["LoaiDoiTuong"] == "Toàn bộ")
    ].copy()
    if df_nv.empty:
        df_nv = df[~df["LoaiNghiepVu"].isin(["Tổng Thu", "Tổng Chi", "Tổng thu nội bộ", "Tổng chi nội bộ"])].copy()

    df_bien_dong_nv = df_nv.groupby("LoaiNghiepVu", as_index=False).agg({
        "Tinh_Luot_Kỳ Trước": "sum",
        "Tinh_Luot_Kỳ Báo Cáo": "sum",
        "VND_ThanhTien_Kỳ Trước": "sum",
        "VND_ThanhTien_Kỳ Báo Cáo": "sum",
    })
    df_bien_dong_nv["BienDong_Luot_Pct"] = df_bien_dong_nv.apply(
        lambda r: _calc_pct_change(r["Tinh_Luot_Kỳ Báo Cáo"], r["Tinh_Luot_Kỳ Trước"]), axis=1
    )
    df_bien_dong_nv["BienDong_VND_Pct"] = df_bien_dong_nv.apply(
        lambda r: _calc_pct_change(r["VND_ThanhTien_Kỳ Báo Cáo"], r["VND_ThanhTien_Kỳ Trước"]), axis=1
    )
    df_bien_dong_nv = df_bien_dong_nv.sort_values("VND_ThanhTien_Kỳ Báo Cáo", ascending=False).reset_index(drop=True)

    center_row = df_thu_chi[df_thu_chi["CoSo"] == "Toàn trung tâm"]
    center_metrics = center_row.iloc[0].to_dict() if not center_row.empty else {}

    return {
        "df_don_vi": df_unit_eval,
        "df_thu_chi": df_thu_chi,
        "df_bien_dong_nv": df_bien_dong_nv,
        "center_metrics": center_metrics,
    }


def _generate_rule_based_narrative(analysis: dict, start_prev, end_prev, start_curr, end_curr) -> dict:
    df_u = analysis["df_don_vi"]
    cm = analysis["center_metrics"]

    thu_curr = cm.get("Thu_KyBaoCao", 0.0)
    chi_curr = cm.get("Chi_KyBaoCao", 0.0)
    net_curr = cm.get("ChenhLech_ThuChi_KyBaoCao", 0.0)
    bd_thu = _fmt_pct(cm.get("BienDong_Thu_Pct"))
    bd_chi = _fmt_pct(cm.get("BienDong_Chi_Pct"))

    tong_quan = (
        f"Trong kỳ báo cáo từ {start_curr.strftime('%d/%m/%Y')} đến {end_curr.strftime('%d/%m/%Y')} "
        f"(so với kỳ trước {start_prev.strftime('%d/%m/%Y')} - {end_prev.strftime('%d/%m/%Y')}), "
        f"tổng doanh số Thu tiền mặt toàn Trung tâm đạt {_fmt_num(thu_curr)} VND ({bd_thu}), "
        f"tổng doanh số Chi tiền mặt đạt {_fmt_num(chi_curr)} VND ({bd_chi}). "
        f"Chênh lệch Thu - Chi ròng toàn hệ thống ở mức {_fmt_num(net_curr)} VND "
        f"({cm.get('TrangThai_ThuChi', 'Cân bằng')})."
    )

    danh_gia_don_vi = []
    if not df_u.empty:
        top1 = df_u.iloc[0]
        danh_gia_don_vi.append(
            f"• Đơn vị dẫn đầu hiệu suất tổng hợp: {top1['CoSo']} (Điểm đánh giá: {top1['Diem_ThongMinh']}/100, "
            f"xếp hạng #1), chiếm {top1['TyTrong_Thu_Pct']:.1f}% tỷ trọng Thu và {top1['TyTrong_Chi_Pct']:.1f}% tỷ trọng Chi toàn Trung tâm, "
            f"hiệu suất bình quân đạt {top1['DoanhSo_MoiChuyen_Ty']:.2f} tỷ VND/chuyến."
        )
        for _, r in df_u.iterrows():
            danh_gia_don_vi.append(
                f"• {r['CoSo']} (Hạng #{int(r['XepHang'])} - {r['Diem_ThongMinh']}đ): "
                f"Thu {_fmt_num(r['Thu_KyBaoCao'])} VND ({_fmt_pct(r['BienDong_Thu_Pct'])}), "
                f"Chi {_fmt_num(r['Chi_KyBaoCao'])} VND ({_fmt_pct(r['BienDong_Chi_Pct'])}), "
                f"Chênh lệch ròng {_fmt_num(r['ChenhLech_ThuChi_KyBaoCao'])} VND — {r['NhanXet_TuDong']}."
            )

    thu_chi_text = (
        "Cơ cấu dòng tiền giữa các cơ sở cho thấy sự phân hóa rõ rệt giữa nhóm cơ sở thặng dư thu gom "
        "và nhóm cơ sở có áp lực chi tiếp quỹ cao. Các cơ sở có chênh lệch Thu - Chi âm sâu cần được ưu tiên "
        "điều hòa tiền mặt nội bộ từ các cơ sở đang thặng dư trước khi cân đối nộp/lĩnh với NHNN."
    )

    de_xuat = [
        "1. Điều hòa tồn quỹ nội bộ: Chủ động điều chuyển tiền mặt từ các cơ sở có trạng thái Thu ròng sang các cơ sở Chi ròng để giảm tần suất giao dịch với NHNN.",
        "2. Tối ưu dây tuyến tiếp quỹ: Rà soát các cơ sở có số lượt chuyến tăng nhanh nhưng doanh số/chuyến thấp để ghép tuyến thu gom/tiếp quỹ trong ngày.",
        "3. Kiểm soát biến động đột biến: Theo dõi sát các cơ sở có tỷ lệ tăng Chi hoặc giảm Thu vượt ngưỡng 20% so với kỳ trước để dự báo hạn mức tồn quỹ kịp thời.",
    ]

    return {
        "tong_quan": tong_quan,
        "danh_gia_don_vi": "\n".join(danh_gia_don_vi),
        "phan_tich_thu_chi": thu_chi_text,
        "de_xuat_dieu_hanh": "\n".join(de_xuat),
        "nguon_phan_tich": "Hệ thống đánh giá định lượng thông minh (Rule-based Engine)",
    }


def generate_ai_executive_insights(analysis: dict, start_prev, end_prev, start_curr, end_curr, api_key: str = "") -> dict:
    fallback = _generate_rule_based_narrative(analysis, start_prev, end_prev, start_curr, end_curr)

    resolved_key = str(api_key or os.environ.get("GEMINI_API_KEY", "")).strip()
    if not resolved_key:
        try:
            import streamlit as st
            resolved_key = str(st.secrets.get("GEMINI_API_KEY", "")).strip()
        except Exception:
            pass

    if not resolved_key:
        return fallback

    try:
        from google import genai

        df_u = analysis["df_don_vi"]
        df_nv = analysis["df_bien_dong_nv"]
        cm = analysis["center_metrics"]

        payload_summary = {
            "ky_truoc": f"{start_prev.strftime('%d/%m/%Y')} - {end_prev.strftime('%d/%m/%Y')}",
            "ky_bao_cao": f"{start_curr.strftime('%d/%m/%Y')} - {end_curr.strftime('%d/%m/%Y')}",
            "toan_trung_tam": {
                "tong_thu_vnd": round(cm.get("Thu_KyBaoCao", 0.0)),
                "bien_dong_thu_pct": round(cm.get("BienDong_Thu_Pct") or 0.0, 2),
                "tong_chi_vnd": round(cm.get("Chi_KyBaoCao", 0.0)),
                "bien_dong_chi_pct": round(cm.get("BienDong_Chi_Pct") or 0.0, 2),
                "chenh_lech_thu_chi_vnd": round(cm.get("ChenhLech_ThuChi_KyBaoCao", 0.0)),
            },
            "chi_tiet_tung_co_so": df_u[
                [
                    "CoSo", "XepHang", "Diem_ThongMinh",
                    "Tinh_Luot_Kỳ Trước", "Tinh_Luot_Kỳ Báo Cáo", "BienDong_Luot_Pct",
                    "Thu_KyBaoCao", "BienDong_Thu_Pct", "TyTrong_Thu_Pct",
                    "Chi_KyBaoCao", "BienDong_Chi_Pct", "TyTrong_Chi_Pct",
                    "ChenhLech_ThuChi_KyBaoCao", "DoanhSo_MoiChuyen_Ty", "TrangThai_ThuChi"
                ]
            ].round(2).to_dict(orient="records") if not df_u.empty else [],
            "top_nghiep_vu": df_nv.head(8).round(2).to_dict(orient="records") if not df_nv.empty else [],
        }

        prompt = f"""
Bạn là Chuyên gia Phân tích Quản trị Trung tâm Quản lý & Dịch vụ Kho quỹ ngân hàng.
Dựa trên dữ liệu tổng hợp dưới đây (JSON), hãy viết nhận xét điều hành súc tích, sắc bén, dùng số liệu thực tế bằng tiếng Việt chuẩn văn phong báo cáo ngân hàng.

Dữ liệu:
{json.dumps(payload_summary, ensure_ascii=False)}

Yêu cầu trả về đúng định dạng JSON với 4 khóa sau (không bọc markdown ```json):
{{
  "tong_quan": "Đoạn tổng quan biến động toàn Trung tâm giữa 2 kỳ (3-4 câu, nêu rõ con số Thu, Chi, chênh lệch ròng và % tăng/giảm).",
  "danh_gia_don_vi": "Đánh giá so sánh chéo giữa các cơ sở (nêu rõ cơ sở dẫn đầu, cơ sở biến động mạnh nhất, hiệu suất chuyến xe; trình bày dạng gạch đầu dòng •).",
  "phan_tich_thu_chi": "Phân tích chuyên sâu cán cân Thu - Chi của từng cơ sở, chỉ ra đơn vị thặng dư tiền mặt và đơn vị thâm hụt/áp lực chi tiếp quỹ cao.",
  "de_xuat_dieu_hanh": "3 kiến nghị điều hành cụ thể về điều hòa tồn quỹ nội bộ, tối ưu tuyến tiếp quỹ và kiểm soát rủi ro (đánh số 1, 2, 3)."
}}
"""
        client = genai.Client(api_key=resolved_key)
        response = client.models.generate_content(
            model="gemini-2.5-flash",
            contents=prompt,
        )
        raw_text = str(response.text or "").strip()
        raw_text = raw_text.replace("```json", "").replace("```", "").strip()
        parsed = json.loads(raw_text)

        return {
            "tong_quan": str(parsed.get("tong_quan", fallback["tong_quan"])).strip(),
            "danh_gia_don_vi": str(parsed.get("danh_gia_don_vi", fallback["danh_gia_don_vi"])).strip(),
            "phan_tich_thu_chi": str(parsed.get("phan_tich_thu_chi", fallback["phan_tich_thu_chi"])).strip(),
            "de_xuat_dieu_hanh": str(parsed.get("de_xuat_dieu_hanh", fallback["de_xuat_dieu_hanh"])).strip(),
            "nguon_phan_tich": "Trợ lý AI Điều hành Kho quỹ (Gemini AI + Statistical Engine)",
        }
    except Exception:
        return fallback


def _style_word_table(table, headers, rows_data, right_align_cols=None):
    if right_align_cols is None:
        right_align_cols = set()

    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    tblPr = table._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        '<w:top w:val="single" w:sz="6" w:space="0" w:color="BFBFBF"/>'
        '<w:bottom w:val="single" w:sz="6" w:space="0" w:color="BFBFBF"/>'
        '<w:left w:val="single" w:sz="6" w:space="0" w:color="BFBFBF"/>'
        '<w:right w:val="single" w:sz="6" w:space="0" w:color="BFBFBF"/>'
        '<w:insideH w:val="single" w:sz="4" w:space="0" w:color="D9D9D9"/>'
        '<w:insideV w:val="single" w:sz="4" w:space="0" w:color="D9D9D9"/>'
        "</w:tblBorders>"
    )
    tblPr.append(borders)

    hdr_cells = table.rows[0].cells
    for idx, text in enumerate(headers):
        cell = hdr_cells[idx]
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        shading = parse_xml(f'<w:shd {nsdecls("w")} w:fill="1F4E78"/>')
        cell._tc.get_or_add_tcPr().append(shading)
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_before = Pt(3)
        p.paragraph_format.space_after = Pt(3)
        run = p.add_run(str(text))
        run.bold = True
        run.font.name = "Times New Roman"
        run.font.size = Pt(9.5)
        run.font.color.rgb = RGBColor(255, 255, 255)

    for r_idx, row_vals in enumerate(rows_data):
        row = table.add_row()
        is_total_row = any("toàn trung tâm" in str(v).lower() for v in row_vals)
        bg_hex = "D9E1F2" if is_total_row else ("F9FAFC" if r_idx % 2 == 1 else "FFFFFF")

        for c_idx, val in enumerate(row_vals):
            cell = row.cells[c_idx]
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            shading = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{bg_hex}"/>')
            cell._tc.get_or_add_tcPr().append(shading)
            p = cell.paragraphs[0]
            p.paragraph_format.space_before = Pt(2)
            p.paragraph_format.space_after = Pt(2)

            if c_idx in right_align_cols:
                p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
            elif c_idx == 0 and len(str(val)) <= 6:
                p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            else:
                p.alignment = WD_ALIGN_PARAGRAPH.LEFT

            run = p.add_run(str(val))
            run.font.name = "Times New Roman"
            run.font.size = Pt(9.5)
            if is_total_row or c_idx == 0:
                run.bold = True


def export_smart_word_report(
    final_table: pd.DataFrame,
    output_docx_path: str,
    start_prev,
    end_prev,
    start_curr,
    end_curr,
    use_ai: bool = True,
    gemini_api_key: str = "",
) -> dict:
    analysis = analyze_smart_report_data(final_table)
    if use_ai:
        insights = generate_ai_executive_insights(
            analysis, start_prev, end_prev, start_curr, end_curr, api_key=gemini_api_key
        )
    else:
        insights = _generate_rule_based_narrative(analysis, start_prev, end_prev, start_curr, end_curr)

    doc = Document()

    for section in doc.sections:
        section.top_margin = Inches(0.7)
        section.bottom_margin = Inches(0.7)
        section.left_margin = Inches(0.7)
        section.right_margin = Inches(0.7)

    normal_style = doc.styles["Normal"]
    normal_style.font.name = "Times New Roman"
    normal_style.font.size = Pt(11.5)

    def _add_heading_1(text):
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(10)
        p.paragraph_format.space_after = Pt(4)
        r = p.add_run(text)
        r.bold = True
        r.font.name = "Times New Roman"
        r.font.size = Pt(12.5)
        r.font.color.rgb = RGBColor(31, 78, 120)
        return p

    def _add_body(text, bold_prefix=""):
        for line in str(text).split("\n"):
            if not line.strip():
                continue
            p = doc.add_paragraph()
            p.paragraph_format.space_before = Pt(2)
            p.paragraph_format.space_after = Pt(4)
            p.paragraph_format.line_spacing = 1.2
            if bold_prefix:
                rb = p.add_run(bold_prefix)
                rb.bold = True
                rb.font.name = "Times New Roman"
                rb.font.size = Pt(11.5)
                bold_prefix = ""
            r = p.add_run(line.strip())
            r.font.name = "Times New Roman"
            r.font.size = Pt(11.5)

    p_org = doc.add_paragraph()
    p_org.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r_org = p_org.add_run("TRUNG TÂM QUẢN LÝ VÀ DỊCH VỤ KHO QUỸ")
    r_org.bold = True
    r_org.font.size = Pt(12)
    r_org.font.color.rgb = RGBColor(31, 78, 120)

    p_title = doc.add_paragraph()
    p_title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r_title = p_title.add_run("BÁO CÁO PHÂN TÍCH BIẾN ĐỘNG HOẠT ĐỘNG & CÂN ĐỐI THU CHI CÁC ĐƠN VỊ")
    r_title.bold = True
    r_title.font.size = Pt(14)
    r_title.font.color.rgb = RGBColor(31, 78, 120)

    p_sub = doc.add_paragraph()
    p_sub.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r_sub = p_sub.add_run(
        f"Kỳ báo cáo: {start_curr.strftime('%d/%m/%Y')} – {end_curr.strftime('%d/%m/%Y')}  |  "
        f"Kỳ so sánh: {start_prev.strftime('%d/%m/%Y')} – {end_prev.strftime('%d/%m/%Y')}\n"
        f"Nguồn phân tích: {insights['nguon_phan_tich']} • Ngày xuất: {datetime.now().strftime('%d/%m/%Y %H:%M')}"
    )
    r_sub.italic = True
    r_sub.font.size = Pt(10)
    r_sub.font.color.rgb = RGBColor(90, 90, 90)

    _add_heading_1("I. TỔNG QUAN ĐIỀU HÀNH TOÀN TRUNG TÂM")
    _add_body(insights["tong_quan"])

    _add_heading_1("II. ĐÁNH GIÁ CÂN ĐỐI THU – CHI THEO TỪNG ĐƠN VỊ (VND)")
    _add_body(insights["phan_tich_thu_chi"])

    df_tc = analysis["df_thu_chi"]
    if not df_tc.empty:
        tc_headers = [
            "Đơn vị / Cơ sở",
            "Tổng Thu Kỳ BC",
            "Biến động Thu",
            "Tổng Chi Kỳ BC",
            "Biến động Chi",
            "Chênh lệch Thu - Chi",
            "Tỷ trọng Thu/Chi",
            "Đánh giá dòng tiền",
        ]
        tc_rows = []
        for _, r in df_tc.iterrows():
            tc_rows.append([
                r["CoSo"],
                _fmt_num(r["Thu_KyBaoCao"]),
                _fmt_pct(r["BienDong_Thu_Pct"]),
                _fmt_num(r["Chi_KyBaoCao"]),
                _fmt_pct(r["BienDong_Chi_Pct"]),
                _fmt_num(r["ChenhLech_ThuChi_KyBaoCao"]),
                f"{r['TyTrong_Thu_Pct']:.1f}% / {r['TyTrong_Chi_Pct']:.1f}%",
                r["TrangThai_ThuChi"],
            ])
        tbl_tc = doc.add_table(rows=1, cols=len(tc_headers))
        _style_word_table(tbl_tc, tc_headers, tc_rows, right_align_cols={1, 2, 3, 4, 5, 6})

    _add_heading_1("III. SO SÁNH BIẾN ĐỘNG CHỈ SỐ & XẾP HẠNG CÁC ĐƠN VỊ")
    _add_body(insights["danh_gia_don_vi"])

    df_u = analysis["df_don_vi"]
    if not df_u.empty:
        u_headers = [
            "Hạng",
            "Cơ sở",
            "Lượt chuyến (Kỳ BC)",
            "BĐ Lượt",
            "Doanh số VND (Kỳ BC)",
            "BĐ Doanh số",
            "DS/Chuyến (Tỷ)",
            "Điểm ĐG",
            "Nhận xét nhanh",
        ]
        u_rows = []
        for _, r in df_u.iterrows():
            u_rows.append([
                f"#{int(r['XepHang'])}",
                r["CoSo"],
                _fmt_num(r["Tinh_Luot_Kỳ Báo Cáo"]),
                _fmt_pct(r["BienDong_Luot_Pct"]),
                _fmt_num(r["VND_ThanhTien_Kỳ Báo Cáo"]),
                _fmt_pct(r["BienDong_VND_Pct"]),
                f"{r['DoanhSo_MoiChuyen_Ty']:.2f}",
                f"{r['Diem_ThongMinh']:.1f}/100",
                r["NhanXet_TuDong"],
            ])
        tbl_u = doc.add_table(rows=1, cols=len(u_headers))
        _style_word_table(tbl_u, u_headers, u_rows, right_align_cols={2, 3, 4, 5, 6, 7})

    _add_heading_1("IV. BIẾN ĐỘNG THEO NHÓM NGHIỆP VỤ TRỌNG YẾU")
    df_nv = analysis["df_bien_dong_nv"].head(12)
    if not df_nv.empty:
        nv_headers = [
            "Loại nghiệp vụ",
            "Lượt Kỳ Trước",
            "Lượt Kỳ BC",
            "BĐ Lượt",
            "Doanh số VND Kỳ Trước",
            "Doanh số VND Kỳ BC",
            "BĐ Doanh số",
        ]
        nv_rows = []
        for _, r in df_nv.iterrows():
            nv_rows.append([
                r["LoaiNghiepVu"],
                _fmt_num(r["Tinh_Luot_Kỳ Trước"]),
                _fmt_num(r["Tinh_Luot_Kỳ Báo Cáo"]),
                _fmt_pct(r["BienDong_Luot_Pct"]),
                _fmt_num(r["VND_ThanhTien_Kỳ Trước"]),
                _fmt_num(r["VND_ThanhTien_Kỳ Báo Cáo"]),
                _fmt_pct(r["BienDong_VND_Pct"]),
            ])
        tbl_nv = doc.add_table(rows=1, cols=len(nv_headers))
        _style_word_table(tbl_nv, nv_headers, nv_rows, right_align_cols={1, 2, 3, 4, 5, 6})

    _add_heading_1("V. KIẾN NGHỊ & ĐỀ XUẤT GIẢI PHÁP ĐIỀU HÀNH")
    _add_body(insights["de_xuat_dieu_hanh"])

    os.makedirs(os.path.dirname(os.path.abspath(output_docx_path)), exist_ok=True)
    doc.save(output_docx_path)

    return {
        "docx_path": output_docx_path,
        "analysis": analysis,
        "insights": insights,
    }