import streamlit as st
import pandas as pd
import io
import re
import os
from openpyxl import Workbook
from openpyxl.utils.dataframe import dataframe_to_rows
from openpyxl.styles import Alignment, Font, PatternFill, Border, Side
from openpyxl.utils import get_column_letter

# ==========================================
# AUTO CONFIG THEME (MEMAKSA DARK MODE NATIVE)
# ==========================================
st_dir = ".streamlit"
os.makedirs(st_dir, exist_ok=True)
config_path = os.path.join(st_dir, "config.toml")
if not os.path.exists(config_path):
    with open(config_path, "w") as f:
        f.write("[theme]\nbase='dark'\nprimaryColor='#00f3ff'\nbackgroundColor='#040814'\nsecondaryBackgroundColor='#0a1931'\ntextColor='#e0f7fa'\n")

# ==========================================
# UI/UX: INJEKSI TEMA DARK CYBER / FUTURISTIC
# ==========================================
st.set_page_config(page_title="Sistem Rekap Detail", layout="wide", initial_sidebar_state="collapsed")

custom_css = """
<style>
    .stApp, .stApp > header {
        background-color: #040814 !important;
        background-image: radial-gradient(circle at 50% 0%, #0a1931 0%, #040814 70%) !important;
        color: #e0f7fa !important;
        font-family: 'Courier New', Courier, monospace;
    }
    h1, h2, h3, h4, h5, h6 {
        color: #00f3ff !important;
        text-shadow: 0 0 10px rgba(0, 243, 255, 0.5);
        font-family: 'Trebuchet MS', sans-serif;
        text-transform: uppercase;
        letter-spacing: 2px;
    }
    p, span, div, label {
        color: #e0f7fa !important;
    }
    label {
        color: #00f3ff !important;
        font-weight: 600 !important;
    }
    div[data-testid="stFileUploader"] * {
        background-color: transparent !important;
    }
    div[data-testid="stFileUploadDropzone"] {
        background-color: rgba(10, 25, 49, 0.8) !important;
        border: 2px dashed #00f3ff !important;
        box-shadow: 0 0 15px rgba(0, 243, 255, 0.2);
        border-radius: 10px !important;
        padding: 20px !important;
    }
    div[data-testid="stUploadedFile"] {
        background-color: rgba(17, 34, 64, 0.9) !important;
        border: 1px solid #00f3ff !important;
        border-radius: 5px !important;
        margin-top: 5px !important;
    }
    div[data-testid="stUploadedFile"] * {
        color: #e0f7fa !important;
        fill: #e0f7fa !important;
    }
    div[data-testid="stAlert"] {
        background-color: rgba(10, 25, 49, 0.9) !important;
        border: 1px solid #00f3ff !important;
        border-left: 5px solid #00f3ff !important;
        box-shadow: 0 0 10px rgba(0, 243, 255, 0.1);
    }
    div[data-testid="stAlert"] * {
        color: #e0f7fa !important;
    }
    div[data-testid="stButton"] > button,
    div[data-testid="stFileUploadDropzone"] button {
        background-color: #040814 !important;
        color: #00f3ff !important;
        border: 1px solid #00f3ff !important;
        box-shadow: 0 0 8px rgba(0, 243, 255, 0.4), inset 0 0 5px rgba(0, 243, 255, 0.2);
        border-radius: 4px;
        font-weight: bold;
        text-transform: uppercase;
        padding: 0.5rem 1rem;
    }
    div[data-testid="stButton"] > button:hover,
    div[data-testid="stFileUploadDropzone"] button:hover {
        background-color: #00f3ff !important;
        color: #040814 !important;
        box-shadow: 0 0 20px rgba(0, 243, 255, 0.8) !important;
    }
    div[data-testid="stFileUploadDropzone"] button * {
        color: inherit !important;
    }
</style>
"""
st.markdown(custom_css, unsafe_allow_html=True)
st.markdown("<h1 style='text-align: center; border-bottom: 1px solid #00f3ff; padding-bottom: 15px; margin-bottom: 30px;'>⚙️ SISTEM REKAP LAPORAN BULANAN (PRODUK)</h1>", unsafe_allow_html=True)

# ==========================================
# FUNGSI BANTUAN (FORMATTING EXCEL)
# ==========================================
def reset_no_column(df):
    df_copy = df.copy()
    for col in df_copy.columns:
        if str(col).strip().lower() == 'no':
            if 'Kode' in df_copy.columns:
                df_copy['Kode_Clean'] = df_copy['Kode'].ffill()
                df_copy[col] = (df_copy['Kode_Clean'] != df_copy['Kode_Clean'].shift()).cumsum()
                df_copy.drop(columns=['Kode_Clean'], inplace=True)
            elif 'Kode Barang Jadi' in df_copy.columns:
                df_copy['KBJ_Clean'] = df_copy['Kode Barang Jadi'].ffill()
                df_copy[col] = (df_copy['KBJ_Clean'] != df_copy['KBJ_Clean'].shift()).cumsum()
                df_copy.drop(columns=['KBJ_Clean'], inplace=True)
            else:
                df_copy[col] = range(1, len(df_copy) + 1)
    return df_copy

def apply_table_formatting_and_totals(ws, start_row, end_row, start_col, headers):
    thin_border = Border(left=Side(style='thin'), right=Side(style='thin'), top=Side(style='thin'), bottom=Side(style='thin'))
    dark_blue_fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
    white_font_bold = Font(bold=True, color="FFFFFF")

    qty_headers = ["target qty", "qty", "qty target standar (gr)", "qty bb standar (gr)", "qty target", "qty gram"]
    currency_headers = ["harga", "total", "total harga"]

    total_row = end_row + 1
    if end_row >= start_row + 1:
        cell_tot_label = ws.cell(row=total_row, column=start_col, value="TOTAL")
        cell_tot_label.font = white_font_bold
        cell_tot_label.fill = dark_blue_fill

    for i, header in enumerate(headers):
        col_idx = start_col + i
        col_letter = get_column_letter(col_idx)
        header_lower = str(header).strip().lower()

        for r in range(start_row, total_row + 1 if end_row >= start_row + 1 else end_row + 1):
            cell = ws.cell(row=r, column=col_idx)
            cell.border = thin_border

            if start_row < r <= end_row:
                if header_lower in qty_headers and isinstance(cell.value, (int, float)):
                    cell.number_format = '#,##0.00'
                elif header_lower in currency_headers and isinstance(cell.value, (int, float)):
                    cell.number_format = '"Rp" #,##0.00'

            if r == total_row:
                cell.fill = dark_blue_fill

        if end_row >= start_row + 1 and (header_lower in qty_headers or header_lower in currency_headers):
            formula = f"=SUBTOTAL(9, {col_letter}{start_row + 1}:{col_letter}{end_row})"
            cell_form = ws.cell(row=total_row, column=col_idx, value=formula)
            cell_form.font = white_font_bold

            if header_lower in qty_headers:
                cell_form.number_format = '#,##0.00'
            elif header_lower in currency_headers:
                cell_form.number_format = '"Rp" #,##0.00'

def autofit_columns(ws, max_width=65):
    for col in ws.columns:
        max_length = 0
        col_letter = get_column_letter(col[0].column)
        for cell in col:
            val = cell.value
            if val is None:
                continue
            text = str(val)
            if text.startswith('='):
                continue
            for line in text.split('\n'):
                if len(line) > max_length:
                    max_length = len(line)
        adjusted_width = max_length + 4
        ws.column_dimensions[col_letter].width = min(max(adjusted_width, 12), max_width)

# ==========================================
# FUNGSI BACKEND
# ==========================================
def parse_number(val):
    if pd.isna(val): return 0.0
    if isinstance(val, (int, float)): return float(val)
    s = str(val).strip()
    if not s or s == '-': return 0.0
    s = re.sub(r'[^\d.,-]', '', s)
    if ',' in s:
        s = s.replace('.', '').replace(',', '.')
    else:
        if s.count('.') > 1 or re.search(r'\.\d{3}$', s):
            s = s.replace('.', '')
    try: return float(s)
    except ValueError: return 0.0

def find_helper_to_col(df):
    for col in df.columns:
        norm = re.sub(r'\s+', ' ', str(col).strip()).lower()
        if norm == 'helper to':
            return col
    return None

def classify_helper_to(val):
    s = re.sub(r'\s+', ' ', str(val)).strip().upper()
    if s == 'TO':
        return 'TO'
    if s == 'RETUR':
        return 'RETUR'
    return 'UTAMA'

def detect_header_skiprows(file):
    markers = {'gudang', 'kode barang jadi', 'nama barang jadi', 'kode item', 'kode bahan baku', 'kode produk', 'helper to'}
    try:
        preview = pd.read_excel(file, nrows=10, header=None, dtype=str)
    finally:
        if hasattr(file, 'seek'):
            file.seek(0)

    for idx, row in preview.iterrows():
        cells = {re.sub(r'\s+', ' ', str(v).strip()).lower() for v in row.tolist() if pd.notna(v)}
        if len(cells & markers) >= 2:
            return idx
    return 4

def clean_single_file(file, file_idx):
    custom_na = ['', '#N/A', '#N/A N/A', '#NA', '-NaN', '-nan', '<NA>', 'N/A', 'NULL', 'NaN', 'n/a', 'nan', 'null']
    skip_r = detect_header_skiprows(file)
    is_clean_file = (skip_r == 0)

    df = pd.read_excel(file, skiprows=skip_r, keep_default_na=False, na_values=custom_na)

    if not is_clean_file:
        df = df.iloc[:-4]

    df = df.replace(r'^\s*$', None, regex=True)
    df = df.dropna(how='all')

    rename_map = {}
    if 'Kode Item' not in df.columns and 'Kode Bahan Baku' in df.columns:
        rename_map['Kode Bahan Baku'] = 'Kode Item'
    if 'Nama Item' not in df.columns and 'Nama Bahan Baku' in df.columns:
        rename_map['Nama Bahan Baku'] = 'Nama Item'
    if rename_map:
        df.rename(columns=rename_map, inplace=True)

    ind_col = 'Kode Barang Jadi' if 'Kode Barang Jadi' in df.columns else ('Gudang' if 'Gudang' in df.columns else None)
    if ind_col:
        is_parent = df[ind_col].notna() & (df[ind_col].astype(str).str.strip() != '') & (df[ind_col].astype(str).str.lower() != 'nan') & (df[ind_col].astype(str).str.lower() != 'none')
        df['Tx_ID'] = str(file_idx) + "_" + is_parent.cumsum().astype(str)
    else:
        df['Tx_ID'] = f"{file_idx}_1"

    if 'Kode Item' in df.columns:
        idx = df.columns.get_loc('Kode Item')
        if isinstance(idx, int):
            kolom_ffill = df.columns[:idx].tolist()
            df[kolom_ffill] = df.groupby('Tx_ID')[kolom_ffill].ffill()
    else:
        kolom_ffill = ['Gudang', 'Kode Barang Jadi', 'Nama Barang Jadi', 'Kode Produk', 'Nama Produk', 'Target Qty', 'Target Unit']
        cols_to_fill = [c for c in kolom_ffill if c in df.columns]
        if cols_to_fill:
            df[cols_to_fill] = df.groupby('Tx_ID')[cols_to_fill].ffill()

    for col_ident in ['Kode Produk', 'Nama Produk']:
        if col_ident in df.columns:
            s = df[col_ident].replace(r'^\s*$', pd.NA, regex=True)
            s = s.replace({'nan': pd.NA, 'None': pd.NA, 'none': pd.NA, 'NaN': pd.NA})
            if 'Kode' in df.columns:
                kode_grp = df['Kode'].replace(r'^\s*$', pd.NA, regex=True).ffill().bfill()
                s = s.groupby(kode_grp).ffill().bfill()
            s = s.groupby(df['Tx_ID']).ffill().bfill()
            df[col_ident] = s

    if 'Kode Produk' in df.columns and 'Nama Produk' in df.columns:
        valid_map = (
            df.assign(_kp=df['Kode Produk'].astype(str).str.strip(), _np=df['Nama Produk'].astype(str).str.strip())
            .query("_kp != '' and _kp.str.lower() not in ['nan', 'none'] and _np != '' and _np.str.lower() not in ['nan', 'none']")
            .groupby('_np')['_kp']
            .first()
            .to_dict()
        )
        missing_kp = df['Kode Produk'].isna() | (df['Kode Produk'].astype(str).str.strip().str.lower().isin(['', 'nan', 'none']))
        df.loc[missing_kp, 'Kode Produk'] = df.loc[missing_kp, 'Nama Produk'].astype(str).str.strip().map(valid_map)

    helper_col = find_helper_to_col(df)
    if helper_col is not None:
        df[helper_col] = df.groupby('Tx_ID')[helper_col].ffill().bfill()
        df['Helper_Group'] = df[helper_col].apply(classify_helper_to)
    else:
        df['Helper_Group'] = 'UTAMA'

    # Kunci transaksi utama berbasis file_idx + kolom 'Kode' (menghindari tabrakan antar file)
    if 'Kode' in df.columns:
        kode_filled = (
            df['Kode']
            .replace(r'^\s*$', pd.NA, regex=True)
            .replace({'nan': pd.NA, 'None': pd.NA, 'none': pd.NA, 'NaN': pd.NA})
            .ffill()
        )
        df['Tx_Key'] = kode_filled.where(kode_filled.notna(), df['Tx_ID']).astype(str).str.strip()
        df['Tx_Key'] = str(file_idx) + "::" + df['Tx_Key']
    else:
        df['Tx_Key'] = df['Tx_ID'].astype(str)

    kolom_angka = ['Target Qty', 'Qty', 'Total', 'Total Harga', 'Harga', 'Berat Netto', 'Berat Netto (Gram)']
    for col in kolom_angka:
        if col in df.columns:
            df[col] = df[col].apply(parse_number)

    # Hitung Target Qty (GR) di level transaksi SEBELUM filter Kode Item
    if 'Target Qty' in df.columns:
        t_qty = df['Target Qty'].copy()
        if 'Target Unit' in df.columns and 'Gudang' in df.columns:
            t_unit = (
                df['Target Unit']
                .replace(r'^\s*$', pd.NA, regex=True)
                .replace({'nan': pd.NA, 'None': pd.NA, 'none': pd.NA, 'NaN': pd.NA})
                .groupby(df['Tx_Key'])
                .ffill()
                .bfill()
            )
            is_dye_lab = df['Gudang'].astype(str).str.upper().str.contains('DYEING|LAB|RND', regex=True)
            is_kg = t_unit.astype(str).str.upper().str.strip() == 'KG'
            t_qty = t_qty.where(~(is_dye_lab & is_kg), t_qty * 1000)

        df['_tmp_tqty_gr'] = t_qty.where(t_qty > 0)
        df['Tx_Target_Qty_GR'] = df.groupby('Tx_Key')['_tmp_tqty_gr'].transform('first').fillna(0.0)
        df.drop(columns=['_tmp_tqty_gr'], inplace=True)
    else:
        df['Tx_Target_Qty_GR'] = 0.0

    return df

def get_sheet_group_and_merk(r, df_ind):
    gudang = str(r.get('Gudang', '')).upper()
    nama_bj = str(r.get('Nama Barang Jadi', ''))
    kode_prod = str(r.get('Kode Produk', '')).strip()
    if kode_prod.lower() in ['nan', 'none']: kode_prod = ""
    target_unit_raw = str(r.get('Target Unit', '')).upper().strip()

    is_500_5000 = "500" in gudang or "5000" in gudang

    if is_500_5000:
        if df_ind is not None and not df_ind.empty:
            df_filter = df_ind[df_ind.iloc[:, 0].astype(str).str.upper() == gudang]
            nama_bj_compare = re.sub(r'(?<=\d)\.(?=\d)', '', nama_bj.upper())

            cols = df_ind.columns
            col_ind = next((c for c in cols if 'NAMA BARANG JADI' in c.upper() or 'INDIKATOR' in c.upper()), cols[1] if len(cols) > 1 else None)
            col_target_unit = next((c for c in cols if 'TARGET UNIT' in c.upper()), cols[2] if len(cols) > 2 else None)
            col_sheet = next((c for c in cols if 'SHEET' in c.upper()), cols[3] if len(cols) > 3 else None)
            col_merk = next((c for c in cols if 'MEREK' in c.upper() or 'MERK' in c.upper()), cols[4] if len(cols) > 4 else None)

            for _, ind_row in df_filter.iterrows():
                if col_ind is not None:
                    if col_target_unit is not None:
                        ind_tu = str(ind_row[col_target_unit]).upper().strip()
                        if target_unit_raw != ind_tu: continue

                    keyword_clean = re.sub(r'(?<=\d)\.(?=\d)', '', str(ind_row[col_ind]).upper())
                    keywords = keyword_clean.split()

                    match_all = True
                    for kw in keywords:
                        pattern = r'(?<![A-Z0-9])' + re.escape(kw) + r'(?![A-Z0-9])'
                        if not re.search(pattern, nama_bj_compare):
                            match_all = False
                            break

                    if match_all:
                        nama_sheet = str(ind_row[col_sheet]) if col_sheet else nama_bj
                        merk_val = str(ind_row[col_merk]) if col_merk else nama_sheet
                        return nama_sheet, merk_val
        return nama_bj, nama_bj

    else:
        if "SOFTCONE" in gudang:
            short_gudang = "SOFTCONE"
        elif "DYEING" in gudang:
            short_gudang = "DYEING"
        elif "LAB" in gudang or "RND" in gudang:
            short_gudang = "LAB & RND"
        else:
            short_gudang = gudang

        nama_sheet_raw = f"{kode_prod} {short_gudang}".strip() if kode_prod else short_gudang
        merk_val = short_gudang
        return nama_sheet_raw, merk_val

def make_unique_sheet_name(wb, raw_name, suffix=""):
    suffix_clean = f" {suffix}".strip() if suffix else ""
    max_base_len = max(1, 31 - len(suffix_clean))
    base_clean = re.sub(r'[\/*?:\[\]]', '-', str(raw_name))[:max_base_len].strip()
    candidate = f"{base_clean}{suffix_clean}"[:31]
    counter = 1
    while candidate in wb.sheetnames:
        tag = f"_{counter}"
        trim_len = max(1, 31 - len(suffix_clean) - len(tag))
        candidate = f"{base_clean[:trim_len]}{suffix_clean}{tag}"[:31]
        counter += 1
    return candidate

def process_helper_bucket(wb, df_bucket, helper_group, df_indikator, kolom_total, summary_headers, col_letter_summary, master_idx_ref):
    if df_bucket.empty:
        return None, []

    suffix_map = {'UTAMA': '', 'TO': 'TO', 'RETUR': 'RT'}
    label_map = {'UTAMA': 'UTAMA', 'TO': 'TO', 'RETUR': 'RETUR'}
    suffix = suffix_map.get(helper_group, '')
    label = label_map.get(helper_group, helper_group)

    df_filtered = df_bucket.copy()
    df_filtered['Kode Item'] = df_filtered['Kode Item'].astype(str)
    masks = []

    if 'Gudang' in df_filtered.columns:
        for gudang, group in df_filtered.groupby('Gudang', dropna=False):
            g = str(gudang).upper()
            if "DYEING" in g or "LAB" in g or "RND" in g:
                m = group['Kode Item'].str.contains('TWP|MWP|TBM', case=True, na=False)
            elif "500" in g or "5000" in g:
                m = group['Kode Item'].str.contains('TWP', case=True, na=False)
            else:
                m = group['Kode Item'].str.contains('TWP|MWP|MBB|TBB|TBM', case=True, na=False)
            masks.append(group[m])

    df_filtered = pd.concat(masks, ignore_index=True) if masks else pd.DataFrame(columns=df_filtered.columns)
    if df_filtered.empty:
        return None, []

    res = df_filtered.apply(lambda r: get_sheet_group_and_merk(r, df_indikator), axis=1)
    df_filtered['Sheet_Group'] = [x[0] for x in res]
    df_filtered['Merk_Group'] = [x[1] for x in res]

    if 'Target Unit' in df_filtered.columns and 'Target Qty' in df_filtered.columns:
        loc = df_filtered.columns.get_loc('Target Unit')
        idx = loc + 1 if isinstance(loc, int) else len(df_filtered.columns)
        df_filtered.insert(idx, 'Qty Target Standar (GR)', df_filtered['Target Qty'])
    else:
        df_filtered['Qty Target Standar (GR)'] = df_filtered.get('Target Qty', 0)

    if 'Qty' in df_filtered.columns and 'Unit' in df_filtered.columns:
        loc = df_filtered.columns.get_loc('Qty')
        idx = loc + 1 if isinstance(loc, int) else len(df_filtered.columns)
        df_filtered.insert(idx, 'Qty BB Standar (GR)', df_filtered['Qty'])
    else:
        df_filtered['Qty BB Standar (GR)'] = df_filtered.get('Qty', 0)

    mask_dyeing_lab = df_filtered['Gudang'].astype(str).str.upper().str.contains('DYEING|LAB|RND', regex=True)
    mask_kg_target = df_filtered['Target Unit'].astype(str).str.upper() == 'KG'
    mask_kg_unit = df_filtered['Unit'].astype(str).str.upper() == 'KG'

    df_filtered.loc[mask_dyeing_lab & mask_kg_target, 'Qty Target Standar (GR)'] = df_filtered['Target Qty'] * 1000
    df_filtered.loc[mask_dyeing_lab & mask_kg_unit, 'Qty BB Standar (GR)'] = df_filtered['Qty'] * 1000

    gudang_name = str(df_filtered['Gudang'].iloc[0])
    g_upper = gudang_name.upper()
    is_500_5000 = "500" in g_upper or "5000" in g_upper
    is_softcone = "SOFTCONE" in g_upper

    cols_to_drop = ['Sheet_Group', 'Merk_Group', 'Tx_ID', 'Tx_Key', 'Tx_Target_Qty_GR', 'Helper_Group']
    if is_500_5000 or is_softcone:
        cols_to_drop.extend(['Qty Target Standar (GR)', 'Qty BB Standar (GR)'])

    master_base = re.sub(r'[\/*?:\[\]]', '_', f"Master - {gudang_name}")
    master_sheet_name = make_unique_sheet_name(wb, master_base, suffix)
    ws_master = wb.create_sheet(title=master_sheet_name, index=master_idx_ref[0])
    master_idx_ref[0] += 1

    btn = ws_master.cell(row=1, column=1, value="⬅️ KEMBALI KE SUMMARY")
    btn.hyperlink = f"#'Summary'!{col_letter_summary}1"
    btn.font = Font(color="0563C1", underline="single", bold=True)

    gudang_export = df_filtered.drop(columns=cols_to_drop, errors='ignore')
    gudang_export = reset_no_column(gudang_export)

    for c_idx, col_name in enumerate(gudang_export.columns, 1):
        cell = ws_master.cell(row=3, column=c_idx, value=col_name)
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")

    for r_idx, row in enumerate(dataframe_to_rows(gudang_export, index=False, header=False), 4):
        for c_idx, value in enumerate(row, 1):
            ws_master.cell(row=r_idx, column=c_idx, value=value)

    end_row_master = 3 + len(gudang_export)
    apply_table_formatting_and_totals(ws_master, 3, end_row_master, 1, gudang_export.columns)
    autofit_columns(ws_master)

    bucket_summary_groups = []
    grouped = df_filtered.groupby('Sheet_Group', dropna=False)

    for keys, group_data in grouped:
        sheet_name_raw = str(keys)
        merk_display = group_data['Merk_Group'].iloc[0] if not group_data.empty else sheet_name_raw
        merk_label = f"{merk_display} ({label})" if helper_group != 'UTAMA' else merk_display

        final_sheet_name = make_unique_sheet_name(wb, sheet_name_raw, suffix)
        ws = wb.create_sheet(title=final_sheet_name)

        btn = ws.cell(row=1, column=1, value="⬅️ KEMBALI KE SUMMARY")
        btn.hyperlink = f"#'Summary'!{col_letter_summary}1"
        btn.font = Font(color="0563C1", underline="single", bold=True)

        group_export = group_data.drop(columns=cols_to_drop, errors='ignore')
        group_export = reset_no_column(group_export)

        for r_idx, r in enumerate(dataframe_to_rows(group_export, index=False, header=True), 3):
            for c_idx, val in enumerate(r, 1):
                ws.cell(row=r_idx, column=c_idx, value=val)
        for cell in ws[3]:
            cell.font = Font(bold=True, color="FFFFFF")
            cell.fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")

        end_row_child_main = 3 + len(group_export)
        apply_table_formatting_and_totals(ws, 3, end_row_child_main, 1, group_export.columns)

        max_col_master = ws.max_column
        start_col_rekap = max_col_master + 3

        rekap_headers = [
            "Kode Barang Jadi", "Nama Barang Jadi", "Kode Produk", "Nama Produk",
            "Target Qty", "Target Unit", "Kode Item", "Nama Item", "Unit", "Qty", "Total Harga"
        ]
        for i, header in enumerate(rekap_headers):
            cell = ws.cell(row=3, column=start_col_rekap + i, value=header)
            cell.font = Font(bold=True, color="FFFFFF")
            cell.fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")

        current_row = 4
        sub_grouped = group_data.groupby(['Kode Barang Jadi', 'Nama Barang Jadi', 'Kode Produk', 'Nama Produk'], dropna=False)

        for (kbj, nbj, kp, np), sub_df in sub_grouped:
            target_unit_val = sub_df['Target Unit'].iloc[0] if 'Target Unit' in sub_df.columns else ""
            display_target_unit = target_unit_val if is_500_5000 else "GR"

            if is_500_5000:
                target_qty_val = sub_df.drop_duplicates(subset=['Tx_Key'])['Target Qty'].sum()
                item_grouped = sub_df.groupby(['Kode Item', 'Nama Item'], dropna=False).agg({
                    'Unit': 'first',
                    'Qty': 'sum',
                    kolom_total: 'sum'
                }).reset_index()
            elif is_softcone:
                target_qty_val = sub_df['Target Qty'].sum()
                item_grouped = sub_df.groupby(['Kode Item', 'Nama Item'], dropna=False).agg({
                    'Unit': 'first',
                    'Qty': 'sum',
                    kolom_total: 'sum'
                }).reset_index()
            else:
                target_qty_val = sub_df.drop_duplicates(subset=['Tx_Key'])['Tx_Target_Qty_GR'].sum()
                item_grouped = sub_df.groupby(['Kode Item', 'Nama Item'], dropna=False).agg({
                    'Unit': 'first',
                    'Qty BB Standar (GR)': 'sum',
                    kolom_total: 'sum'
                }).reset_index()
                item_grouped.rename(columns={'Qty BB Standar (GR)': 'Qty'}, inplace=True)

            jumlah_item = len(item_grouped)
            start_merge_row = current_row

            for _, item_row in item_grouped.iterrows():
                display_item_unit = item_row['Unit'] if is_500_5000 else "GR"

                ws.cell(row=current_row, column=start_col_rekap, value=kbj)
                ws.cell(row=current_row, column=start_col_rekap + 1, value=nbj)
                ws.cell(row=current_row, column=start_col_rekap + 2, value=kp)
                ws.cell(row=current_row, column=start_col_rekap + 3, value=np)
                ws.cell(row=current_row, column=start_col_rekap + 4, value=target_qty_val)
                ws.cell(row=current_row, column=start_col_rekap + 5, value=display_target_unit)
                ws.cell(row=current_row, column=start_col_rekap + 6, value=item_row['Kode Item'])
                ws.cell(row=current_row, column=start_col_rekap + 7, value=item_row['Nama Item'])
                ws.cell(row=current_row, column=start_col_rekap + 8, value=display_item_unit)
                ws.cell(row=current_row, column=start_col_rekap + 9, value=item_row['Qty'])
                ws.cell(row=current_row, column=start_col_rekap + 10, value=item_row[kolom_total])
                current_row += 1

            if jumlah_item > 1:
                end_merge_row = current_row - 1
                for col_offset in range(6):
                    ws.merge_cells(start_row=start_merge_row, start_column=start_col_rekap + col_offset,
                                   end_row=end_merge_row, end_column=start_col_rekap + col_offset)
                    align_dir = 'right' if col_offset == 4 else 'left'
                    ws.cell(row=start_merge_row, column=start_col_rekap + col_offset).alignment = Alignment(horizontal=align_dir, vertical='top')

        end_row_rekap = current_row - 1
        apply_table_formatting_and_totals(ws, 3, end_row_rekap, start_col_rekap, rekap_headers)
        autofit_columns(ws)

        prod_grouped = group_data.groupby(['Kode Produk', 'Nama Produk'], dropna=False)
        sheet_summary_rows = []

        for (kp, np), p_data in prod_grouped:
            if is_500_5000:
                t_qty_sum = p_data.drop_duplicates(subset=['Tx_Key'])['Target Qty'].sum()
                q_gram_sum = p_data['Qty'].sum()
                satuan_target = p_data['Target Unit'].iloc[0] if 'Target Unit' in p_data.columns else ""
                satuan = p_data['Unit'].iloc[0] if 'Unit' in p_data.columns else ""
            elif is_softcone:
                t_qty_sum = p_data['Target Qty'].sum()
                q_gram_sum = t_qty_sum
                satuan_target = "GR"
                satuan = "GR"
            else:
                t_qty_sum = p_data.drop_duplicates(subset=['Tx_Key'])['Tx_Target_Qty_GR'].sum()
                q_gram_sum = t_qty_sum
                satuan_target = "GR"
                satuan = "GR"

            sheet_summary_rows.append({
                'DIVISI': gudang_name,
                'MERK': merk_label,
                'KODE PRODUK': str(kp) if pd.notna(kp) and str(kp).lower() not in ['nan', 'none'] else "",
                'NAMA PRODUK': str(np) if pd.notna(np) and str(np).lower() not in ['nan', 'none'] else "",
                'SATUAN TARGET': satuan_target,
                'QTY TARGET': t_qty_sum,
                'SATUAN': satuan,
                'QTY GRAM': q_gram_sum,
                'Sheet_Link': final_sheet_name
            })
        bucket_summary_groups.append(sheet_summary_rows)

    return master_sheet_name, bucket_summary_groups

def generate_excel_report(df_gabungan, df_indikator):
    output = io.BytesIO()
    wb = Workbook()
    wb.remove(wb.active)

    if 'Helper_Group' not in df_gabungan.columns:
        helper_col = find_helper_to_col(df_gabungan)
        if helper_col is not None:
            df_gabungan['Helper_Group'] = df_gabungan[helper_col].apply(classify_helper_to)
        else:
            df_gabungan['Helper_Group'] = 'UTAMA'

    ws_summary = wb.create_sheet(title="Summary", index=0)
    master_idx_ref = [1]

    kolom_total = 'Total Harga' if 'Total Harga' in df_gabungan.columns else 'Total'
    summary_headers = ['DIVISI', 'MERK', 'KODE PRODUK', 'NAMA PRODUK', 'SATUAN TARGET', 'QTY TARGET', 'SATUAN', 'QTY GRAM']
    current_start_col_summary = 1
    summary_blocks = {}

    gudang_list = df_gabungan['Gudang'].dropna().unique().tolist() if 'Gudang' in df_gabungan.columns else [None]
    for gudang in gudang_list:
        gudang_name = str(gudang)
        gudang_df = df_gabungan[df_gabungan['Gudang'] == gudang] if gudang is not None else df_gabungan
        col_letter_summary = get_column_letter(current_start_col_summary)

        blocks_for_gudang = {}
        for helper_group, title_suffix in [('UTAMA', ''), ('TO', ' - TO'), ('RETUR', ' - RETUR')]:
            sub_df = gudang_df[gudang_df['Helper_Group'] == helper_group]
            master_link, sheet_groups = process_helper_bucket(
                wb=wb,
                df_bucket=sub_df,
                helper_group=helper_group,
                df_indikator=df_indikator,
                kolom_total=kolom_total,
                summary_headers=summary_headers,
                col_letter_summary=col_letter_summary,
                master_idx_ref=master_idx_ref
            )
            if master_link and sheet_groups:
                blocks_for_gudang[helper_group] = {
                    'helper_group': helper_group,
                    'title': f"REKAP - {gudang_name}{title_suffix}",
                    'master_link': master_link,
                    'sheet_groups': sheet_groups,
                    'row_count': sum(len(g) for g in sheet_groups)
                }

        if blocks_for_gudang:
            summary_blocks[gudang_name] = blocks_for_gudang
            current_start_col_summary += len(summary_headers) + 2

    # Hitung baris awal (judul) hanya untuk TO (sejajar antar gudang yang punya TO / RETUR).
    # RETUR tidak diselaraskan lintas gudang — langsung 3 baris kosong di bawah tabel sebelumnya di gudang itu sendiri.
    tier_starts = {'UTAMA': 1}
    tier_order = ['UTAMA', 'TO', 'RETUR']

    prev_total_rows_for_to = []
    for g_blocks in summary_blocks.values():
        if ('TO' in g_blocks or 'RETUR' in g_blocks) and 'UTAMA' in g_blocks:
            total_row_utama = tier_starts['UTAMA'] + 2 + g_blocks['UTAMA']['row_count']
            prev_total_rows_for_to.append(total_row_utama)

    if prev_total_rows_for_to:
        tier_starts['TO'] = max(prev_total_rows_for_to) + 4
    else:
        any_utama_totals = [
            tier_starts['UTAMA'] + 2 + g_blocks['UTAMA']['row_count']
            for g_blocks in summary_blocks.values()
            if 'UTAMA' in g_blocks
        ]
        tier_starts['TO'] = (max(any_utama_totals) + 4) if any_utama_totals else 1

    current_start_col = 1

    for gudang_name, blocks_dict in summary_blocks.items():
        last_total_row_in_gudang = None

        for tier_name in tier_order:
            if tier_name not in blocks_dict:
                continue
            blk = blocks_dict[tier_name]

            if tier_name in ('UTAMA', 'TO'):
                title_row = tier_starts[tier_name]
            else:
                title_row = (last_total_row_in_gudang + 4) if last_total_row_in_gudang else 1

            header_row = title_row + 1
            data_start_row = title_row + 2

            cell_title = ws_summary.cell(row=title_row, column=current_start_col, value=blk['title'])
            if blk['master_link']:
                cell_title.hyperlink = f"#'{blk['master_link']}'!A1"
            cell_title.font = Font(bold=True, color="0563C1", underline="single")

            for i, h in enumerate(summary_headers):
                c = ws_summary.cell(row=header_row, column=current_start_col + i, value=h)
                c.font = Font(bold=True, color="FFFFFF")
                c.fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")

            r_cursor = data_start_row
            for sheet_rows in blk['sheet_groups']:
                start_merge_row = r_cursor
                for row_dict in sheet_rows:
                    ws_summary.cell(row=r_cursor, column=current_start_col, value=row_dict['DIVISI'])

                    c_merk = ws_summary.cell(row=r_cursor, column=current_start_col + 1, value=row_dict['MERK'])
                    c_merk.hyperlink = f"#'{row_dict['Sheet_Link']}'!A1"
                    c_merk.font = Font(color="0563C1", underline="single")

                    ws_summary.cell(row=r_cursor, column=current_start_col + 2, value=row_dict['KODE PRODUK'])
                    ws_summary.cell(row=r_cursor, column=current_start_col + 3, value=row_dict['NAMA PRODUK'])
                    ws_summary.cell(row=r_cursor, column=current_start_col + 4, value=row_dict['SATUAN TARGET'])
                    ws_summary.cell(row=r_cursor, column=current_start_col + 5, value=row_dict['QTY TARGET'])
                    ws_summary.cell(row=r_cursor, column=current_start_col + 6, value=row_dict['SATUAN'])
                    ws_summary.cell(row=r_cursor, column=current_start_col + 7, value=row_dict['QTY GRAM'])
                    r_cursor += 1

                end_merge_row = r_cursor - 1
                if end_merge_row > start_merge_row:
                    ws_summary.merge_cells(start_row=start_merge_row, start_column=current_start_col, end_row=end_merge_row, end_column=current_start_col)
                    ws_summary.merge_cells(start_row=start_merge_row, start_column=current_start_col + 1, end_row=end_merge_row, end_column=current_start_col + 1)
                    ws_summary.cell(row=start_merge_row, column=current_start_col).alignment = Alignment(horizontal='left', vertical='top')
                    ws_summary.cell(row=start_merge_row, column=current_start_col + 1).alignment = Alignment(horizontal='left', vertical='top')

            end_row_block = r_cursor - 1
            apply_table_formatting_and_totals(ws_summary, header_row, end_row_block, current_start_col, summary_headers)
            last_total_row_in_gudang = end_row_block + 1

        current_start_col += len(summary_headers) + 2

    autofit_columns(ws_summary)
    wb.save(output)
    return output.getvalue()

# ==========================================
# UI STREAMLIT
# ==========================================
st.markdown("<p style='text-align: center; color: #b2ebf2; margin-bottom: 30px;'>⚙️ SISTEM PENGELOLAAN DETAIL PRODUK DATA HASIL PRODUKSI</p>", unsafe_allow_html=True)

col1, col2 = st.columns(2)
with col1:
    uploaded_files = st.file_uploader("📂 MASTER DATA HASIL PRODUKSI (.xlsx)", type=['xlsx'], accept_multiple_files=True)
with col2:
    indicator_file = st.file_uploader("🎯 INDIKATOR PENGELOMPOKKAN 500 & 5000 (Opsional)", type=['xlsx'])

if 'processed_excel' not in st.session_state:
    st.session_state['processed_excel'] = None
if 'files_signature' not in st.session_state:
    st.session_state['files_signature'] = None

current_signature = (
    tuple((f.name, f.size) for f in uploaded_files) if uploaded_files else None,
    (indicator_file.name, indicator_file.size) if indicator_file is not None else None
)

if st.session_state['files_signature'] != current_signature:
    st.session_state['files_signature'] = current_signature
    st.session_state['processed_excel'] = None

if uploaded_files:
    indikator_info = f"File Indikator: {indicator_file.name}" if indicator_file is not None else "File Indikator: Tidak diunggah (Opsional)"
    st.info(f"✅ READY UNTUK DIPROSES — {len(uploaded_files)} file Master berhasil diunggah | {indikator_info}. Klik tombol di bawah untuk memulai proses.")

    if st.button("🚀 PROSES DATA", use_container_width=True):
        with st.spinner(f"🔄 Memproses {len(uploaded_files)} file data... Mohon tunggu sebentar."):
            try:
                df_indikator = None
                if indicator_file is not None:
                    df_indikator = pd.read_excel(indicator_file)

                list_df_bersih = []
                all_cols_ordered = []

                for idx_file, file in enumerate(uploaded_files):
                    df_bersih = clean_single_file(file, idx_file)
                    list_df_bersih.append(df_bersih)
                    for c in df_bersih.columns:
                        if c not in all_cols_ordered:
                            all_cols_ordered.append(c)

                df_gabungan = pd.concat(list_df_bersih, ignore_index=True)
                df_gabungan = df_gabungan.reindex(columns=all_cols_ordered)

                st.session_state['processed_excel'] = generate_excel_report(df_gabungan, df_indikator)
            except Exception as e:
                st.session_state['processed_excel'] = None
                st.error(f"❌ Terjadi kesalahan saat memproses data: {e}")

    if st.session_state['processed_excel'] is not None:
        st.success("✅ Proses selesai! Data berhasil dinormalisasi, digabungkan, dan siap diunduh.")
        st.download_button(
            label="⬇️ UNDUH LAPORAN HASIL REKAP",
            data=st.session_state['processed_excel'],
            file_name="Laporan_Rekap_Detail_Bulanan.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        )
Kode program app.py yang sudah diperbaiki untuk kasus one-to-many sudah saya siapkan dan diverifikasi sintaksnya.

Perbaikan Utama di clean_single_file() & Rekap
Kunci transaksi anti-tabrakan (Tx_Key): Menggabungkan file_idx + Kode (setelah ffill() per file) agar transaksi dengan nomor Kode yang sama antar file tidak saling tertimpa.

Target Unit per transaksi: Target Unit di-ffill().bfill() per Tx_Key sebelum konversi KG -> GR (untuk DYEING|LAB|RND), jadi konversi tetap jalan meski baris item benang bukan di baris awal.

Ambil Tx_Target_Qty_GR sebelum filter Kode Item: Mengambil nilai Target Qty > 0 pertama di dalam kelompok Tx_Key, lalu pada tabel rekap kanan sheet detail & Summary dihitung dengan drop_duplicates(subset=['Tx_Key']) (kolom Target Qty di sheet Master tetap tidak di-ffill()).

Potongan Kode Inti yang Diperbaiki
Python
    # Kunci transaksi utama berbasis file_idx + kolom 'Kode' (menghindari tabrakan antar file)
    if 'Kode' in df.columns:
        kode_filled = (
            df['Kode']
            .replace(r'^\s*$', pd.NA, regex=True)
            .replace({'nan': pd.NA, 'None': pd.NA, 'none': pd.NA, 'NaN': pd.NA})
            .ffill()
        )
        df['Tx_Key'] = kode_filled.where(kode_filled.notna(), df['Tx_ID']).astype(str).str.strip()
        df['Tx_Key'] = str(file_idx) + "::" + df['Tx_Key']
    else:
        df['Tx_Key'] = df['Tx_ID'].astype(str)

    kolom_angka = ['Target Qty', 'Qty', 'Total', 'Total Harga', 'Harga', 'Berat Netto', 'Berat Netto (Gram)']
    for col in kolom_angka:
        if col in df.columns:
            df[col] = df[col].apply(parse_number)

    # Hitung Target Qty (GR) di level transaksi SEBELUM filter Kode Item
    if 'Target Qty' in df.columns:
        t_qty = df['Target Qty'].copy()
        if 'Target Unit' in df.columns and 'Gudang' in df.columns:
            t_unit = (
                df['Target Unit']
                .replace(r'^\s*$', pd.NA, regex=True)
                .replace({'nan': pd.NA, 'None': pd.NA, 'none': pd.NA, 'NaN': pd.NA})
                .groupby(df['Tx_Key'])
                .ffill()
                .bfill()
            )
            is_dye_lab = df['Gudang'].astype(str).str.upper().str.contains('DYEING|LAB|RND', regex=True)
            is_kg = t_unit.astype(str).str.upper().str.strip() == 'KG'
            t_qty = t_qty.where(~(is_dye_lab & is_kg), t_qty * 1000)

        df['_tmp_tqty_gr'] = t_qty.where(t_qty > 0)
        df['Tx_Target_Qty_GR'] = df.groupby('Tx_Key')['_tmp_tqty_gr'].transform('first').fillna(0.0)
        df.drop(columns=['_tmp_tqty_gr'], inplace=True)
    else:
        df['Tx_Target_Qty_GR'] = 0.0
