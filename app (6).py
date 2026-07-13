"""
Input Analyzation Dashboard
============================
Streamlit app implementing:
  - Country dropdown (SG / MY / PH)
  - Per-country file upload buttons
  - Generate Output button
  - Full processing pipeline -> "Input Analyzation" workbook
    (Input Analyzation sheet + Input sheet)

Run:
    streamlit run app.py

NOTE: MY logic (column names, matching keys, status rules) has been
verified against real MY sample files. SG and PH logic is implemented
per the written spec but has NOT been verified against real SG/PH
files (none were provided) - column names for SG/PH source files are
best-effort guesses based on the spec and should be checked against
your actual files before trusting the output.
"""

import io
import re
import zipfile
import datetime as dt
import os

import pandas as pd
import streamlit as st
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

st.set_page_config(page_title="Input Analyzation", layout="wide")
pd.set_option('mode.chained_assignment', None)

# =====================================================================
# CONSTANTS
# =====================================================================

TODAY = dt.date.today()
CUR_YEAR = TODAY.year
CUR_MONTH = TODAY.month
if CUR_MONTH == 12:
    END_OF_MONTH = dt.date(CUR_YEAR, 12, 31)
else:
    END_OF_MONTH = dt.date(CUR_YEAR, CUR_MONTH + 1, 1) - dt.timedelta(days=1)

DUAL_SIZE_CONVERT = {
    '46240': '6-8', '46335': '9-11', '41974': '1-12', '46054': '6-8', '46178': '9-11',
    '46115': '6-8', '46145': '9-11', '46065': '6-8', '46366': '9-11', '46364': '9-11',
}
APPAREL_DUAL_SKIP = {
    'S/M', 'L/XL', 'M/L', 'XXS/S', 'XS/S', 'S/S', 'M/S', 'L/S', 'XL/S', 'XXL/S', 'XXS/L', 'XS/L',
    'S/L', 'L/L', 'XL/L', 'XXL/L', '8/S', '10/S', '12/S', '14/S', '16/S', '18/S', '6/L', '8/L',
    '10/L', '12/L', '14/L', '16/L', '18/L', '6/S',
}
SOCKS_VALID = {'2.5-5', '6-8', '9-11'}
INVALID_SIZES = {
    '12-2', '1-12', '10-11', '9-11.5', '12-1.5', '12-1½', '9-1.5', '1-2', '5-6', '3-4', '3-5',
    '10-12', '8-12',
}

HEADERS_SG_PH = ['Color No', 'EAN', 'Shopee & Lazada Launch Dates', 'TikTok & Zalora Launch Dates',
                 'Lazada', 'Shopee', 'Zalora', 'Quantity', 'Lazada Status', 'Shopee Status', 'Zalora Status']

HEADERS_MY = ['Color No', 'EAN', 'Shopee & Lazada Launch Dates', 'TikTok & Zalora Launch Dates',
              'Lazada', 'Shopee', 'Zalora', 'TikTok', 'Quantity', 'Lazada Status', 'Shopee Status',
              'Zalora Status', 'TikTok Status']

# =====================================================================
# GENERIC HELPERS
# =====================================================================

def norm(s):
    if pd.isna(s):
        return ''
    return str(s).strip().upper()


def _is_blank_val(v):
    """True for NaN/None and for empty/whitespace-only strings."""
    if pd.isna(v):
        return True
    if isinstance(v, str) and v.strip() == '':
        return True
    return False


def blank(v):
    return _is_blank_val(v)


def insert_underscore(style):
    s = str(style).strip()
    if len(s) < 2:
        return s
    return s[:-2] + '_' + s[-2:]


def parse_launch_year(v):
    if _is_blank_val(v):
        return None
    if isinstance(v, (dt.datetime, dt.date)):
        return v.year
    if isinstance(v, str):
        try:
            return pd.to_datetime(v.strip(), errors='raise').year
        except Exception:
            return None
    return None


def is_future(v, end_of_month):
    if _is_blank_val(v):
        return False
    if isinstance(v, (dt.datetime, dt.date)):
        vv = v.date() if isinstance(v, dt.datetime) else v
        return vv > end_of_month
    if isinstance(v, str):
        try:
            return pd.to_datetime(v.strip(), errors='raise').date() > end_of_month
        except Exception:
            return False
    return False


def raw_or_blank(v):
    return '' if _is_blank_val(v) else v


def is_csv_bytes(file_bytes, filename=None):
    if filename and filename.lower().endswith('.csv'):
        return True
    if filename and filename.lower().endswith(('.xlsx', '.xls', '.xlsm')):
        return False
    # fallback: xlsx/xls files are zip/OLE binaries; csv is plain text
    head = file_bytes[:4]
    if head[:2] == b'PK' or head[:4] == b'\xd0\xcf\x11\xe0':
        return False
    return True


def read_table_safe(file_bytes, sheet_name=0, header=0, skiprows=None, dtype=None, filename=None):
    """
    Reads .xlsx/.xls/.xlsm via pandas (openpyxl, fallback calamine) or .csv via
    pandas.read_csv. sheet_name is ignored for CSV inputs (CSV has one table).

    keep_default_na=False / na_values=[] is critical: pandas' default Excel/CSV
    reading treats strings like 'NA', 'N/A', 'NULL', 'None' as missing-value
    sentinels and silently converts them to NaN. Launch date columns in these
    source files legitimately use 'NA' and 'HARD NO' as literal text values that
    must be preserved exactly as stored - not blanked out.
    """
    if is_csv_bytes(file_bytes, filename):
        try:
            return pd.read_csv(io.BytesIO(file_bytes), header=header, skiprows=skiprows,
                                dtype=dtype, encoding='utf-8-sig',
                                keep_default_na=False, na_values=[])
        except UnicodeDecodeError:
            return pd.read_csv(io.BytesIO(file_bytes), header=header, skiprows=skiprows,
                                dtype=dtype, encoding='latin1',
                                keep_default_na=False, na_values=[])
    try:
        return pd.read_excel(io.BytesIO(file_bytes), sheet_name=sheet_name, header=header,
                              skiprows=skiprows, dtype=dtype,
                              keep_default_na=False, na_values=[])
    except Exception:
        return pd.read_excel(io.BytesIO(file_bytes), sheet_name=sheet_name, header=header,
                              skiprows=skiprows, dtype=dtype, engine='calamine',
                              keep_default_na=False, na_values=[])


# kept for backward compatibility with earlier call sites
def read_excel_safe(file_bytes, sheet_name=0, header=0, skiprows=None, dtype=None, filename=None):
    return read_table_safe(file_bytes, sheet_name=sheet_name, header=header,
                            skiprows=skiprows, dtype=dtype, filename=filename)


# =====================================================================
# STEP 1 - CONTENT FILE
# =====================================================================

def load_content(file_bytes, filename=None):
    content = read_excel_safe(file_bytes, sheet_name='Sheet1', dtype=str, filename=filename)
    slim = content[['Color No', 'EAN', 'Print Size Code (UK)', 'Product Division', 'Article Type',
                     'Regional Display Name (English)', 'Long Description (English)']].copy()
    slim['Color No'] = slim['Color No'].astype(str).str.strip()
    slim['EAN'] = slim['EAN'].astype(str).str.strip()
    slim['_key'] = slim['Color No'].apply(norm)
    slim = slim.drop_duplicates(subset=['Color No', 'EAN']).reset_index(drop=True)
    return content, slim


# =====================================================================
# STEP 2 - ECOM DATA
# =====================================================================

def load_ecom(file_bytes, country, filename=None):
    """
    country: 'MY' -> sheet 'MY', header row 4, match key Style#
             'SG' -> sheet 'SG', header row 4, match key Style#
             'PH' -> sheet 'Sheet1', header row 3, match key 'PIM Article#'
    Column layout verified for MY and PH against real sample files.
    SG is assumed analogous to MY - adjust sheet/column names below if
    your SG ecom file differs.
    """
    if country == 'MY':
        ecom = read_excel_safe(file_bytes, sheet_name='MY', header=3, filename=filename)
        ecom = ecom[['Style#', 'Shopee & Lazada Launch Dates', 'Tiktok & Zalora Launch Dates',
                     'Lazada', 'Shopee', 'Zalora MP', 'TIKTOK', 'MY RRP']].copy()
        ecom.columns = ['MatchKey', 'SL_Launch', 'TZ_Launch', 'Lazada', 'Shopee', 'Zalora', 'TikTok', 'RRP']
    elif country == 'SG':
        # verified against real zeCOM_Tracking_File_26_06.xlsx, sheet 'SG', header row 4
        ecom_raw = read_excel_safe(file_bytes, sheet_name='SG', header=3, filename=filename)
        # 'SG RRP' repeats multiple times (discount tiers) - keep only the first occurrence
        ecom_raw = ecom_raw.loc[:, ~ecom_raw.columns.duplicated()]
        ecom = ecom_raw.rename(columns={
            'STYLE#': 'MatchKey',
            'Shopee & Lazada Launch Dates': 'SL_Launch',
            'TikTok & Zalora Launch Dates': 'TZ_Launch',
            'Lazada': 'Lazada',
            'Shopee': 'Shopee',
            'Zalora': 'Zalora',
            'SG RRP': 'RRP',
        })
        keep = ['MatchKey', 'SL_Launch', 'TZ_Launch', 'Lazada', 'Shopee', 'Zalora', 'RRP']
        ecom = ecom[[c for c in keep if c in ecom.columns]].copy()
    else:  # PH - verified against real 6_25_26_eCom_Tracking_File.xlsx
        # Single sheet named 'Sheet1' with header on row 3 (0-indexed 2).
        ecom_raw = read_excel_safe(file_bytes, sheet_name='Sheet1', header=2, filename=filename)
        # 'PH EC RRP' repeats multiple times across the sheet (discount tiers) -
        # keep only the first occurrence, which is the base RRP column.
        ecom_raw = ecom_raw.loc[:, ~ecom_raw.columns.duplicated()]
        ecom = ecom_raw.rename(columns={
            'PIM Article#': 'MatchKey',
            'Shopee & Lazada Launch Dates': 'SL_Launch',
            'TikTok & Zalora Launch Dates': 'TZ_Launch',
            'LAZADA': 'Lazada',
            'SHOPEE': 'Shopee',
            'ZALORA': 'Zalora',
            'PH EC RRP': 'RRP',
        })
        keep = ['MatchKey', 'SL_Launch', 'TZ_Launch', 'Lazada', 'Shopee', 'Zalora', 'RRP']
        ecom = ecom[[c for c in keep if c in ecom.columns]].copy()

    ecom['MatchKey'] = ecom['MatchKey'].astype(str).str.strip()
    ecom['_key'] = ecom['MatchKey'].apply(norm)
    return ecom.drop_duplicates(subset=['_key'], keep='first').reset_index(drop=True)


# =====================================================================
# STEP 3 - QUANTITY
# =====================================================================

def load_quantity(file_bytes, country, filename=None):
    if country == 'MY':
        inv = read_excel_safe(file_bytes, sheet_name='Sheet1', dtype=str, filename=filename)
        inv['QtyAvailable'] = pd.to_numeric(inv['QtyAvailable'], errors='coerce').fillna(0)
        inv['ModKey'] = inv['Style'].apply(insert_underscore)
        inv['_key'] = inv['ModKey'].apply(norm)
        qty = inv.groupby('_key', as_index=False)['QtyAvailable'].sum()
        qty.columns = ['_key', 'Total_Qty']
    elif country == 'SG':
        # Column A of the inventory sheet holds pipe-delimited text using both
        # '|' and '||' as delimiters (treated the same - one or more pipes = one
        # delimiter). Split into Article, EAN, QTY. Article is kept as text (no
        # leading/trailing zeros stripped) and gets the same underscore-before-
        # last-2-digits treatment as MY's Style, e.g. 68581516 -> 685815_16.
        if is_csv_bytes(file_bytes, filename):
            raw = pd.read_csv(io.BytesIO(file_bytes), header=None, dtype=str,
                               encoding='utf-8-sig', keep_default_na=False, na_values=[])
        else:
            try:
                raw = pd.read_excel(io.BytesIO(file_bytes), sheet_name=0, header=None,
                                     dtype=str, keep_default_na=False, na_values=[])
            except Exception:
                raw = pd.read_excel(io.BytesIO(file_bytes), sheet_name=0, header=None,
                                     dtype=str, engine='calamine',
                                     keep_default_na=False, na_values=[])

        col_a = raw.iloc[:, 0].astype(str)
        split_vals = col_a.apply(lambda v: [p.strip() for p in re.split(r'\|{1,2}', v)])
        valid = split_vals[split_vals.apply(len) == 3]
        inv = pd.DataFrame(valid.tolist(), columns=['Article', 'EAN', 'QTY'])
        # drop the header row if the split text row itself was "Article|EAN|QTY"
        inv = inv[~inv['Article'].str.strip().str.lower().eq('article')]

        inv['QTY'] = pd.to_numeric(inv['QTY'], errors='coerce').fillna(0)
        inv['ModKey'] = inv['Article'].apply(insert_underscore)
        inv['_key'] = inv['ModKey'].apply(norm)
        qty = inv.groupby('_key', as_index=False)['QTY'].sum()
        qty.columns = ['_key', 'Total_Qty']
    else:  # PH - match Inventory EAN to Content EAN, group by Color No
        inv = read_excel_safe(file_bytes, sheet_name='Sheet1', dtype=str, filename=filename)
        inv['Avail_Qty'] = pd.to_numeric(inv['Avail_Qty'], errors='coerce').fillna(0)
        inv['EAN'] = inv['EAN'].astype(str).str.strip()
        inv['_ean_key'] = inv['EAN'].str.upper()
        qty = inv  # returned raw; grouping by Color No happens after EAN->ColorNo join
    return qty


def ph_quantity_by_colorno(inv_qty_df, content_slim):
    merged = inv_qty_df.merge(
        content_slim[['EAN', 'Color No']].rename(columns={'EAN': '_ean_key'}),
        on='_ean_key', how='left'
    )
    grouped = merged.dropna(subset=['Color No']).groupby('Color No', as_index=False)['Avail_Qty'].sum()
    grouped['_key'] = grouped['Color No'].apply(norm)
    grouped = grouped.rename(columns={'Avail_Qty': 'Total_Qty'})
    return grouped[['_key', 'Total_Qty']]


# =====================================================================
# STEP 4 - SHOPEE MASS UPDATE ZIP
# =====================================================================

def _read_shopee_sheet(raw, filename=None):
    """Read a single Shopee mass-update file (xlsx or csv) with header on row 3."""
    if is_csv_bytes(raw, filename):
        try:
            df = pd.read_csv(io.BytesIO(raw), header=2, encoding='utf-8-sig')
        except UnicodeDecodeError:
            df = pd.read_csv(io.BytesIO(raw), header=2, encoding='latin1')
    else:
        try:
            df = pd.read_excel(io.BytesIO(raw), sheet_name='Sheet1', header=2, engine='calamine')
        except Exception:
            df = pd.read_excel(io.BytesIO(raw), sheet_name='Sheet1', header=2)
    return df


def load_shopee_zip(file_bytes, filename=None):
    """
    Accepts either:
      - a ZIP archive containing multiple Shopee mass-update xlsx/csv files, or
      - a single xlsx/csv Shopee mass-update file directly.
    """
    shopee_frames = []

    is_zip = False
    if filename and filename.lower().endswith('.zip'):
        is_zip = True
    elif filename and filename.lower().endswith(('.xlsx', '.xls', '.xlsm', '.csv')):
        is_zip = False
    else:
        try:
            is_zip = zipfile.is_zipfile(io.BytesIO(file_bytes))
        except Exception:
            is_zip = False

    if is_zip:
        with zipfile.ZipFile(io.BytesIO(file_bytes)) as z:
            names = sorted(
                [n for n in z.namelist() if n.lower().endswith(('.xlsx', '.csv'))],
                key=lambda x: int(re.sub(r'\D', '', os.path.basename(x)) or 0)
            )
            for n in names:
                raw = z.read(n)
                df = _read_shopee_sheet(raw, filename=n)
                df = df.iloc[1:].reset_index(drop=True)
                df = df.dropna(subset=['Product ID'])
                shopee_frames.append(df[['Product ID', 'Parent SKU', 'SKU']])
    else:
        df = _read_shopee_sheet(file_bytes, filename=filename)
        df = df.iloc[1:].reset_index(drop=True)
        df = df.dropna(subset=['Product ID'])
        shopee_frames.append(df[['Product ID', 'Parent SKU', 'SKU']])

    shopee = pd.concat(shopee_frames, ignore_index=True)
    shopee['SKU'] = shopee['SKU'].astype(str).str.replace(r'\.0$', '', regex=True)
    shopee['Parent SKU'] = shopee['Parent SKU'].astype(str)

    def resolve_sku(row):
        sku = row['SKU']
        if sku in ('nan', 'None', '') or pd.isna(row['SKU']):
            return row['Parent SKU']
        return sku

    shopee['EAN'] = shopee.apply(resolve_sku, axis=1).astype(str).str.strip()
    shopee['_key'] = shopee['EAN'].str.upper().str.strip()
    shopee['Product ID'] = shopee['Product ID'].astype(str).str.replace(r'\.0$', '', regex=True)
    shopee = shopee.drop_duplicates(subset=['_key']).reset_index(drop=True)
    return shopee[shopee['_key'].str.len() > 0][['_key', 'Product ID']]


# =====================================================================
# MARKETPLACE REPORTS
# =====================================================================

def load_lazada(file_bytes, filename=None):
    laz = read_excel_safe(file_bytes, sheet_name='template', header=0, skiprows=[1, 2, 3], filename=filename)
    laz = laz[['Product ID', 'SellerSKU']].copy()
    laz['SellerSKU'] = laz['SellerSKU'].astype(str).str.replace(r'\.0$', '', regex=True).str.strip()
    laz['Product ID'] = laz['Product ID'].astype(str).str.replace(r'\.0$', '', regex=True)
    laz['_key'] = laz['SellerSKU'].str.upper()
    laz = laz.drop_duplicates(subset=['_key']).reset_index(drop=True)
    return laz[laz['_key'].str.len() > 0][['_key', 'Product ID']]


def load_zalora(file_bytes, filename=None):
    zal = read_excel_safe(file_bytes, sheet_name='ProductStatuses', filename=filename)
    zal = zal[['SellerSku', 'ShopSku']].copy()
    zal['SellerSku'] = zal['SellerSku'].astype(str).str.replace(r'\.0$', '', regex=True).str.strip()
    zal['_key'] = zal['SellerSku'].str.upper()
    zal = zal.drop_duplicates(subset=['_key']).reset_index(drop=True)
    zal = zal[zal['_key'].str.len() > 0]
    zal['EAN_Found'] = True
    return zal[['_key', 'ShopSku', 'EAN_Found']]


def load_tiktok_one(file_bytes, filename=None):
    df = read_excel_safe(file_bytes, sheet_name='Template', header=0, skiprows=[1, 2, 3], filename=filename)
    df = df.iloc[1:].reset_index(drop=True)
    df = df[['product_id', 'seller_sku']].copy()
    df['seller_sku'] = df['seller_sku'].astype(str).str.replace(r'\.0$', '', regex=True).str.strip()
    df['product_id'] = df['product_id'].astype(str).str.replace(r'\.0$', '', regex=True)
    df['_key'] = df['seller_sku'].str.upper()
    return df.dropna(subset=['seller_sku'])


def load_tiktok(active_bytes, inactive_bytes, active_filename=None, inactive_filename=None):
    tt_active = load_tiktok_one(active_bytes, filename=active_filename)
    tt_inactive = load_tiktok_one(inactive_bytes, filename=inactive_filename)
    tt_all = pd.concat([tt_active, tt_inactive], ignore_index=True)
    tt_all = tt_all.drop_duplicates(subset=['_key']).reset_index(drop=True)
    return tt_all[tt_all['_key'].str.len() > 0][['_key', 'product_id']]


# =====================================================================
# STEP 5 - STATUS VALIDATION
# =====================================================================

def status_generic(mp_value, product_id, launch_date_val, qty_val):
    pid_exists = pd.notna(product_id) and str(product_id).strip() not in ('', 'nan')
    if pid_exists:
        return str(product_id).strip()
    mp_norm = norm(mp_value)
    if mp_norm in ('NO', 'OFF'):
        return mp_value if pd.notna(mp_value) else ''
    if is_future(launch_date_val, END_OF_MONTH):
        return 'Future Launch'
    yr = parse_launch_year(launch_date_val)
    if yr is not None and yr < CUR_YEAR and (pd.isna(qty_val) or qty_val == 0):
        return 'No Stock Listing'
    return 'To List'


def status_zalora(mp_value, ean_found, shopsku, launch_date_val, qty_val):
    """
    6-step Zalora status logic:
      1&2. EAN listed in Zalora SC Report -> ShopSKU if present, else 'QC Pending/Rejection'
           (applies regardless of the ecom YES/NO/OFF value)
      3.   EAN not listed AND ecom value is NO/OFF -> retain NO/OFF as-is
      4.   Future Launch (only reached for YES-not-found or blank ecom value)
      5.   No Stock Listing
      6.   To List
    """
    if ean_found:
        shop_exists = pd.notna(shopsku) and str(shopsku).strip() not in ('', 'nan')
        if shop_exists:
            return str(shopsku).strip()
        else:
            return 'QC Pending/Rejection'

    mp_norm = norm(mp_value)
    if mp_norm in ('NO', 'OFF'):
        return mp_value if pd.notna(mp_value) else ''

    if is_future(launch_date_val, END_OF_MONTH):
        return 'Future Launch'

    yr = parse_launch_year(launch_date_val)
    if yr is not None and yr < CUR_YEAR and (pd.isna(qty_val) or qty_val == 0):
        return 'No Stock Listing'

    return 'To List'


def build_input_analyzation(content_slim, ecom, qty, shopee, lazada, zalora, tiktok, country):
    base = content_slim.merge(ecom, on='_key', how='left', suffixes=('', '_ecom'))
    base = base.merge(qty, on='_key', how='left')
    base['Total_Qty'] = base['Total_Qty'].fillna(0)

    base['_ean_key'] = base['EAN'].astype(str).str.strip().str.upper()
    base = base.merge(shopee.rename(columns={'_key': '_ean_key', 'Product ID': 'Shopee_ProductID'}),
                       on='_ean_key', how='left')
    base = base.merge(lazada.rename(columns={'_key': '_ean_key', 'Product ID': 'Lazada_ProductID'}),
                       on='_ean_key', how='left')
    base = base.merge(zalora.rename(columns={'_key': '_ean_key', 'ShopSku': 'Zalora_ShopSKU'}),
                       on='_ean_key', how='left')
    base['EAN_Found'] = base['EAN_Found'].fillna(False)
    if country == 'MY':
        base = base.merge(tiktok.rename(columns={'_key': '_ean_key', 'product_id': 'TikTok_ProductID'}),
                           on='_ean_key', how='left')

    lz_status, sp_status, za_status, tk_status = [], [], [], []
    for _, r in base.iterrows():
        qv = r['Total_Qty']
        sl_launch, tz_launch = r.get('SL_Launch'), r.get('TZ_Launch')
        lz_status.append(status_generic(r.get('Lazada'), r.get('Lazada_ProductID'), sl_launch, qv))
        sp_status.append(status_generic(r.get('Shopee'), r.get('Shopee_ProductID'), sl_launch, qv))
        za_status.append(status_zalora(r.get('Zalora'), r.get('EAN_Found'), r.get('Zalora_ShopSKU'), tz_launch, qv))
        if country == 'MY':
            tk_status.append(status_generic(r.get('TikTok'), r.get('TikTok_ProductID'), tz_launch, qv))

    base['Lazada Status'] = lz_status
    base['Shopee Status'] = sp_status
    base['Zalora Status'] = za_status
    if country == 'MY':
        base['TikTok Status'] = tk_status

    data = {
        'Color No': base['Color No'],
        'EAN': base['EAN'],
        'Shopee & Lazada Launch Dates': base['SL_Launch'].apply(raw_or_blank),
        'TikTok & Zalora Launch Dates': base['TZ_Launch'].apply(raw_or_blank),
        'Lazada': base['Lazada'].apply(raw_or_blank),
        'Shopee': base['Shopee'].apply(raw_or_blank),
        'Zalora': base['Zalora'].apply(raw_or_blank),
    }
    if country == 'MY':
        data['TikTok'] = base['TikTok'].apply(raw_or_blank)
    data['Quantity'] = base['Total_Qty']
    data['Lazada Status'] = base['Lazada Status']
    data['Shopee Status'] = base['Shopee Status']
    data['Zalora Status'] = base['Zalora Status']
    if country == 'MY':
        data['TikTok Status'] = base['TikTok Status']

    out = pd.DataFrame(data)
    return base, out


# =====================================================================
# STEP 6 - INPUT SHEET (Missing Details)
# =====================================================================

def build_missing(row, rrp_col):
    missing = []
    if blank(row.get('Regional Display Name (English)')):
        missing.append('Title')
    if blank(row.get('Long Description (English)')):
        missing.append('Long Desc')
    size_raw = row.get('Print Size Code (UK)')
    if blank(size_raw) or str(size_raw).strip() == '-':
        missing.append('Size')
    if blank(row.get(rrp_col)):
        missing.append('RRP')

    size_val = '' if blank(size_raw) else str(size_raw).strip()
    size_val_conv = DUAL_SIZE_CONVERT.get(size_val, size_val)

    division = row.get('Product Division') or ''
    article_type = row.get('Article Type') or ''

    extra = []
    if size_val == '' or size_val == '-':
        pass
    elif division.strip().lower() == 'apparel' and size_val in APPAREL_DUAL_SKIP:
        extra.append('Skipped : Dual Size')
    elif 'sock' in article_type.lower():
        if size_val_conv in SOCKS_VALID:
            extra.append('To List')
        else:
            extra.append('To List, Skipped : Invalid Size')
    elif size_val in INVALID_SIZES:
        extra.append('To List, Skipped : Invalid Size')

    base_missing = 'Missing : ' + ', '.join(missing) if missing else ''

    if extra:
        final = base_missing + '; ' + '; '.join(extra) if base_missing else '; '.join(extra)
    else:
        final = base_missing if base_missing else 'To List'

    return final, size_val_conv


def build_input_sheet(base, content_full, country):
    status_cols = ['Lazada Status', 'Shopee Status', 'Zalora Status'] + (['TikTok Status'] if country == 'MY' else [])

    def has_to_list(row):
        return any(pd.notna(row[c]) and 'To List' in str(row[c]) for c in status_cols)

    to_list_rows = base[base.apply(has_to_list, axis=1)].copy()
    to_list_rows = to_list_rows.drop_duplicates(subset=['EAN']).reset_index(drop=True)

    input_df = to_list_rows.merge(
        content_full.drop_duplicates(subset=['EAN']), on='EAN', suffixes=('', '_full'), how='left'
    )

    rrp_col = 'RRP'
    results = input_df.apply(lambda r: build_missing(r, rrp_col), axis=1)
    input_df['Missing Details'] = [r[0] for r in results]
    input_df['Print Size Code (UK)'] = [r[1] for r in results]
    return input_df


# =====================================================================
# FINAL UPDATE + WORKBOOK OUTPUT
# =====================================================================

def apply_final_update(analyz, input_df, country):
    md_by_ean = input_df.set_index('EAN')['Missing Details'].to_dict()
    status_cols = ['Lazada Status', 'Shopee Status', 'Zalora Status'] + (['TikTok Status'] if country == 'MY' else [])

    def apply_row(row):
        md = md_by_ean.get(row['EAN'])
        if md is None:
            return row
        for c in status_cols:
            if pd.notna(row[c]) and str(row[c]).strip() == 'To List':
                row[c] = md
        return row

    return analyz.apply(apply_row, axis=1)


def write_workbook(analyz, input_df, content_file_cols, country):
    wb = Workbook()
    header_font = Font(bold=True, color='FFFFFF', name='Arial')
    header_fill = PatternFill('solid', start_color='2F5496')

    ws1 = wb.active
    ws1.title = 'Input Analyzation'
    headers1 = HEADERS_MY if country == 'MY' else HEADERS_SG_PH
    ws1.append(headers1)
    for cell in ws1[1]:
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal='center')

    for _, r in analyz.iterrows():
        row_vals = []
        for h in headers1:
            v = r[h]
            if isinstance(v, pd.Timestamp):
                v = v.to_pydatetime()
            row_vals.append(v)
        ws1.append(row_vals)

    for i, h in enumerate(headers1, start=1):
        ws1.column_dimensions[get_column_letter(i)].width = max(14, len(h) + 2)
    ws1.freeze_panes = 'A2'

    ws2 = wb.create_sheet('Input')
    final_input_cols = content_file_cols + ['Missing Details']
    ws2.append(final_input_cols)
    for cell in ws2[1]:
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal='center')

    for _, r in input_df.iterrows():
        row_vals = []
        for h in final_input_cols:
            v = r.get(h, '')
            if isinstance(v, pd.Timestamp):
                v = v.to_pydatetime()
            if pd.isna(v):
                v = ''
            row_vals.append(v)
        ws2.append(row_vals)

    for i in range(1, len(final_input_cols) + 1):
        ws2.column_dimensions[get_column_letter(i)].width = 18
    ws2.freeze_panes = 'A2'

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf


# =====================================================================
# MAIN PIPELINE RUNNER
# =====================================================================

def run_pipeline(country, files, filenames=None):
    filenames = filenames or {}
    content_full, content_slim = load_content(files['content'], filename=filenames.get('content'))
    ecom = load_ecom(files['ecom'], country, filename=filenames.get('ecom'))

    if country == 'PH':
        inv_raw = load_quantity(files['inventory'], country, filename=filenames.get('inventory'))
        qty = ph_quantity_by_colorno(inv_raw, content_slim)
    else:
        qty = load_quantity(files['inventory'], country, filename=filenames.get('inventory'))

    shopee = load_shopee_zip(files['shopee_zip'], filename=filenames.get('shopee_zip'))
    lazada = load_lazada(files['lazada'], filename=filenames.get('lazada'))
    zalora = load_zalora(files['zalora'], filename=filenames.get('zalora'))

    tiktok = None
    if country == 'MY':
        tiktok = load_tiktok(files['tiktok_active'], files['tiktok_inactive'],
                              active_filename=filenames.get('tiktok_active'),
                              inactive_filename=filenames.get('tiktok_inactive'))

    base, analyz = build_input_analyzation(content_slim, ecom, qty, shopee, lazada, zalora, tiktok, country)
    input_df = build_input_sheet(base, content_full, country)
    analyz = apply_final_update(analyz, input_df, country)

    content_file_cols = list(content_full.columns)
    workbook_buf = write_workbook(analyz, input_df, content_file_cols, country)
    return workbook_buf, analyz, input_df


# =====================================================================
# STREAMLIT UI
# =====================================================================

st.title("Input Analyzation")

country = st.selectbox("Country", ["SG", "MY", "PH"])

st.subheader("File Upload")

XLSX_CSV_TYPES = ['xlsx', 'xls', 'xlsm', 'csv']
ZIP_XLSX_CSV_TYPES = ['zip', 'xlsx', 'xls', 'xlsm', 'csv']

files = {}
files['content'] = st.file_uploader("Content File", type=XLSX_CSV_TYPES, key='content')
files['ecom'] = st.file_uploader("Ecom (Zecom) File", type=XLSX_CSV_TYPES, key='ecom')
files['inventory'] = st.file_uploader("Inventory File", type=XLSX_CSV_TYPES, key='inventory')
files['lazada'] = st.file_uploader("Lazada SC Report", type=XLSX_CSV_TYPES, key='lazada')
files['shopee_zip'] = st.file_uploader("Shopee SC Report (Mass Update ZIP or file)", type=ZIP_XLSX_CSV_TYPES, key='shopee')
files['zalora'] = st.file_uploader("Zalora SC Report", type=XLSX_CSV_TYPES, key='zalora')

if country == 'MY':
    files['tiktok_active'] = st.file_uploader("TikTok SC Report (Active)", type=XLSX_CSV_TYPES, key='tt_active')
    files['tiktok_inactive'] = st.file_uploader("TikTok SC Report (Inactive)", type=XLSX_CSV_TYPES, key='tt_inactive')

required_keys = ['content', 'ecom', 'inventory', 'lazada', 'shopee_zip', 'zalora']
if country == 'MY':
    required_keys += ['tiktok_active', 'tiktok_inactive']

all_uploaded = all(files.get(k) is not None for k in required_keys)

st.divider()

if st.button("Generate Output", disabled=not all_uploaded, type="primary"):
    start = dt.datetime.now()
    with st.spinner("Processing... this should complete in under 5 minutes"):
        try:
            file_bytes = {k: (files[k].getvalue() if files.get(k) is not None else None) for k in required_keys}
            filenames = {k: (files[k].name if files.get(k) is not None else None) for k in required_keys}
            workbook_buf, analyz, input_df = run_pipeline(country, file_bytes, filenames=filenames)
            elapsed = (dt.datetime.now() - start).total_seconds()

            st.success(f"Done in {elapsed:.1f} seconds. "
                       f"Input Analyzation: {len(analyz)} rows | Input: {len(input_df)} rows")

            st.download_button(
                "Download Input Analyzation Workbook",
                data=workbook_buf,
                file_name=f"Input_Analyzation_{country}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            )

            st.subheader("Preview: Input Analyzation")
            st.dataframe(analyz.head(50))
            st.subheader("Preview: Input")
            st.dataframe(input_df.head(50))

        except Exception as e:
            st.error(f"Processing failed: {e}")
            st.exception(e)
elif not all_uploaded:
    st.info("Upload all required files for the selected country to enable Generate Output.")
