# """
# Power BI ETL Automation Script
# ================================
# Drop new monthly Excel files into the /input_files folder.
# Run this script -- it cleans, transforms, and appends to master_spend.xlsx.
# Power BI will pick up the changes on next refresh.

# Usage:
#     python run_etl.py                        # process all new files in /input_files
#     python run_etl.py --company "CompanyX"   # override company name for all files
#     python run_etl.py --year 2025            # override year if not detectable from filename
#     python run_etl.py --force                # reprocess already-processed files

# Supported ERP formats auto-detected:
#     Format A-23  BrasstElektro/CMS 2024    -- 23+ cols, Period col, vendor at col 21/22
#     Format A-22  BrasstElektro/Schlau 2025 -- 22 cols,  Period col, vendor at col 20/21
#     Format B     Hoffmann/Steiger/Backes/Schlau -- Datum col, finds Lieferant+Summe by name
# """

# import pandas as pd
# import openpyxl
# from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
# import re
# import sys
# import argparse
# import logging
# from pathlib import Path
# from datetime import datetime

# # ── Config ────────────────────────────────────────────────────────────────────
# BASE_DIR = Path(r"D:\JOB\powerbi")
# INPUT_DIR = BASE_DIR / "newfiles"
# MASTER_FILE = BASE_DIR / "master_spend.xlsx"
# LOG_FILE = BASE_DIR / "etl_log.txt"
# PROCESSED_LOG = BASE_DIR / "processed_files.txt"    

# MONTH_MAP = {1:"Jan",2:"Feb",3:"Mar",4:"Apr",5:"May",
#             6:"Jun",7:"Jul",8:"Aug",9:"Sep",10:"Oct",11:"Nov",12:"Dec"}

# MASTER_COLUMNS = [
#     'company', 'manufacturer_name', 'vendor_id', 'year',
#     'month_num', 'month_name', 'net_spend_eur', 'source_tab', 'source_file'
# ]

# # ── Logging (UTF-8 fixes Windows cp1252 encoding error) ──────────────────────
# logging.basicConfig(
#     level=logging.INFO,
#     format="%(asctime)s [%(levelname)s] %(message)s",
#     handlers=[
#         logging.FileHandler(LOG_FILE, encoding='utf-8'),
#         logging.StreamHandler(sys.stdout)
#     ]
# )
# if hasattr(sys.stdout, 'reconfigure'):
#     sys.stdout.reconfigure(encoding='utf-8')

# log = logging.getLogger(__name__)


# # ── Company name detection ────────────────────────────────────────────────────

# def detect_company_from_filename(filename):
#     name = Path(filename).stem.upper()
#     if "BRASST" in name or "ELEKTRO" in name:
#         return "BrasstElektro"
#     if "CMS" in name:
#         return "CMS"
#     if "HOFFMANN" in name:
#         return "Hoffmann"
#     if "SCHLAU" in name:
#         return "Schlau"
#     if "BACKES" in name or "SCHOLZ" in name:
#         return "Backes+Scholz"
#     if "STEIGER" in name:
#         return "Steiger"
#     match = re.search(r'\d{6}_(.+?)_Materialkosten', Path(filename).stem, re.IGNORECASE)
#     if match:
#         return match.group(1).replace("_", " ").strip()
#     return Path(filename).stem.replace("_", " ").strip()


# def extract_year_from_filename(filename):
#     match = re.search(r'20\d{2}', filename)
#     return int(match.group()) if match else datetime.now().year


# # ── ERP Format Detection ──────────────────────────────────────────────────────

# def detect_erp_format(headers, num_cols):
#     """
#     Format A: has 'Period' column (month number 1-12)
#       A-22: 22 cols -- compact layout (Summe=col19, VendorID=col20, Vendor=col21)
#       A-23: 23+ cols -- full layout   (VendorID=col19, Vendor=col21, Summe=col22)

#     Format B: has 'Datum' column (full dates like 2024-01-02)
#       Single handler -- finds Lieferant and Summe by column name, not position
#     """
#     headers_upper = [str(h).upper() for h in headers]
#     if 'PERIOD' in headers_upper:
#         return 'A-22' if num_cols <= 22 else 'A-23'
#     if 'DATUM' in headers_upper:
#         return 'B'
#     raise ValueError(f"Unknown ERP format. Headers: {headers[:10]}, Cols: {num_cols}")


# # ── Format A-23 (BrasstElektro/CMS 2024) ─────────────────────────────────────

# def extract_format_a23(df, company, year, filename):
#     """23-col: VendorID=col19, Vendor=col21, Summe=col22. Skip row 1 (type row)."""
#     headers = df.iloc[0].tolist()
#     period_col = headers.index('Period')
#     data = df.iloc[2:].copy().reset_index(drop=True)
#     data.columns = range(len(data.columns))

#     result = pd.DataFrame({
#         'company': company,
#         'manufacturer_name': data[21].astype(str).str.strip(),
#         'vendor_id': data[19].astype(str).str.strip(),
#         'period': pd.to_numeric(data[period_col], errors='coerce'),
#         'net_spend_eur': pd.to_numeric(data[22], errors='coerce'),
#         'source_tab': 'Materialkonten',
#         'source_file': Path(filename).name
#     })

#     result = result.dropna(subset=['period', 'net_spend_eur', 'manufacturer_name'])
#     result = result[result['period'].between(1, 12)]
#     result = result[~result['manufacturer_name'].isin(['nan', 'None', ''])]
#     result['year'] = year
#     result['month_num'] = result['period'].astype(int)
#     result['month_name'] = result['month_num'].map(MONTH_MAP)
#     return result[MASTER_COLUMNS]


# # ── Format A-22 (BrasstElektro 2025 / Schlau 2025) ───────────────────────────

# def extract_format_a22(df, company, year, filename):
#     """22-col: Summe=col19, VendorID=col20, Vendor=col21. Skip row 1 (type row).
#     Only rows with a vendor name are real transactions -- others are reversal entries."""
#     headers = df.iloc[0].tolist()
#     period_col = headers.index('Period')
#     data = df.iloc[2:].copy().reset_index(drop=True)
#     data.columns = range(len(data.columns))

#     result = pd.DataFrame({
#         'company': company,
#         'manufacturer_name': data[21].astype(str).str.strip(),
#         'vendor_id': data[20].astype(str).str.strip(),
#         'period': pd.to_numeric(data[period_col], errors='coerce'),
#         'net_spend_eur': pd.to_numeric(data[19], errors='coerce'),
#         'source_tab': 'Materialkonten',
#         'source_file': Path(filename).name
#     })

#     result = result[result['manufacturer_name'].notna()]
#     result = result[~result['manufacturer_name'].isin(['nan', 'None', ''])]
#     result = result.dropna(subset=['period', 'net_spend_eur'])
#     result = result[result['period'].between(1, 12)]
#     result['year'] = year
#     result['month_num'] = result['period'].astype(int)
#     result['month_name'] = result['month_num'].map(MONTH_MAP)
#     return result[MASTER_COLUMNS]


# # ── Format B (Hoffmann / Steiger / Backes+Scholz / Schlau 2024) ──────────────

# def extract_format_b(df, company, year, filename):
#     """
#     Date-based format. Finds Datum, Lieferant, Summe by header name -- handles
#     any column count or order. No type row -- data starts at row 1.
#     """
#     headers = df.iloc[0].tolist()
#     headers_lower = [str(h).lower().strip() for h in headers]

#     try:
#         datum_col = headers_lower.index('datum')
#     except ValueError:
#         raise ValueError(f"'Datum' column not found. Headers: {headers[:10]}")
#     try:
#         summe_col = headers_lower.index('summe')
#     except ValueError:
#         raise ValueError(f"'Summe' column not found. Headers: {headers[:10]}")
#     try:
#         lieferant_col = headers_lower.index('lieferant')
#     except ValueError:
#         raise ValueError(f"'Lieferant' column not found. Headers: {headers[:10]}")

#     data = df.iloc[1:].copy().reset_index(drop=True)
#     data.columns = range(len(data.columns))

#     dates = pd.to_datetime(data[datum_col], errors='coerce')

#     result = pd.DataFrame({
#         'company': company,
#         'manufacturer_name': data[lieferant_col].astype(str).str.strip(),
#         'vendor_id': 'N/A',
#         'period': dates.dt.month,
#         'net_spend_eur': pd.to_numeric(data[summe_col], errors='coerce'),
#         'source_tab': 'Materialkonten',
#         'source_file': Path(filename).name
#     })

#     result = result.dropna(subset=['period', 'net_spend_eur', 'manufacturer_name'])
#     result = result[result['period'].between(1, 12)]
#     result = result[~result['manufacturer_name'].isin(['nan', 'None', ''])]
#     # reindex dates to align with filtered rows before extracting year
#     result['year'] = dates.reindex(result.index).dt.year.fillna(year).astype(int)
#     result['month_num'] = result['period'].astype(int)
#     result['month_name'] = result['month_num'].map(MONTH_MAP)
#     return result[MASTER_COLUMNS]


# # ── Dispatcher ────────────────────────────────────────────────────────────────

# def extract_materialkonten(path, company, year, filename):
#     df = pd.read_excel(path, sheet_name='Materialkonten', header=None)
#     headers = df.iloc[0].tolist()
#     num_cols = len(df.columns)
#     fmt = detect_erp_format(headers, num_cols)
#     log.info(f"  ERP format: {fmt} ({num_cols} cols)")

#     if fmt == 'A-23':
#         return extract_format_a23(df, company, year, filename)
#     elif fmt == 'A-22':
#         return extract_format_a22(df, company, year, filename)
#     else:
#         return extract_format_b(df, company, year, filename)


# def process_file(path, company_override=None, year_override=None):
#     filename = Path(path).name
#     company = company_override or detect_company_from_filename(filename)
#     year = year_override or extract_year_from_filename(filename)
#     log.info(f"Processing: {filename} | Company: {company} | Year: {year}")
#     df = extract_materialkonten(path, company, year, filename)
#     log.info(f"  Extracted {len(df)} rows")
#     return df


# # ── Master table management ───────────────────────────────────────────────────

# def load_master():
#     if MASTER_FILE.exists():
#         df = pd.read_excel(MASTER_FILE, sheet_name='master_data')
#         df.columns = [
#             c.lower().replace(' ', '_').replace('(eur)', '').strip().rstrip('_')
#             for c in df.columns
#         ]
#         df = df.rename(columns={'net_spend': 'net_spend_eur'})
#         log.info(f"Loaded existing master: {len(df)} rows")
#         return df
#     log.info("No master file found -- creating new one")
#     return pd.DataFrame(columns=MASTER_COLUMNS)


# def get_processed_files():
#     if PROCESSED_LOG.exists():
#         return set(PROCESSED_LOG.read_text(encoding='utf-8').strip().splitlines())
#     return set()


# def mark_processed(filename):
#     with open(PROCESSED_LOG, 'a', encoding='utf-8') as f:
#         f.write(filename + "\n")


# def save_master(master):
#     wb = openpyxl.Workbook()
#     header_fill = PatternFill("solid", start_color="1F3864")
#     header_font = Font(bold=True, color="FFFFFF", name="Arial", size=10)
#     alt_fill = PatternFill("solid", start_color="EAF3DE")
#     border = Border(
#         left=Side(style='thin', color='D3D1C7'),
#         right=Side(style='thin', color='D3D1C7'),
#         top=Side(style='thin', color='D3D1C7'),
#         bottom=Side(style='thin', color='D3D1C7')
#     )

#     def write_sheet(ws, df, display_headers, num_cols=None):
#         for col_idx, h in enumerate(display_headers, 1):
#             cell = ws.cell(row=1, column=col_idx, value=h)
#             cell.font = header_font
#             cell.fill = header_fill
#             cell.alignment = Alignment(horizontal='center')
#             cell.border = border
#         for row_idx, row in enumerate(df.itertuples(index=False), 2):
#             fill = alt_fill if row_idx % 2 == 0 else PatternFill()
#             for col_idx, val in enumerate(row, 1):
#                 cell = ws.cell(row=row_idx, column=col_idx, value=val)
#                 cell.font = Font(name="Arial", size=9)
#                 cell.fill = fill
#                 cell.border = border
#                 if num_cols and col_idx in num_cols:
#                     cell.number_format = '#,##0.00'
#         ws.freeze_panes = "A2"
#         ws.auto_filter.ref = (
#             f"A1:{openpyxl.utils.get_column_letter(len(display_headers))}{len(df)+1}"
#         )

#     ws1 = wb.active
#     ws1.title = "master_data"
#     write_sheet(ws1, master,
#                 ['Company','Manufacturer Name','Vendor ID','Year','Month Num',
#                  'Month Name','Net Spend (EUR)','Source Tab','Source File'],
#                 num_cols={7})
#     for i, w in enumerate([16, 42, 14, 8, 12, 14, 18, 16, 30], 1):
#         ws1.column_dimensions[openpyxl.utils.get_column_letter(i)].width = w

#     ws2 = wb.create_sheet("summary_pivot")
#     pivot = (master.groupby(['company','manufacturer_name','year','month_num','month_name'])
#              ['net_spend_eur'].sum().reset_index()
#              .sort_values(['company','year','month_num','manufacturer_name'])
#              .reset_index(drop=True))
#     write_sheet(ws2, pivot,
#                 ['Company','Manufacturer Name','Year','Month Num','Month Name','Total Spend (EUR)'],
#                 num_cols={6})
#     ws2.column_dimensions['A'].width = 16
#     ws2.column_dimensions['B'].width = 42

#     ws3 = wb.create_sheet("company_totals")
#     totals = (master.groupby(['company','year','month_num','month_name'])
#               ['net_spend_eur'].sum().reset_index()
#               .sort_values(['company','year','month_num'])
#               .reset_index(drop=True))
#     totals.columns = ['Company','Year','Month Num','Month Name','Total Spend (EUR)']
#     write_sheet(ws3, totals,
#                 ['Company','Year','Month Num','Month Name','Total Spend (EUR)'],
#                 num_cols={5})

#     wb.save(MASTER_FILE)
#     log.info(f"Saved master_spend.xlsx -- {len(master)} total rows")


# # ── Main ──────────────────────────────────────────────────────────────────────

# def main():
#     parser = argparse.ArgumentParser()
#     parser.add_argument('--company', type=str)
#     parser.add_argument('--year', type=int)
#     parser.add_argument('--force', action='store_true')
#     args = parser.parse_args()

#     INPUT_DIR.mkdir(exist_ok=True)
#     excel_files = sorted(list(INPUT_DIR.glob("*.xlsx")) + list(INPUT_DIR.glob("*.xls")))

#     if not excel_files:
#         log.info(f"No Excel files found in {INPUT_DIR}")
#         return

#     processed = get_processed_files() if not args.force else set()
#     new_files = [f for f in excel_files if f.name not in processed]

#     if not new_files:
#         log.info("All files already processed. Use --force to reprocess.")
#         return

#     log.info(f"Found {len(new_files)} new file(s) to process")

#     master = load_master()
#     new_rows = []
#     failed = []

#     for fpath in new_files:
#         try:
#             df = process_file(str(fpath),
#                               company_override=args.company,
#                               year_override=args.year)
#             new_rows.append(df)
#             mark_processed(fpath.name)
#         except Exception as e:
#             log.error(f"FAILED: {fpath.name} -- {e}")
#             failed.append(fpath.name)

#     if not new_rows:
#         log.warning("No rows extracted from any file.")
#         return
#     combined = pd.concat([master] + new_rows, ignore_index=True)
#     before = len(combined)
#     combined = combined.drop_duplicates(
#         subset=['company','manufacturer_name','vendor_id','year','month_num','net_spend_eur','source_file']
#     )
#     if len(combined) < before:
#         log.info(f"Removed {before - len(combined)} duplicate rows")
#     combined = combined.sort_values(
#         ['company','year','month_num','manufacturer_name']
#     ).reset_index(drop=True)
#     save_master(combined)
#     total_new = sum(len(d) for d in new_rows)
#     log.info(f"Done. Added {total_new} new rows. Master total: {len(combined)} rows.")
#     log.info(f"Power BI source: {MASTER_FILE}")
#     if failed:
#         log.warning(f"{len(failed)} file(s) failed -- upload them to get a fix:")
#         for f in failed:
#             log.warning(f"  - {f}")
# if __name__ == "__main__":
#     main()



"""
Power BI ETL Automation Script - v4
=====================================
Drop new monthly Excel files into the /newfiles folder.
Run this script -- it cleans, transforms, and appends to master_spend.xlsx.
Usage:
    python transform_pipeline.py
    python transform_pipeline.py --force     # reprocess all files
    python transform_pipeline.py --company "CompanyX"
    python transform_pipeline.py --year 2025
"""
import pandas as pd
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
import re
import sys
import argparse
import logging
from pathlib import Path
from datetime import datetime

# ── Config ─────────────────────────────────────────────────────────────────
BASE_DIR      = Path(r"D:\JOB\powerbi")
INPUT_DIR     = BASE_DIR / "newfiles"
MASTER_FILE   = BASE_DIR / "master_spend.xlsx"
LOG_FILE      = BASE_DIR / "etl_log.txt"
PROCESSED_LOG = BASE_DIR / "processed_files.txt"

MONTH_MAP = {1:"Jan",2:"Feb",3:"Mar",4:"Apr",5:"May",6:"Jun",
            7:"Jul",8:"Aug",9:"Sep",10:"Oct",11:"Nov",12:"Dec"}

MASTER_COLUMNS = [
    'company','manufacturer_name','vendor_id','year',
    'month_num','month_name','net_spend_eur','source_tab','source_file'
]

# ── Logging ─────────────────────────────────────────────────────────────────
logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(message)s",
    handlers=[
        logging.FileHandler(LOG_FILE, encoding='utf-8'),
        logging.StreamHandler(sys.stdout)
    ]
)
if hasattr(sys.stdout, 'reconfigure'):
    sys.stdout.reconfigure(encoding='utf-8')
log = logging.getLogger(__name__)


# ── Company name detection ───────────────────────────────────────────────────
def detect_company_from_kreditoren(path):
    """Try to extract company name from Kreditoren sheet title row."""
    try:
        kred = pd.read_excel(path, sheet_name='Kreditoren', header=None, nrows=2)
        title = str(kred.iloc[0, 0])
        # Pattern: ".../ CompanyName - Kreditorenstammdaten"
        m = re.search(r'/ (.+?) - Kreditorenstammdaten', title)
        if m:
            return m.group(1).strip()
        # Pattern: ".../ CompanyName - Kreditorenstammdaten" (alternate)
        m = re.search(r'/ (.+?)$', title)
        if m:
            return m.group(1).strip()
    except:
        pass
    return None

def detect_company_from_filename(filename):
    """Fallback: detect company from filename keywords."""
    name = Path(filename).stem.upper()
    if "BRASST" in name or "BRASSTELE" in name:
        return "BrasstElektro"
    if "CMS" in name:
        return "CMS"
    if "HOFFMANN" in name:
        return "Hoffmann"
    if "SCHLAU" in name:
        return "Schlau"
    if "BACKES" in name or "SCHOLZ" in name:
        return "Backes+Scholz"
    if "STEIGER" in name:
        return "Steiger"
    if "WB" in name or "WEISENBERGER" in name:
        return "Weisenberger"
    # Generic: extract between company code and _Materialkosten
    m = re.search(r'\d{6}_(.+?)_Materialkosten', Path(filename).stem, re.IGNORECASE)
    if m:
        return m.group(1).replace("_", " ").strip()
    return None

def get_company(path, override=None):
    if override:
        return override
    company = detect_company_from_kreditoren(path)
    if company:
        return company
    company = detect_company_from_filename(Path(path).name)
    if company:
        return company
    return Path(path).stem  # last resort: use filename

def extract_year_from_filename(filename):
    m = re.search(r'20\d{2}', filename)
    return int(m.group()) if m else datetime.now().year


# ── ERP Format Detection ─────────────────────────────────────────────────────

def detect_erp_format(headers, num_cols):
    headers_upper = [str(h).upper() for h in headers]
    if 'PERIOD' in headers_upper:
        return 'A-22' if num_cols <= 22 else 'A-23'
    if 'DATUM' in headers_upper:
        return 'B'
    raise ValueError(f"Unknown ERP format. Headers: {headers[:8]}, Cols: {num_cols}")


# ── Format A-23 (CMS 2024 / BrasstElektro 2024) ──────────────────────────────

def extract_format_a23(df, company, year, filename):
    headers = df.iloc[0].tolist()
    period_col = headers.index('Period')
    data = df.iloc[2:].copy().reset_index(drop=True)
    data.columns = range(len(data.columns))
    result = pd.DataFrame({
        'company': company,
        'manufacturer_name': data[21].astype(str).str.strip(),
        'vendor_id': data[19].astype(str).str.strip(),
        'period': pd.to_numeric(data[period_col], errors='coerce'),
        'net_spend_eur': pd.to_numeric(data[22], errors='coerce'),
        'source_tab': 'Materialkonten',
        'source_file': Path(filename).name
    })
    result = result.dropna(subset=['period','net_spend_eur','manufacturer_name'])
    result = result[result['period'].between(1,12)]
    result = result[~result['manufacturer_name'].isin(['nan','None',''])]
    result['year'] = year
    result['month_num'] = result['period'].astype(int)
    result['month_name'] = result['month_num'].map(MONTH_MAP)
    return result[MASTER_COLUMNS]


# ── Format A-22 (BrasstElektro 2025 / Schlau 2025) ───────────────────────────

def extract_format_a22(df, company, year, filename):
    headers = df.iloc[0].tolist()
    period_col = headers.index('Period')
    data = df.iloc[2:].copy().reset_index(drop=True)
    data.columns = range(len(data.columns))
    result = pd.DataFrame({
        'company': company,
        'manufacturer_name': data[21].astype(str).str.strip(),
        'vendor_id': data[20].astype(str).str.strip(),
        'period': pd.to_numeric(data[period_col], errors='coerce'),
        'net_spend_eur': pd.to_numeric(data[19], errors='coerce'),
        'source_tab': 'Materialkonten',
        'source_file': Path(filename).name
    })
    result = result[result['manufacturer_name'].notna()]
    result = result[~result['manufacturer_name'].isin(['nan','None',''])]
    result = result.dropna(subset=['period','net_spend_eur'])
    result = result[result['period'].between(1,12)]
    result['year'] = year
    result['month_num'] = result['period'].astype(int)
    result['month_name'] = result['month_num'].map(MONTH_MAP)
    return result[MASTER_COLUMNS]


# ── Format B (Hoffmann/Steiger/Backes/Schlau 2024 / Weisenberger) ────────────

def extract_format_b(df, company, year, filename):
    headers = df.iloc[0].tolist()
    headers_lower = [str(h).lower().strip() for h in headers]

    # Find Datum column
    try:
        datum_col = headers_lower.index('datum')
    except ValueError:
        raise ValueError(f"'Datum' column not found. Headers: {headers[:10]}")

    # Find Summe column
    try:
        summe_col = headers_lower.index('summe')
    except ValueError:
        raise ValueError(f"'Summe' column not found. Headers: {headers[:10]}")

    # Find Lieferant column — accept both 'lieferant' and 'lieferant name'
    lieferant_col = None
    for i, h in enumerate(headers_lower):
        if h in ('lieferant', 'lieferant name'):
            lieferant_col = i
            break
    if lieferant_col is None:
        raise ValueError(f"'Lieferant' column not found. Headers: {headers[:10]}")

    data = df.iloc[1:].copy().reset_index(drop=True)
    data.columns = range(len(data.columns))

    # Parse dates — handle both ISO and German dd.mm.yyyy format
    dates = pd.to_datetime(data[datum_col], dayfirst=True, errors='coerce')

    result = pd.DataFrame({
        'company': company,
        'manufacturer_name': data[lieferant_col].astype(str).str.strip(),
        'vendor_id': 'N/A',
        'period': dates.dt.month,
        'net_spend_eur': pd.to_numeric(data[summe_col], errors='coerce'),
        'source_tab': 'Materialkonten',
        'source_file': Path(filename).name
    })

    result = result.dropna(subset=['period','net_spend_eur','manufacturer_name'])
    result = result[result['period'].between(1,12)]
    result = result[~result['manufacturer_name'].isin(['nan','None',''])]
    result['year'] = dates.reindex(result.index).dt.year.fillna(year).astype(int)
    result['month_num'] = result['period'].astype(int)
    result['month_name'] = result['month_num'].map(MONTH_MAP)
    return result[MASTER_COLUMNS]


# ── Dispatcher ───────────────────────────────────────────────────────────────

def extract_materialkonten(path, company, year, filename):
    df = pd.read_excel(path, sheet_name='Materialkonten', header=None)
    headers = df.iloc[0].tolist()
    num_cols = len(df.columns)
    fmt = detect_erp_format(headers, num_cols)
    log.info(f"  ERP format: {fmt} ({num_cols} cols)")
    if fmt == 'A-23':
        return extract_format_a23(df, company, year, filename)
    elif fmt == 'A-22':
        return extract_format_a22(df, company, year, filename)
    else:
        return extract_format_b(df, company, year, filename)

def process_file(path, company_override=None, year_override=None):
    filename = Path(path).name
    company = get_company(path, company_override)
    year = year_override or extract_year_from_filename(filename)
    log.info(f"Processing: {filename} | Company: {company} | Year: {year}")
    df = extract_materialkonten(path, company, year, filename)
    log.info(f"  Extracted {len(df)} rows")
    return df


# ── Master file management ───────────────────────────────────────────────────

def load_master():
    if MASTER_FILE.exists():
        df = pd.read_excel(MASTER_FILE, sheet_name='master_data')
        df.columns = [
            c.lower().replace(' ','_').replace('(eur)','').strip().rstrip('_')
            for c in df.columns
        ]
        df = df.rename(columns={'net_spend':'net_spend_eur'})
        log.info(f"Loaded existing master: {len(df)} rows")
        return df
    log.info("No master file found -- creating new one")
    return pd.DataFrame(columns=MASTER_COLUMNS)

def get_processed_files():
    if PROCESSED_LOG.exists():
        return set(PROCESSED_LOG.read_text(encoding='utf-8').strip().splitlines())
    return set()

def mark_processed(filename):
    with open(PROCESSED_LOG, 'a', encoding='utf-8') as f:
        f.write(filename + "\n")

def save_master(master):
    wb = openpyxl.Workbook()
    hdr_fill = PatternFill("solid", start_color="1F3864")
    hdr_font = Font(bold=True, color="FFFFFF", name="Arial", size=10)
    alt_fill = PatternFill("solid", start_color="EAF3DE")
    border = Border(
        left=Side(style='thin', color='D3D1C7'), right=Side(style='thin', color='D3D1C7'),
        top=Side(style='thin', color='D3D1C7'), bottom=Side(style='thin', color='D3D1C7')
    )

    def write_sheet(ws, df, display_headers, num_cols=None):
        for ci, h in enumerate(display_headers, 1):
            c = ws.cell(row=1, column=ci, value=h)
            c.font = hdr_font; c.fill = hdr_fill
            c.alignment = Alignment(horizontal='center'); c.border = border
        for ri, row in enumerate(df.itertuples(index=False), 2):
            fill = alt_fill if ri % 2 == 0 else PatternFill()
            for ci, val in enumerate(row, 1):
                c = ws.cell(row=ri, column=ci, value=val)
                c.font = Font(name="Arial", size=9); c.fill = fill; c.border = border
                if num_cols and ci in num_cols:
                    c.number_format = '#,##0.00'
        ws.freeze_panes = "A2"
        ws.auto_filter.ref = f"A1:{openpyxl.utils.get_column_letter(len(display_headers))}{len(df)+1}"

    ws1 = wb.active; ws1.title = "master_data"
    write_sheet(ws1, master,
        ['Company','Manufacturer Name','Vendor ID','Year','Month Num',
        'Month Name','Net Spend (EUR)','Source Tab','Source File'], num_cols={7})
    for i, w in enumerate([16,42,14,8,12,14,18,16,30], 1):
        ws1.column_dimensions[openpyxl.utils.get_column_letter(i)].width = w

    ws2 = wb.create_sheet("summary_pivot")
    pivot = (master.groupby(['company','manufacturer_name','year','month_num','month_name'])
            ['net_spend_eur'].sum().reset_index()
            .sort_values(['company','year','month_num','manufacturer_name']).reset_index(drop=True))
    write_sheet(ws2, pivot,
        ['Company','Manufacturer Name','Year','Month Num','Month Name','Total Spend (EUR)'], num_cols={6})

    ws3 = wb.create_sheet("company_totals")
    totals = (master.groupby(['company','year','month_num','month_name'])
            ['net_spend_eur'].sum().reset_index()
            .sort_values(['company','year','month_num']).reset_index(drop=True))
    totals.columns = ['Company','Year','Month Num','Month Name','Total Spend (EUR)']
    write_sheet(ws3, totals,
        ['Company','Year','Month Num','Month Name','Total Spend (EUR)'], num_cols={5})

    wb.save(MASTER_FILE)
    log.info(f"Saved master_spend.xlsx -- {len(master)} total rows")


# ── Main ─────────────────────────────────────────────────────────────────────

def main():
    parser = argparse.ArgumentParser()
    parser.add_argument('--company', type=str)
    parser.add_argument('--year', type=int)
    parser.add_argument('--force', action='store_true')
    args = parser.parse_args()

    INPUT_DIR.mkdir(exist_ok=True)
    excel_files = sorted(list(INPUT_DIR.glob("*.xlsx")) + list(INPUT_DIR.glob("*.xls")))

    if not excel_files:
        log.info(f"No Excel files found in {INPUT_DIR}"); return

    processed = get_processed_files() if not args.force else set()
    new_files = [f for f in excel_files if f.name not in processed]

    if not new_files:
        log.info("All files already processed. Use --force to reprocess."); return

    log.info(f"Found {len(new_files)} new file(s) to process")
    master = load_master()
    new_rows = []
    failed = []

    for fpath in new_files:
        try:
            df = process_file(str(fpath), company_override=args.company, year_override=args.year)
            new_rows.append(df)
            mark_processed(fpath.name)
        except Exception as e:
            log.error(f"FAILED: {fpath.name} -- {e}")
            failed.append(fpath.name)

    if not new_rows:
        log.warning("No rows extracted from any file."); return

    combined = pd.concat([master] + new_rows, ignore_index=True)
    before = len(combined)
    combined = combined.drop_duplicates(
        subset=['company','manufacturer_name','vendor_id','year','month_num','net_spend_eur','source_file']
    )
    if len(combined) < before:
        log.info(f"Removed {before - len(combined)} duplicate rows")

    combined = combined.sort_values(['company','year','month_num','manufacturer_name']).reset_index(drop=True)
    save_master(combined)

    log.info(f"Done. Added {sum(len(d) for d in new_rows)} new rows. Master total: {len(combined)} rows.")
    log.info(f"Companies: {sorted(combined['company'].unique())}")
    log.info(f"Power BI source: {MASTER_FILE}")

    if failed:
        log.warning(f"{len(failed)} file(s) failed:")
        for f in failed: log.warning(f"  - {f}")

if __name__ == "__main__":
    main()