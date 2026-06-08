import pandas as pd
import os
import logging
from datetime import datetime
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
 
# ── CONFIGURATION ─────────────────────────────────────────────────────────────
INPUT_FOLDER      = "input"
OUTPUT_FOLDER     = "output"
LOGS_FOLDER       = "logs"
OUTPUT_FILE       = os.path.join(OUTPUT_FOLDER, "recon_master_output.xlsx")
SUBSCRIPTION_FILE = os.path.join(INPUT_FOLDER, "Sample_Subscription_File.xlsx")
RECON_FILE        = os.path.join(INPUT_FOLDER, "Sample_Recon_File.xlsx")
 
MONTH_ORDER = ["January","February","March","April","May","June",
               "July","August","September","October","November","December"]
 
# ── LOGGING ───────────────────────────────────────────────────────────────────
os.makedirs(LOGS_FOLDER,  exist_ok=True)
os.makedirs(OUTPUT_FOLDER, exist_ok=True)
 
log_file = os.path.join(LOGS_FOLDER, f"run_log_{datetime.now().strftime('%Y-%m-%d_%H%M%S')}.txt")
logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s  %(levelname)s  %(message)s",
    handlers=[logging.FileHandler(log_file), logging.StreamHandler()]
)
log = logging.getLogger()
 
# ── STEP 1: READ FILES ────────────────────────────────────────────────────────
log.info("=== Recon Automation Script Started ===")
 
for path in [SUBSCRIPTION_FILE, RECON_FILE]:
    if not os.path.exists(path):
        log.error(f"File not found: {path}")
        raise FileNotFoundError(f"File not found: {path}")
 
sub_df   = pd.read_excel(SUBSCRIPTION_FILE, dtype={"orderid": str})
recon_df = pd.read_excel(RECON_FILE,        dtype={"OrderId": str})
 
log.info(f"Subscription rows: {len(sub_df)}")
log.info(f"Recon rows       : {len(recon_df)}")
 
# ── STEP 2: VALIDATE COLUMNS ──────────────────────────────────────────────────
required_sub   = {"entity_code","entity_name","orderid","Discount","app_status"}
required_recon = {"OrderId","ChargeType","Total","ChargeStartDate"}
 
for label, df, req in [("Subscription", sub_df, required_sub), ("Recon", recon_df, required_recon)]:
    missing = req - set(df.columns)
    if missing:
        log.error(f"Missing columns in {label} file: {missing}")
        raise ValueError(f"Missing columns in {label} file: {missing}")
 
log.info("Schema validation passed.")
 
# ── STEP 3: CLEAN & FILTER ────────────────────────────────────────────────────
sub_df   = sub_df[sub_df["app_status"] == 1].copy()
sub_df["orderid"]   = sub_df["orderid"].str.strip().str.upper()
recon_df["OrderId"] = recon_df["OrderId"].str.strip().str.upper()
 
valid_charges = ["new","cyclecharge","cyclechargeprorate"]
recon_df = recon_df[recon_df["ChargeType"].str.lower().isin(valid_charges)].copy()
 
recon_df["ChargeStartDate"] = pd.to_datetime(recon_df["ChargeStartDate"], dayfirst=True)
recon_df["Month"] = recon_df["ChargeStartDate"].dt.strftime("%B")   # e.g. "April"
recon_df["Year"]  = recon_df["ChargeStartDate"].dt.year
 
log.info(f"Active subscriptions : {len(sub_df)}")
log.info(f"Recon rows after filter: {len(recon_df)}")
 
# ── STEP 4: JOIN ──────────────────────────────────────────────────────────────
merged = pd.merge(
    sub_df[["entity_code","entity_name","orderid","Discount"]],
    recon_df[["OrderId","Total","Month","Year"]],
    left_on="orderid", right_on="OrderId", how="left"
)
 
matched   = merged["OrderId"].notna().sum()
unmatched = merged["OrderId"].isna().sum()
log.info(f"Matched rows  : {matched}")
log.info(f"Unmatched rows: {unmatched}")
if unmatched > 0:
    log.warning(f"Unmatched orderids: {merged[merged['OrderId'].isna()]['orderid'].tolist()}")
 
merged = merged[merged["OrderId"].notna()].copy()
 
# ── STEP 5: COMPUTE FINANCIALS ────────────────────────────────────────────────
merged["Discount"]    = merged["Discount"].fillna(0)
merged["Cost"]        = merged["Total"].round(2)
merged["Revenue"]     = (merged["Cost"] / (1 - merged["Discount"] / 100)).round(2)
merged["Profit"]      = (merged["Revenue"] - merged["Cost"]).round(2)
 
grouped = merged.groupby(
    ["entity_code","entity_name","orderid","Month","Year"], as_index=False
).agg(Revenue=("Revenue","sum"), Cost=("Cost","sum"), Profit=("Profit","sum"))
 
log.info(f"Rows after grouping: {len(grouped)}")
 
# ── STEP 6: PIVOT TO MONTH-WISE COLUMNS ──────────────────────────────────────
pivot = grouped.pivot(
    index=["entity_code","entity_name","orderid"],
    columns="Month",
    values=["Revenue","Cost","Profit"]
)
 
# Sort months in calendar order
months_present = sorted(
    grouped["Month"].unique(),
    key=lambda m: MONTH_ORDER.index(m) if m in MONTH_ORDER else 99
)
 
# Reorder columns: for each month → Revenue, Cost, Profit
ordered_cols = []
for month in months_present:
    for metric in ["Revenue","Cost","Profit"]:
        col = (metric, month)
        if col in pivot.columns:
            ordered_cols.append(col)
 
pivot = pivot[ordered_cols].reset_index()
pivot.columns = [f"{month}_{metric}" if month else col
                 for col, (metric, month) in zip(
                     pivot.columns, 
                     [("","entity_code"),("","entity_name"),("","orderid")] +
                     [(metric, month) for metric, month in ordered_cols]
                 )]
pivot = pivot.rename(columns={
    "entity_code": "Customer ID",
    "entity_name": "Customer Name",
    "orderid":     "Order ID"
})
pivot = pivot.reset_index(drop=True)
pivot.insert(0, "Sno.", range(1, len(pivot)+1))
 
log.info(f"Pivot table shape: {pivot.shape}")
 
# ── STEP 7: WRITE TO EXCEL WITH MERGED MONTH HEADERS ─────────────────────────
GREEN_FILL  = PatternFill("solid", start_color="70AD47")   # month header
ALT_GREEN   = PatternFill("solid", start_color="A9D18E")   # alternating month header
BLUE_FILL   = PatternFill("solid", start_color="1F4E79")   # fixed col header
ALT_ROW     = PatternFill("solid", start_color="EBF3FA")
WHITE_FILL  = PatternFill("solid", start_color="FFFFFF")
thin        = Side(style="thin", color="BBBBBB")
bdr         = Border(left=thin, right=thin, top=thin, bottom=thin)
 
def hdr(cell, fill):
    cell.font      = Font(bold=True, color="FFFFFF", name="Arial", size=10)
    cell.fill      = fill
    cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    cell.border    = bdr
 
def body(cell, alt=False):
    cell.font      = Font(name="Arial", size=10)
    cell.fill      = ALT_ROW if alt else WHITE_FILL
    cell.alignment = Alignment(horizontal="left", vertical="center")
    cell.border    = bdr
 
wb = Workbook()
ws = wb.active
ws.title = "Monthly_PnL"
 
# Row 1: fixed columns (Sno, Customer ID, Customer Name, Order ID) + merged month headers
# Row 2: sub-headers (Revenue, Cost, Profit under each month)
 
fixed_cols  = ["Sno.", "Customer ID", "Customer Name", "Order ID"]
n_fixed     = len(fixed_cols)
 
# Write fixed column headers (merged across 2 rows)
for c_idx, name in enumerate(fixed_cols, 1):
    ws.merge_cells(start_row=1, start_column=c_idx, end_row=2, end_column=c_idx)
    cell = ws.cell(row=1, column=c_idx, value=name)
    hdr(cell, BLUE_FILL)
 
# Write month merged headers in row 1, metric sub-headers in row 2
col_cursor = n_fixed + 1
for m_idx, month in enumerate(months_present):
    fill = GREEN_FILL if m_idx % 2 == 0 else ALT_GREEN
    start_col = col_cursor
    end_col   = col_cursor + 2   # Revenue, Cost, Profit = 3 columns
 
    ws.merge_cells(start_row=1, start_column=start_col, end_row=1, end_column=end_col)
    cell = ws.cell(row=1, column=start_col, value=month)
    hdr(cell, fill)
 
    for metric in ["Revenue", "Cost", "Profit"]:
        cell2 = ws.cell(row=2, column=col_cursor, value=metric)
        hdr(cell2, fill)
        col_cursor += 1
 
# Column widths
ws.column_dimensions["A"].width = 6
ws.column_dimensions["B"].width = 13
ws.column_dimensions["C"].width = 22
ws.column_dimensions["D"].width = 13
for i in range(n_fixed + 1, col_cursor):
    ws.column_dimensions[get_column_letter(i)].width = 13
 
ws.row_dimensions[1].height = 22
ws.row_dimensions[2].height = 22
ws.freeze_panes = "E3"
 
# Write data rows starting at row 3
for r_idx, row in pivot.iterrows():
    excel_row = r_idx + 3
    alt = r_idx % 2 == 1
    for c_idx, val in enumerate(row, 1):
        cell = ws.cell(row=excel_row, column=c_idx, value=val)
        body(cell, alt)
        if c_idx > n_fixed:
            cell.number_format = '#,##0.00'
            cell.alignment = Alignment(horizontal="right", vertical="center")
 
wb.save(OUTPUT_FILE)
 
log.info("=== Run Complete ===")
log.info(f"Output saved to : {OUTPUT_FILE}")
log.info(f"Log saved to    : {log_file}")
 