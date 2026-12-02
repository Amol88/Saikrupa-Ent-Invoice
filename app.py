import io
import re
from datetime import date

import openpyxl
import pandas as pd
import streamlit as st
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.table import Table, TableStyleInfo

# ==============================================================================
# PAGE CONFIG
# ==============================================================================
st.set_page_config(
    page_title="Auto Tax Invoice Generator (2 Formats)",
    page_icon="🧾",
    layout="wide",
)

# ==============================================================================
# INDIAN NUMBER TO WORDS (PYTHON + EXCEL FORMULA)
# ==============================================================================
ONES = [
    "", "One", "Two", "Three", "Four", "Five", "Six", "Seven", "Eight", "Nine",
    "Ten", "Eleven", "Twelve", "Thirteen", "Fourteen", "Fifteen", "Sixteen",
    "Seventeen", "Eighteen", "Nineteen"
]
TENS = ["", "", "Twenty", "Thirty", "Forty", "Fifty", "Sixty", "Seventy", "Eighty", "Ninety"]


def two_digit_words(n: int) -> str:
    if n == 0:
        return ""
    if n < 20:
        return ONES[n]
    return (TENS[n // 10] + (" " + ONES[n % 10] if n % 10 else "")).strip()


def number_to_inr_words(amount: float) -> str:
    n = int(round(amount))
    if n <= 0:
        return "Rupees Zero Only"
    parts = []
    cr = n // 10000000
    lk = (n // 100000) % 100
    th = (n // 1000) % 100
    hu = (n // 100) % 10
    rm = n % 100
    if cr:
        parts.append(f"{two_digit_words(cr)} Crore")
    if lk:
        parts.append(f"{two_digit_words(lk)} Lakh")
    if th:
        parts.append(f"{two_digit_words(th)} Thousand")
    if hu:
        parts.append(f"{ONES[hu]} Hundred")
    if rm:
        parts.append(two_digit_words(rm))
    return "Rupees " + " ".join(parts) + " Only"


def make_inr_words_excel_formula(cell_ref: str) -> str:
    def two_digit_f(expr: str) -> str:
        ones_str = '"","One","Two","Three","Four","Five","Six","Seven","Eight","Nine","Ten","Eleven","Twelve","Thirteen","Fourteen","Fifteen","Sixteen","Seventeen","Eighteen","Nineteen"'
        tens_str = '"","","Twenty","Thirty","Forty","Fifty","Sixty","Seventy","Eighty","Ninety"'
        return (
            f'IF({expr}=0,"",IF({expr}<20,CHOOSE({expr}+1,{ones_str}),'
            f'CHOOSE(INT({expr}/10)+1,{tens_str})&IF(MOD({expr},10)>0," "&CHOOSE(MOD({expr},10)+1,{ones_str}),"")))'
        )

    n = f"INT(ROUND({cell_ref},0))"
    cr = f"INT({n}/10000000)"
    lk = f"MOD(INT({n}/100000),100)"
    th = f"MOD(INT({n}/1000),100)"
    hu = f"MOD(INT({n}/100),10)"
    rm = f"MOD({n},100)"
    parts = (
        f'IF({cr}>0,{two_digit_f(cr)}&" Crore ","")&'
        f'IF({lk}>0,{two_digit_f(lk)}&" Lakh ","")&'
        f'IF({th}>0,{two_digit_f(th)}&" Thousand ","")&'
        f'IF({hu}>0,{two_digit_f(hu)}&" Hundred ","")&'
        f'IF({rm}>0,{two_digit_f(rm)},"")'
    )
    return f'=IF({cell_ref}<=0,"","Rupees "&TRIM({parts})&" Only")'


# ==============================================================================
# SAMPLE DATA (PRE-LOADED FOR INSTANT DEMO & OFFLINE TEMPLATE)
# ==============================================================================
def get_sample_dataframes():
    sales_rows = [
        # Invoice 115 - Darshana Enterprises (22 trips)
        (115, date(2026,11,30), "DARSHANA ENTERPRISES", date(2026,11,26), 488, "MH04 HD 3945", "10 MM", "2517", 29.17, 420.00, None),
        (115, date(2026,11,30), "DARSHANA ENTERPRISES", date(2026,11,26), 493, "MH04 KF 9822", "C. SAND", "2517", 39.61, 520.00, None),
        (115, date(2026,11,30), "DARSHANA ENTERPRISES", date(2026,11,26), 495, "MH04 MH 0777", "C. SAND", "2517", 37.58, 520.00, 4),
        (115, date(2026,11,30), "DARSHANA ENTERPRISES", date(2026,11,26), 496, "MH04 KF 9822", "C. SAND", "2517", 39.38, 520.00, None),
        (115, date(2026,11,30), "DARSHANA ENTERPRISES", date(2026,11,27), 601, "MH04 MH 0777", "C. SAND", "2517", 36.38, 520.00, 4),
        (115, date(2026,11,30), "DARSHANA ENTERPRISES", date(2026,11,27), 603, "MH04 MR 0077", "C. SAND", "2517", 48.69, 520.00, 6),
        (115, date(2026,11,30), "DARSHANA ENTERPRISES", date(2026,11,27), 607, "MH04 KF 9822", "C. SAND", "2517", 38.21, 520.00, None),
        (115, date(2026,11,30), "DARSHANA ENTERPRISES", date(2026,11,27), 609, "MH04 MR 0077", "C. SAND", "2517", 50.52, 520.00, None),
        (115, date(2026,11,30), "DARSHANA ENTERPRISES", date(2026,11,28), 617, "MH04 KF 9822", "C. SAND", "2517", 39.15, 520.00, None),
        (115, date(2026,11,30), "DARSHANA ENTERPRISES", date(2026,11,28), 620, "MH04 MH 0777", "C. SAND", "2517", 37.21, 520.00, 4),
        (115, date(2026,11,30), "DARSHANA ENTERPRISES", date(2026,11,28), 621, "MH04 MR 0077", "10 MM", "2517", 46.80, 420.00, 6),
        (115, date(2026,11,30), "DARSHANA ENTERPRISES", date(2026,11,28), 627, "MH04 MR 0077", "10 MM", "2517", 45.61, 420.00, None),
        (115, date(2026,11,30), "DARSHANA ENTERPRISES", date(2026,11,28), 630, "MH04 KF 9822", "C. SAND", "2517", 39.87, 520.00, None),
        (115, date(2026,11,30), "DARSHANA ENTERPRISES", date(2026,11,29), 639, "MH04 MH 0777", "C. SAND", "2517", 38.03, 520.00, None),
        (115, date(2026,11,30), "DARSHANA ENTERPRISES", date(2026,11,29), 638, "MH04 MR 0077", "10 MM", "2517", 47.23, 420.00, None),
        (115, date(2026,11,30), "DARSHANA ENTERPRISES", date(2026,11,29), 640, "MH04 MH 0777", "C. SAND", "2517", 36.21, 520.00, None),
        (115, date(2026,11,30), "DARSHANA ENTERPRISES", date(2026,11,29), 641, "MH04 MR 0077", "10 MM", "2517", 45.44, 420.00, None),
        (115, date(2026,11,30), "DARSHANA ENTERPRISES", date(2026,11,29), 642, "MH04 KF 9822", "C. SAND", "2517", 38.41, 520.00, None),
        (115, date(2026,11,30), "DARSHANA ENTERPRISES", date(2026,11,30), 643, "MH04 KF 9822", "C. SAND", "2517", 39.57, 520.00, None),
        (115, date(2026,11,30), "DARSHANA ENTERPRISES", date(2026,11,30), 653, "MH04 MR 0077", "10 MM", "2517", 47.61, 420.00, None),
        (115, date(2026,11,30), "DARSHANA ENTERPRISES", date(2026,11,30), 656, "MH04 MH 0777", "20 MM", "2517", 36.30, 420.00, None),
        (115, date(2026,11,30), "DARSHANA ENTERPRISES", date(2026,11,30), 657, "MH04 KF 9822", "C. SAND", "2517", 40.08, 520.00, None),
        # Invoice 114 - Nishant Infra (13 trips)
        (114, date(2026,11,30), "NISHANT INFRA PROJECTS PRIVATE LIMITED", date(2026,11,23), 435, "KU 3900", "C. SAND", "2517", 35.15, 575.00, None),
        (114, date(2026,11,30), "NISHANT INFRA PROJECTS PRIVATE LIMITED", date(2026,11,24), 451, "KU 3900", "20 MM", "2517", 31.70, 475.00, None),
        (114, date(2026,11,30), "NISHANT INFRA PROJECTS PRIVATE LIMITED", date(2026,11,24), 460, "KU 3900", "20 MM", "2517", 30.37, 475.00, None),
        (114, date(2026,11,30), "NISHANT INFRA PROJECTS PRIVATE LIMITED", date(2026,11,25), 479, "KU 3900", "20 MM", "2517", 29.95, 475.00, None),
        (114, date(2026,11,30), "NISHANT INFRA PROJECTS PRIVATE LIMITED", date(2026,11,25), 481, "KU 3900", "10 MM", "2517", 28.45, 475.00, None),
        (114, date(2026,11,30), "NISHANT INFRA PROJECTS PRIVATE LIMITED", date(2026,11,26), 492, "KU 3800", "C. SAND", "2517", 34.71, 575.00, None),
        (114, date(2026,11,30), "NISHANT INFRA PROJECTS PRIVATE LIMITED", date(2026,11,26), 494, "KU 3800", "C. SAND", "2517", 34.20, 575.00, None),
        (114, date(2026,11,30), "NISHANT INFRA PROJECTS PRIVATE LIMITED", date(2026,11,27), 606, "KU 3800", "20 MM", "2517", 28.63, 475.00, None),
        (114, date(2026,11,30), "NISHANT INFRA PROJECTS PRIVATE LIMITED", date(2026,11,27), 608, "KU 3800", "20 MM", "2517", 28.58, 475.00, None),
        (114, date(2026,11,30), "NISHANT INFRA PROJECTS PRIVATE LIMITED", date(2026,11,28), 615, "KU 3800", "10 MM", "2517", 29.59, 475.00, None),
        (114, date(2026,11,30), "NISHANT INFRA PROJECTS PRIVATE LIMITED", date(2026,11,28), 622, "KU 3800", "C. SAND", "2517", 34.80, 575.00, None),
        (114, date(2026,11,30), "NISHANT INFRA PROJECTS PRIVATE LIMITED", date(2026,11,28), 623, "KU 3800", "10 MM", "2517", 29.16, 475.00, None),
        (114, date(2026,11,30), "NISHANT INFRA PROJECTS PRIVATE LIMITED", date(2026,11,30), 660, "KU 3800", "20 MM", "2517", 29.06, 475.00, None),
        # Demo Invoice 116 - Same product (10 MM) at 2 different rates
        (116, date(2026,12,2), "DARSHANA ENTERPRISES", date(2026,12,1), 701, "MH04 HD 3945", "10 MM", "2517", 30.00, 420.00, 4),
        (116, date(2026,12,2), "DARSHANA ENTERPRISES", date(2026,12,1), 702, "MH04 MR 0077", "10 MM", "2517", 45.50, 420.00, None),
        (116, date(2026,12,2), "DARSHANA ENTERPRISES", date(2026,12,2), 705, "MH04 HD 3945", "10 MM", "2517", 32.25, 450.00, 4),
        (116, date(2026,12,2), "DARSHANA ENTERPRISES", date(2026,12,2), 708, "MH04 MR 0077", "10 MM", "2517", 40.75, 450.00, 6),
        (116, date(2026,12,2), "DARSHANA ENTERPRISES", date(2026,12,2), 710, "MH04 KF 9822", "C. SAND", "2517", 38.50, 520.00, None),
    ]
    df_sales = pd.DataFrame(sales_rows, columns=[
        "Invoice No.", "Invoice Date", "Party Name", "Dispatch Date",
        "Challan No.", "Vehicle No.", "Material / Metal", "HSN Code",
        "Qty (Ton)", "Rate (₹/Ton)", "Royalty Brass"
    ])
    # Convert date columns to proper pandas datetime (prevents .dt AttributeError!)
    df_sales["Invoice Date"] = pd.to_datetime(df_sales["Invoice Date"], errors="coerce")
    df_sales["Dispatch Date"] = pd.to_datetime(df_sales["Dispatch Date"], errors="coerce")

    df_party = pd.DataFrame([
        (
            "DARSHANA ENTERPRISES",
            "Kashidham Building CHS LTD, Parsik Nagar, Kharegaon, Kalwa, Thane - 400605",
            "Parsik Nagar, Kharegaon, Kalwa, Thane, Maharashtra - 400605",
            "27JFQPB5527F1Z7", "Maharashtra", "27"
        ),
        (
            "NISHANT INFRA PROJECTS PRIVATE LIMITED",
            "H.No. 296, Nr. Gajanan Petrol Pump, Dapoda Village, Bhiwandi, Thane - 421302",
            "Dapoda Village, Bhiwandi, Thane, Maharashtra - 421302",
            "27AAFCN6039A1ZP", "Maharashtra", "27"
        ),
    ], columns=["Party Name", "Billing Address", "Shipping Address", "GSTIN / PAN", "State", "State Code"])
    return df_sales, df_party


# ==============================================================================
# AUTO-DETECT COLUMNS FROM UPLOADED EXCEL
# ==============================================================================
def normalize_sales_df(df_raw: pd.DataFrame) -> pd.DataFrame:
    df = df_raw.copy()
    col_map = {}
    patterns = {
        "Invoice No.": [r"inv.*no", r"bill.*no", r"invoice"],
        "Invoice Date": [r"inv.*date", r"bill.*date"],
        "Party Name": [r"party", r"client", r"customer"],
        "Dispatch Date": [r"disp.*date", r"^date$", r"challan.*date"],
        "Challan No.": [r"ch.*no", r"challan"],
        "Vehicle No.": [r"veh"],
        "Material / Metal": [r"material", r"metal", r"product", r"item"],
        "HSN Code": [r"hsn"],
        "Qty (Ton)": [r"qty", r"ton", r"weight"],
        "Rate (₹/Ton)": [r"rate", r"price"],
        "Royalty Brass": [r"roy"],
    }
    used = set()
    for std_col, pats in patterns.items():
        for orig in df.columns:
            if orig in used:
                continue
            low = str(orig).strip().lower()
            if any(re.search(p, low) for p in pats):
                col_map[orig] = std_col
                used.add(orig)
                break

    df = df.rename(columns=col_map)
    required = ["Invoice No.", "Party Name", "Material / Metal", "Qty (Ton)", "Rate (₹/Ton)"]
    missing = [c for c in required if c not in df.columns]
    if missing:
        raise ValueError(f"Missing required columns in Sales sheet: {', '.join(missing)}")

    for opt, default_val in [
        ("Invoice Date", pd.NaT),
        ("Dispatch Date", pd.NaT),
        ("Challan No.", ""),
        ("Vehicle No.", ""),
        ("HSN Code", "2517"),
        ("Royalty Brass", None),
    ]:
        if opt not in df.columns:
            df[opt] = default_val

    df = df.dropna(subset=["Invoice No."]).copy()
    df["Invoice No."] = df["Invoice No."].apply(lambda x: int(x) if isinstance(x, float) and x.is_integer() else str(x).strip())
    df["Qty (Ton)"] = pd.to_numeric(df["Qty (Ton)"], errors="coerce").fillna(0.0)
    df["Rate (₹/Ton)"] = pd.to_numeric(df["Rate (₹/Ton)"], errors="coerce").fillna(0.0)
    df["Invoice Date"] = pd.to_datetime(df["Invoice Date"], errors="coerce")
    df["Dispatch Date"] = pd.to_datetime(df["Dispatch Date"], errors="coerce")
    df["HSN Code"] = df["HSN Code"].fillna("2517").astype(str).str.replace(r"\.0$", "", regex=True)
    df["Material / Metal"] = df["Material / Metal"].astype(str).str.strip()
    df["Party Name"] = df["Party Name"].astype(str).str.strip()
    return df[[
        "Invoice No.", "Invoice Date", "Party Name", "Dispatch Date",
        "Challan No.", "Vehicle No.", "Material / Metal", "HSN Code",
        "Qty (Ton)", "Rate (₹/Ton)", "Royalty Brass"
    ]]


def load_uploaded_excel(uploaded_file):
    xls = pd.ExcelFile(uploaded_file)
    sales_sheet = next((s for s in xls.sheet_names if "sale" in s.lower()), xls.sheet_names[0])
    df_sales = normalize_sales_df(pd.read_excel(xls, sheet_name=sales_sheet))

    party_sheet = next((s for s in xls.sheet_names if "party" in s.lower() or "client" in s.lower()), None)
    if party_sheet:
        df_party = pd.read_excel(xls, sheet_name=party_sheet).dropna(how="all")
    else:
        _, df_party = get_sample_dataframes()
    return df_sales, df_party


# ==============================================================================
# FORMULA-DRIVEN EXCEL GENERATOR (WITH EXCEL TABLES & INSERT-SAFE FORMULAS)
# ==============================================================================
def build_automated_excel(
    df_sales: pd.DataFrame,
    df_party: pd.DataFrame,
    selected_inv_f1,
    selected_inv_f2,
    seller: dict,
    cgst_rate: float,
    sgst_rate: float,
    include_f1: bool = True,
    include_f2: bool = True,
) -> bytes:
    wb = openpyxl.Workbook()

    NAVY_DARK = "1B365D"
    NAVY_MED = "2C4D75"
    SLATE_LIGHT = "EEF2F7"
    ZEBRA_FILL = "F8FAFC"
    INPUT_FILL = "FFF8DC"
    HELPER_FILL = "F1F5F9"
    TOTAL_FILL = "E2E8F0"
    BORDER_COLOR = "CBD5E1"
    TEXT_DARK = "0F172A"
    TEXT_MUTED = "475569"

    thin_side = Side(style="thin", color=BORDER_COLOR)
    med_navy = Side(style="medium", color=NAVY_DARK)
    thin_navy = Side(style="thin", color=NAVY_DARK)
    double_bottom = Side(style="double", color=NAVY_DARK)

    border_grid = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)
    border_total = Border(top=thin_navy, bottom=double_bottom, left=thin_side, right=thin_side)
    border_input = Border(left=med_navy, right=med_navy, top=med_navy, bottom=med_navy)

    font_family = "Calibri"
    LOOKUP_MAX_ROW = max(5000, len(df_sales) + 500)
    F1_INV_CELL = "$L$6"
    F2_INV_CELL = "$F$6"

    # ---------------- 1. Sales_Data ----------------
    ws_sales = wb.active
    ws_sales.title = "Sales_Data"
    ws_sales.views.sheetView[0].showGridLines = True

    sales_headers = [
        "Invoice No.", "Invoice Date", "Party Name", "Dispatch Date",
        "Challan No.", "Vehicle No.", "Material / Metal", "HSN Code",
        "Qty (Ton)", "Rate (₹/Ton)", "Royalty Brass", "Taxable Amount (₹)", "Remarks",
        "Helper: F1 Trip Seq", "Helper: Prod+Rate Key", "Helper: F1 Unique Seq", "Helper: F2 Trip Seq"
    ]
    for c_i, h in enumerate(sales_headers, start=1):
        cell = ws_sales.cell(row=1, column=c_i, value=h)
        cell.font = Font(name=font_family, size=10, bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor=NAVY_DARK if c_i <= 13 else "64748B")
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = border_grid
    ws_sales.row_dimensions[1].height = 28

    for idx, row in enumerate(df_sales.itertuples(index=False), start=2):
        inv_no, inv_dt, party, disp_dt, ch_no, veh_no, mat, hsn, qty, rate, roy = row
        inv_dt_val = inv_dt.date() if pd.notna(inv_dt) and hasattr(inv_dt, "date") else (inv_dt if pd.notna(inv_dt) else None)
        disp_dt_val = disp_dt.date() if pd.notna(disp_dt) and hasattr(disp_dt, "date") else (disp_dt if pd.notna(disp_dt) else None)
        roy_val = None if pd.isna(roy) or str(roy).strip() == "" else roy
        vals = [inv_no, inv_dt_val, party, disp_dt_val, ch_no, veh_no, mat, hsn, float(qty), float(rate), roy_val]

        for c_i, v in enumerate(vals, start=1):
            c = ws_sales.cell(row=idx, column=c_i, value=v)
            c.font = Font(name=font_family, size=10, color=TEXT_DARK)
            c.border = border_grid
            if c_i in (2, 4):
                c.number_format = "dd-mmm-yyyy"
                c.alignment = Alignment(horizontal="center")
            elif c_i in (1, 5, 8, 11):
                c.alignment = Alignment(horizontal="center")
            elif c_i in (9, 10):
                c.number_format = "#,##0.00"
                c.alignment = Alignment(horizontal="right")

        c_amt = ws_sales.cell(row=idx, column=12, value=f'=IF(I{idx}="","",ROUND(I{idx}*J{idx},2))')
        c_amt.font = Font(name=font_family, size=10, color=TEXT_DARK)
        c_amt.number_format = "#,##0.00"
        c_amt.alignment = Alignment(horizontal="right")
        c_amt.border = border_grid

        c_rem = ws_sales.cell(row=idx, column=13, value="")
        c_rem.border = border_grid

        f1_ref = f"'Format_1_Consolidated'!{F1_INV_CELL}" if include_f1 else "0"
        f2_ref = f"'Format_2_Detailed'!{F2_INV_CELL}" if include_f2 else "0"

        h1 = ws_sales.cell(row=idx, column=14, value=f'=IF(AND(A{idx}<>"",A{idx}={f1_ref}),COUNTIF(INDIRECT("A2:A"&ROW()),{f1_ref}),"")')
        h2 = ws_sales.cell(row=idx, column=15, value=f'=IF(A{idx}="","",A{idx}&"|"&G{idx}&"|"&TEXT(J{idx},"0.00"))')
        h3 = ws_sales.cell(row=idx, column=16, value=f'=IF(AND(A{idx}<>"",A{idx}={f1_ref},COUNTIF(INDIRECT("O2:O"&ROW()),O{idx})=1),MAX(INDIRECT("P1:P"&ROW()-1))+1,"")')
        h4 = ws_sales.cell(row=idx, column=17, value=f'=IF(AND(A{idx}<>"",A{idx}={f2_ref}),COUNTIF(INDIRECT("A2:A"&ROW()),{f2_ref}),"")')
        for hc in (h1, h2, h3, h4):
            hc.font = Font(name=font_family, size=9, color=TEXT_MUTED)
            hc.fill = PatternFill("solid", fgColor=HELPER_FILL)
            hc.alignment = Alignment(horizontal="center")
            hc.border = border_grid

    last_sales_row = max(2, len(df_sales) + 1)
    sales_table = Table(displayName="SalesTable", ref=f"A1:Q{last_sales_row}")
    sales_table.tableStyleInfo = TableStyleInfo(name="TableStyleMedium2", showRowStripes=True)
    ws_sales.add_table(sales_table)

    for col_i, w in {1:12,2:14,3:36,4:14,5:12,6:16,7:16,8:11,9:12,10:13,11:13,12:18,13:16,14:15,15:22,16:16,17:15}.items():
        ws_sales.column_dimensions[get_column_letter(col_i)].width = w
    ws_sales.freeze_panes = "A2"

    # ---------------- 2. Party_Master ----------------
    ws_party = wb.create_sheet("Party_Master")
    party_headers = ["Party Name", "Billing Address", "Shipping Address", "GSTIN / PAN", "State", "State Code"]
    for c_i, h in enumerate(party_headers, start=1):
        c = ws_party.cell(row=1, column=c_i, value=h)
        c.font = Font(name=font_family, size=10, bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor=NAVY_DARK)
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = border_grid
    ws_party.row_dimensions[1].height = 26

    for r_i, row in enumerate(df_party.itertuples(index=False), start=2):
        for c_i, v in enumerate(list(row)[:6], start=1):
            c = ws_party.cell(row=r_i, column=c_i, value="" if pd.isna(v) else v)
            c.font = Font(name=font_family, size=10, color=TEXT_DARK)
            c.border = border_grid
            c.alignment = Alignment(horizontal="center" if c_i in (4,5,6) else "left", vertical="center", wrap_text=True)
        ws_party.row_dimensions[r_i].height = 28

    last_party_row = max(2, len(df_party) + 1)
    party_table = Table(displayName="PartyTable", ref=f"A1:F{last_party_row}")
    party_table.tableStyleInfo = TableStyleInfo(name="TableStyleMedium2", showRowStripes=True)
    ws_party.add_table(party_table)
    for col_i, w in {1:38, 2:52, 3:46, 4:22, 5:16, 6:12}.items():
        ws_party.column_dimensions[get_column_letter(col_i)].width = w
    ws_party.freeze_panes = "A2"

    # ---------------- 3. Format_1_Consolidated ----------------
    if include_f1:
        ws1 = wb.create_sheet("Format_1_Consolidated")
        ws1.views.sheetView[0].showGridLines = False

        ws1.merge_cells("A1:I1")
        ws1["A1"] = seller["name"]
        ws1["A1"].font = Font(name=font_family, size=18, bold=True, color="FFFFFF")
        ws1["A1"].fill = PatternFill("solid", fgColor=NAVY_DARK)
        ws1["A1"].alignment = Alignment(horizontal="left", vertical="center", indent=1)

        ws1.merge_cells("J1:N1")
        ws1["J1"] = "TAX INVOICE"
        ws1["J1"].font = Font(name=font_family, size=16, bold=True, color="FFFFFF")
        ws1["J1"].fill = PatternFill("solid", fgColor=NAVY_DARK)
        ws1["J1"].alignment = Alignment(horizontal="right", vertical="center", indent=1)
        ws1.row_dimensions[1].height = 28

        ws1.merge_cells("A2:I2")
        ws1["A2"] = seller["tagline"]
        ws1["A2"].font = Font(name=font_family, size=10, italic=True, color="E2E8F0")
        ws1["A2"].fill = PatternFill("solid", fgColor=NAVY_MED)
        ws1["A2"].alignment = Alignment(horizontal="left", vertical="center", indent=1)

        ws1.merge_cells("J2:N2")
        ws1["J2"] = f"GSTIN: {seller['gstin']}"
        ws1["J2"].font = Font(name=font_family, size=10, bold=True, color="FFFFFF")
        ws1["J2"].fill = PatternFill("solid", fgColor=NAVY_MED)
        ws1["J2"].alignment = Alignment(horizontal="right", vertical="center", indent=1)
        ws1.row_dimensions[2].height = 18

        ws1.merge_cells("A3:I3")
        ws1["A3"] = f"{seller['address']} | Contact: {seller['contact']}"
        ws1["A3"].font = Font(name=font_family, size=8.5, color=TEXT_DARK)
        ws1["A3"].fill = PatternFill("solid", fgColor=SLATE_LIGHT)
        ws1["A3"].alignment = Alignment(horizontal="left", vertical="center", indent=1)

        ws1.merge_cells("J3:N3")
        ws1["J3"] = f"PAN: {seller['pan']}"
        ws1["J3"].font = Font(name=font_family, size=9, bold=True, color=TEXT_DARK)
        ws1["J3"].fill = PatternFill("solid", fgColor=SLATE_LIGHT)
        ws1["J3"].alignment = Alignment(horizontal="right", vertical="center", indent=1)
        ws1.row_dimensions[3].height = 18
        ws1.row_dimensions[4].height = 6

        ws1.merge_cells("A5:H5")
        ws1["A5"] = "BILLED TO (CLIENT DETAILS)"
        ws1["A5"].font = Font(name=font_family, size=9.5, bold=True, color="FFFFFF")
        ws1["A5"].fill = PatternFill("solid", fgColor=NAVY_DARK)
        ws1["A5"].alignment = Alignment(horizontal="left", vertical="center", indent=1)

        ws1.merge_cells("I5:N5")
        ws1["I5"] = "INVOICE & SUPPLY SUMMARY  (Type Invoice No. in Yellow Box)"
        ws1["I5"].font = Font(name=font_family, size=9.5, bold=True, color="FFFFFF")
        ws1["I5"].fill = PatternFill("solid", fgColor=NAVY_DARK)
        ws1["I5"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
        ws1.row_dimensions[5].height = 20

        ws1.merge_cells("A6:H6")
        ws1["A6"] = f'=IFERROR(INDEX(Sales_Data!$C$2:$C${LOOKUP_MAX_ROW},MATCH({F1_INV_CELL},Sales_Data!$A$2:$A${LOOKUP_MAX_ROW},0)),"Invoice Not Found")'
        ws1["A6"].font = Font(name=font_family, size=11, bold=True, color=NAVY_DARK)
        ws1["A6"].alignment = Alignment(horizontal="left", vertical="center", indent=1)

        ws1.merge_cells("A7:H8")
        ws1["A7"] = '=IFERROR(VLOOKUP(A6,Party_Master!$A$2:$F$500,2,FALSE),"")'
        ws1["A7"].font = Font(name=font_family, size=9.5, color=TEXT_DARK)
        ws1["A7"].alignment = Alignment(horizontal="left", vertical="center", wrap_text=True, indent=1)

        ws1.merge_cells("A9:H9")
        ws1["A9"] = '=IF(A6="Invoice Not Found","","GSTIN / PAN: "&IFERROR(VLOOKUP(A6,Party_Master!$A$2:$F$500,4,FALSE),"")&"  |  State: "&IFERROR(VLOOKUP(A6,Party_Master!$A$2:$F$500,5,FALSE),"")&" ("&IFERROR(VLOOKUP(A6,Party_Master!$A$2:$F$500,6,FALSE),"")&")")'
        ws1["A9"].font = Font(name=font_family, size=9, bold=True, color=TEXT_DARK)
        ws1["A9"].alignment = Alignment(horizontal="left", vertical="center", indent=1)

        meta_f1 = [
            (6, "Invoice No. :", selected_inv_f1, True),
            (7, "Invoice Date :", f'=IFERROR(INDEX(Sales_Data!$B$2:$B${LOOKUP_MAX_ROW},MATCH({F1_INV_CELL},Sales_Data!$A$2:$A${LOOKUP_MAX_ROW},0)),"")', False),
            (8, "Total Challans / Trips :", f'=IF(COUNTIF(Sales_Data!$A$2:$A${LOOKUP_MAX_ROW},{F1_INV_CELL})=0,"",COUNTIF(Sales_Data!$A$2:$A${LOOKUP_MAX_ROW},{F1_INV_CELL})&" Trips (Listed Below)")', False),
            (9, "Billing Period :", '=IF(COUNT(B26:B40,I26:I40)=0,"",TEXT(MIN(B26:B40,I26:I40),"dd-mmm-yyyy")&" to "&TEXT(MAX(B26:B40,I26:I40),"dd-mmm-yyyy"))', False),
        ]
        for r_n, lbl, val, is_inp in meta_f1:
            ws1.merge_cells(start_row=r_n, start_column=9, end_row=r_n, end_column=11)
            ws1.merge_cells(start_row=r_n, start_column=12, end_row=r_n, end_column=14)
            cl = ws1.cell(row=r_n, column=9, value=lbl)
            cl.font = Font(name=font_family, size=9.5, bold=True, color=TEXT_MUTED)
            cl.alignment = Alignment(horizontal="left", vertical="center", indent=1)
            cv = ws1.cell(row=r_n, column=12, value=val)
            cv.font = Font(name=font_family, size=11 if is_inp else 9.5, bold=True, color=NAVY_DARK if is_inp else TEXT_DARK)
            cv.alignment = Alignment(horizontal="center" if is_inp else "right", vertical="center")
            if is_inp:
                cv.fill = PatternFill("solid", fgColor=INPUT_FILL)
            if r_n == 7:
                cv.number_format = "dd/mm/yyyy"
            ws1.row_dimensions[r_n].height = 20 if is_inp else 18

        for r_n in range(6, 10):
            for c_n in range(1, 15):
                ws1.cell(row=r_n, column=c_n).border = border_grid
        for c_n in range(12, 15):
            ws1.cell(row=6, column=c_n).border = border_input
        ws1.row_dimensions[10].height = 6

        mat_headers = [
            (1, 1, "Sr."), (2, 6, "Material / Product Description"), (7, 7, "Trips"),
            (8, 9, "HSN Code"), (10, 11, "Total Qty (Ton)"), (12, 12, "Rate (₹/Ton)"), (13, 14, "Amount (₹)")
        ]
        for c1, c2, txt in mat_headers:
            if c2 > c1:
                ws1.merge_cells(start_row=11, start_column=c1, end_row=11, end_column=c2)
            cell = ws1.cell(row=11, column=c1, value=txt)
            cell.font = Font(name=font_family, size=9.5, bold=True, color="FFFFFF")
            cell.fill = PatternFill("solid", fgColor=NAVY_DARK)
            cell.alignment = Alignment(horizontal="center", vertical="center")
            for cc in range(c1, c2 + 1):
                ws1.cell(row=11, column=cc).border = border_grid
        ws1.row_dimensions[11].height = 22

        for idx, r_n in enumerate(range(12, 22), start=1):
            for c1, c2, _ in mat_headers:
                if c2 > c1:
                    ws1.merge_cells(start_row=r_n, start_column=c1, end_row=r_n, end_column=c2)
                for cc in range(c1, c2 + 1):
                    c = ws1.cell(row=r_n, column=cc)
                    c.border = border_grid
                    if idx % 2 == 0:
                        c.fill = PatternFill("solid", fgColor=ZEBRA_FILL)

            ws1.cell(row=r_n, column=1, value=f'=IF(B{r_n}="","",{idx})').alignment = Alignment(horizontal="center", vertical="center")
            c_mat = ws1.cell(row=r_n, column=2, value=f'=IFERROR(INDEX(Sales_Data!$G$2:$G${LOOKUP_MAX_ROW},MATCH({idx},Sales_Data!$P$2:$P${LOOKUP_MAX_ROW},0)),"")')
            c_mat.alignment = Alignment(horizontal="left", vertical="center", indent=1)
            c_mat.font = Font(name=font_family, size=9.5, bold=True, color=TEXT_DARK)

            c_trp = ws1.cell(row=r_n, column=7, value=f'=IF(B{r_n}="","",COUNTIFS(Sales_Data!$A$2:$A${LOOKUP_MAX_ROW},{F1_INV_CELL},Sales_Data!$G$2:$G${LOOKUP_MAX_ROW},B{r_n},Sales_Data!$J$2:$J${LOOKUP_MAX_ROW},L{r_n}))')
            c_trp.alignment = Alignment(horizontal="center", vertical="center")

            c_hsn = ws1.cell(row=r_n, column=8, value=f'=IFERROR(INDEX(Sales_Data!$H$2:$H${LOOKUP_MAX_ROW},MATCH({idx},Sales_Data!$P$2:$P${LOOKUP_MAX_ROW},0)),"")')
            c_hsn.alignment = Alignment(horizontal="center", vertical="center")

            c_qty = ws1.cell(row=r_n, column=10, value=f'=IF(B{r_n}="","",SUMIFS(Sales_Data!$I$2:$I${LOOKUP_MAX_ROW},Sales_Data!$A$2:$A${LOOKUP_MAX_ROW},{F1_INV_CELL},Sales_Data!$G$2:$G${LOOKUP_MAX_ROW},B{r_n},Sales_Data!$J$2:$J${LOOKUP_MAX_ROW},L{r_n}))')
            c_qty.alignment = Alignment(horizontal="right", vertical="center")
            c_qty.number_format = "#,##0.00"

            c_rt = ws1.cell(row=r_n, column=12, value=f'=IFERROR(INDEX(Sales_Data!$J$2:$J${LOOKUP_MAX_ROW},MATCH({idx},Sales_Data!$P$2:$P${LOOKUP_MAX_ROW},0)),"")')
            c_rt.alignment = Alignment(horizontal="right", vertical="center")
            c_rt.number_format = "#,##0.00"

            c_am = ws1.cell(row=r_n, column=13, value=f'=IF(B{r_n}="","",ROUND(J{r_n}*L{r_n},2))')
            c_am.alignment = Alignment(horizontal="right", vertical="center")
            c_am.number_format = "#,##0.00"
            c_am.font = Font(name=font_family, size=9.5, bold=True, color=TEXT_DARK)
            ws1.row_dimensions[r_n].height = 17

        ws1.merge_cells("A22:F22")
        ws1["A22"] = '=IF(SUM(G12:G21)=0,"Total Consolidated Quantity","Total Consolidated Quantity ("&SUM(G12:G21)&" Trips)")'
        ws1["A22"].alignment = Alignment(horizontal="right", vertical="center")
        ws1["A22"].font = Font(name=font_family, size=9.5, bold=True, color=NAVY_DARK)

        ws1["G22"] = "=SUM(G12:G21)"
        ws1["G22"].alignment = Alignment(horizontal="center", vertical="center")
        ws1["G22"].font = Font(name=font_family, size=9.5, bold=True, color=NAVY_DARK)

        ws1.merge_cells("H22:I22")
        ws1.merge_cells("J22:K22")
        ws1["J22"] = "=SUM(J12:J21)"
        ws1["J22"].alignment = Alignment(horizontal="right", vertical="center")
        ws1["J22"].number_format = '#,##0.00" Ton"'
        ws1["J22"].font = Font(name=font_family, size=9.5, bold=True, color=NAVY_DARK)

        ws1.merge_cells("M22:N22")
        ws1["M22"] = "=SUM(M12:M21)"
        ws1["M22"].alignment = Alignment(horizontal="right", vertical="center")
        ws1["M22"].number_format = "#,##0.00"
        ws1["M22"].font = Font(name=font_family, size=10, bold=True, color=NAVY_DARK)

        for cc in range(1, 15):
            c = ws1.cell(row=22, column=cc)
            c.fill = PatternFill("solid", fgColor=TOTAL_FILL)
            c.border = border_total
        ws1.row_dimensions[22].height = 20
        ws1.row_dimensions[23].height = 6

        ws1.merge_cells("A24:N24")
        ws1["A24"] = "TRIP-WISE DISPATCH & CHALLAN DETAILS  (All weights verified as per weighbridge challans)"
        ws1["A24"].font = Font(name=font_family, size=9.5, bold=True, color="FFFFFF")
        ws1["A24"].fill = PatternFill("solid", fgColor=NAVY_DARK)
        ws1["A24"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
        ws1.row_dimensions[24].height = 19

        disp_cols = ["Sr", "Date", "Ch.", "Vehicle No.", "Metal", "Ton", "Roy"]
        for block in range(2):
            off = block * 7
            for ci, txt in enumerate(disp_cols, start=1):
                c = ws1.cell(row=25, column=off + ci, value=txt)
                c.font = Font(name=font_family, size=8.5, bold=True, color=NAVY_DARK)
                c.fill = PatternFill("solid", fgColor=SLATE_LIGHT)
                c.alignment = Alignment(horizontal="center", vertical="center")
                c.border = border_grid
        ws1.row_dimensions[25].height = 18

        for i in range(15):
            r_n = 26 + i
            ws1.row_dimensions[r_n].height = 16
            for block in range(2):
                trip_no = i + 1 + (block * 15)
                off = block * 7
                c1 = ws1.cell(row=r_n, column=off+1, value=f'=IF(ISNUMBER(MATCH({trip_no},Sales_Data!$N$2:$N${LOOKUP_MAX_ROW},0)),{trip_no},"")')
                c2 = ws1.cell(row=r_n, column=off+2, value=f'=IFERROR(INDEX(Sales_Data!$D$2:$D${LOOKUP_MAX_ROW},MATCH({trip_no},Sales_Data!$N$2:$N${LOOKUP_MAX_ROW},0)),"")')
                c2.number_format = "dd-mmm-yy"
                c3 = ws1.cell(row=r_n, column=off+3, value=f'=IFERROR(INDEX(Sales_Data!$E$2:$E${LOOKUP_MAX_ROW},MATCH({trip_no},Sales_Data!$N$2:$N${LOOKUP_MAX_ROW},0)),"")')
                c4 = ws1.cell(row=r_n, column=off+4, value=f'=IFERROR(INDEX(Sales_Data!$F$2:$F${LOOKUP_MAX_ROW},MATCH({trip_no},Sales_Data!$N$2:$N${LOOKUP_MAX_ROW},0)),"")')
                c5 = ws1.cell(row=r_n, column=off+5, value=f'=IFERROR(INDEX(Sales_Data!$G$2:$G${LOOKUP_MAX_ROW},MATCH({trip_no},Sales_Data!$N$2:$N${LOOKUP_MAX_ROW},0)),"")')
                c6 = ws1.cell(row=r_n, column=off+6, value=f'=IFERROR(INDEX(Sales_Data!$I$2:$I${LOOKUP_MAX_ROW},MATCH({trip_no},Sales_Data!$N$2:$N${LOOKUP_MAX_ROW},0)),"")')
                c6.number_format = "0.00"
                c7 = ws1.cell(row=r_n, column=off+7, value=f'=IFERROR(IF(INDEX(Sales_Data!$K$2:$K${LOOKUP_MAX_ROW},MATCH({trip_no},Sales_Data!$N$2:$N${LOOKUP_MAX_ROW},0))="","",INDEX(Sales_Data!$K$2:$K${LOOKUP_MAX_ROW},MATCH({trip_no},Sales_Data!$N$2:$N${LOOKUP_MAX_ROW},0))),"")')
                for ci, c in enumerate((c1, c2, c3, c4, c5, c6, c7), start=1):
                    c.font = Font(name=font_family, size=8.5, color=TEXT_DARK)
                    c.border = border_grid
                    c.alignment = Alignment(horizontal="right" if ci == 6 else "center", vertical="center")
                    if i % 2 == 1:
                        c.fill = PatternFill("solid", fgColor=ZEBRA_FILL)

        ws1.row_dimensions[41].height = 6
        ws1.merge_cells("A42:H42")
        ws1["A42"] = "TOTAL AMOUNT CHARGEABLE (IN WORDS)"
        ws1["A42"].font = Font(name=font_family, size=8.5, bold=True, color=NAVY_DARK)
        ws1["A42"].fill = PatternFill("solid", fgColor=SLATE_LIGHT)
        ws1["A42"].alignment = Alignment(horizontal="left", vertical="center", indent=1)

        ws1.merge_cells("A43:H45")
        ws1["A43"] = make_inr_words_excel_formula("L46")
        ws1["A43"].font = Font(name=font_family, size=10, bold=True, italic=True, color=TEXT_DARK)
        ws1["A43"].alignment = Alignment(horizontal="left", vertical="center", wrap_text=True, indent=1)

        ws1.merge_cells("A46:H46")
        ws1["A46"] = "E. & O.E. | Tax Payable on Reverse Charge: No"
        ws1["A46"].font = Font(name=font_family, size=8, italic=True, color=TEXT_MUTED)
        ws1["A46"].alignment = Alignment(horizontal="left", vertical="center", indent=1)

        tax_f1 = [
            (42, "Taxable / Gross Total", "=M22", False),
            (43, f"Add: CGST @ {cgst_rate}%", f"=ROUND(L42*{cgst_rate/100},2)", False),
            (44, f"Add: SGST @ {sgst_rate}%", f"=ROUND(L42*{sgst_rate/100},2)", False),
            (45, "Round Off", "=ROUND(L42+L43+L44,0)-(L42+L43+L44)", False),
            (46, "Grand Total (₹)", "=ROUND(L42+L43+L44,0)", True),
        ]
        for r_n, lbl, fm, is_g in tax_f1:
            ws1.merge_cells(start_row=r_n, start_column=9, end_row=r_n, end_column=11)
            ws1.merge_cells(start_row=r_n, start_column=12, end_row=r_n, end_column=14)
            cl = ws1.cell(row=r_n, column=9, value=lbl)
            cv = ws1.cell(row=r_n, column=12, value=fm)
            cl.font = Font(name=font_family, size=10 if is_g else 9.5, bold=is_g, color="FFFFFF" if is_g else TEXT_DARK)
            cv.font = Font(name=font_family, size=11 if is_g else 9.5, bold=True, color="FFFFFF" if is_g else TEXT_DARK)
            cl.alignment = Alignment(horizontal="left", vertical="center", indent=1)
            cv.alignment = Alignment(horizontal="right", vertical="center")
            cv.number_format = "₹#,##0.00" if is_g else "#,##0.00"
            if is_g:
                for cc in range(9, 15):
                    ws1.cell(row=r_n, column=cc).fill = PatternFill("solid", fgColor=NAVY_DARK)
            ws1.row_dimensions[r_n].height = 22 if is_g else 18

        for r_n in range(42, 47):
            for c_n in range(1, 15):
                ws1.cell(row=r_n, column=c_n).border = border_grid

        ws1.row_dimensions[47].height = 6
        ws1.merge_cells("A48:H48")
        ws1["A48"] = "BANK DETAILS FOR RTGS / NEFT"
        ws1["A48"].font = Font(name=font_family, size=9, bold=True, color="FFFFFF")
        ws1["A48"].fill = PatternFill("solid", fgColor=NAVY_MED)
        ws1["A48"].alignment = Alignment(horizontal="left", vertical="center", indent=1)

        ws1.merge_cells("I48:N48")
        ws1["I48"] = f"For {seller['name']}"
        ws1["I48"].font = Font(name=font_family, size=9.5, bold=True, color="FFFFFF")
        ws1["I48"].fill = PatternFill("solid", fgColor=NAVY_MED)
        ws1["I48"].alignment = Alignment(horizontal="center", vertical="center")
        ws1.row_dimensions[48].height = 18

        for r_n, txt in [
            (49, f"Account Name: {seller['name']}   |   Account Type: {seller['acc_type']}"),
            (50, f"Bank & Branch: {seller['bank']}"),
            (51, f"Account No.: {seller['acc_no']}   |   IFSC Code: {seller['ifsc']}"),
            (52, "Terms: Goods once sold will not be taken back. Interest @ 18% p.a. after due date. Subject to Bhiwandi/Thane Jurisdiction."),
        ]:
            ws1.merge_cells(start_row=r_n, start_column=1, end_row=r_n, end_column=8)
            c = ws1.cell(row=r_n, column=1, value=txt)
            c.font = Font(name=font_family, size=8 if r_n == 52 else 9, bold=(r_n in (49, 51)), color=TEXT_MUTED if r_n == 52 else TEXT_DARK)
            c.alignment = Alignment(horizontal="left", vertical="center", indent=1)
            ws1.row_dimensions[r_n].height = 16

        ws1.merge_cells("I49:N51")
        ws1.merge_cells("I52:N52")
        ws1["I52"] = "Authorized Signatory"
        ws1["I52"].font = Font(name=font_family, size=9.5, bold=True, color=NAVY_DARK)
        ws1["I52"].alignment = Alignment(horizontal="center", vertical="center")
        for r_n in range(48, 53):
            for c_n in range(1, 15):
                ws1.cell(row=r_n, column=c_n).border = border_grid

        for col_i, w in {1:4.5,2:10.5,3:6,4:13.5,5:9,6:7.5,7:5.5,8:4.5,9:10.5,10:6,11:13.5,12:9,13:7.5,14:5.5}.items():
            ws1.column_dimensions[get_column_letter(col_i)].width = w
        ws1.page_setup.orientation = ws1.ORIENTATION_PORTRAIT
        ws1.page_setup.paperSize = ws1.PAPERSIZE_A4
        ws1.sheet_properties.pageSetUpPr.fitToPage = True
        ws1.page_setup.fitToWidth = 1
        ws1.page_setup.fitToHeight = 1

    # ---------------- 4. Format_2_Detailed ----------------
    if include_f2:
        ws2 = wb.create_sheet("Format_2_Detailed")
        ws2.views.sheetView[0].showGridLines = False

        ws2.merge_cells("A1:E1")
        ws2["A1"] = seller["name"]
        ws2["A1"].font = Font(name=font_family, size=18, bold=True, color="FFFFFF")
        ws2["A1"].fill = PatternFill("solid", fgColor=NAVY_DARK)
        ws2["A1"].alignment = Alignment(horizontal="left", vertical="center", indent=1)

        ws2.merge_cells("F1:H1")
        ws2["F1"] = "TAX INVOICE"
        ws2["F1"].font = Font(name=font_family, size=16, bold=True, color="FFFFFF")
        ws2["F1"].fill = PatternFill("solid", fgColor=NAVY_DARK)
        ws2["F1"].alignment = Alignment(horizontal="right", vertical="center", indent=1)
        ws2.row_dimensions[1].height = 28

        ws2.merge_cells("A2:E2")
        ws2["A2"] = seller["tagline"]
        ws2["A2"].font = Font(name=font_family, size=10, italic=True, color="E2E8F0")
        ws2["A2"].fill = PatternFill("solid", fgColor=NAVY_MED)
        ws2["A2"].alignment = Alignment(horizontal="left", vertical="center", indent=1)

        ws2.merge_cells("F2:H2")
        ws2["F2"] = f"GSTIN: {seller['gstin']}"
        ws2["F2"].font = Font(name=font_family, size=10, bold=True, color="FFFFFF")
        ws2["F2"].fill = PatternFill("solid", fgColor=NAVY_MED)
        ws2["F2"].alignment = Alignment(horizontal="right", vertical="center", indent=1)
        ws2.row_dimensions[2].height = 18

        ws2.merge_cells("A3:E3")
        ws2["A3"] = f"{seller['address']} | {seller['contact']}"
        ws2["A3"].font = Font(name=font_family, size=8.5, color=TEXT_DARK)
        ws2["A3"].fill = PatternFill("solid", fgColor=SLATE_LIGHT)
        ws2["A3"].alignment = Alignment(horizontal="left", vertical="center", indent=1)

        ws2.merge_cells("F3:H3")
        ws2["F3"] = f"PAN: {seller['pan']}"
        ws2["F3"].font = Font(name=font_family, size=9, bold=True, color=TEXT_DARK)
        ws2["F3"].fill = PatternFill("solid", fgColor=SLATE_LIGHT)
        ws2["F3"].alignment = Alignment(horizontal="right", vertical="center", indent=1)
        ws2.row_dimensions[3].height = 18
        ws2.row_dimensions[4].height = 6

        ws2.merge_cells("A5:D5")
        ws2["A5"] = "BILLED TO (PARTY DETAILS)"
        ws2["A5"].font = Font(name=font_family, size=9.5, bold=True, color="FFFFFF")
        ws2["A5"].fill = PatternFill("solid", fgColor=NAVY_DARK)
        ws2["A5"].alignment = Alignment(horizontal="left", vertical="center", indent=1)

        ws2.merge_cells("E5:H5")
        ws2["E5"] = "INVOICE DETAILS  (Type Bill No. in Yellow Box)"
        ws2["E5"].font = Font(name=font_family, size=9.5, bold=True, color="FFFFFF")
        ws2["E5"].fill = PatternFill("solid", fgColor=NAVY_DARK)
        ws2["E5"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
        ws2.row_dimensions[5].height = 20

        ws2.merge_cells("A6:D6")
        ws2["A6"] = f'=IFERROR(INDEX(Sales_Data!$C$2:$C${LOOKUP_MAX_ROW},MATCH({F2_INV_CELL},Sales_Data!$A$2:$A${LOOKUP_MAX_ROW},0)),"Invoice Not Found")'
        ws2["A6"].font = Font(name=font_family, size=11, bold=True, color=NAVY_DARK)
        ws2["A6"].alignment = Alignment(horizontal="left", vertical="center", indent=1)

        ws2.merge_cells("A7:D8")
        ws2["A7"] = '=IFERROR(VLOOKUP(A6,Party_Master!$A$2:$F$500,2,FALSE),"")'
        ws2["A7"].font = Font(name=font_family, size=9.5, color=TEXT_DARK)
        ws2["A7"].alignment = Alignment(horizontal="left", vertical="center", wrap_text=True, indent=1)

        ws2.merge_cells("A9:D9")
        ws2["A9"] = '=IF(A6="Invoice Not Found","","GST NO. / PAN NO.: "&IFERROR(VLOOKUP(A6,Party_Master!$A$2:$F$500,4,FALSE),""))'
        ws2["A9"].font = Font(name=font_family, size=9.5, bold=True, color=TEXT_DARK)
        ws2["A9"].alignment = Alignment(horizontal="left", vertical="center", indent=1)

        meta_f2 = [
            (6, "Bill No. :", selected_inv_f2, True),
            (7, "Date :", f'=IFERROR(INDEX(Sales_Data!$B$2:$B${LOOKUP_MAX_ROW},MATCH({F2_INV_CELL},Sales_Data!$A$2:$A${LOOKUP_MAX_ROW},0)),"")', False),
            (8, "Shipping Address :", '=IFERROR(VLOOKUP(A6,Party_Master!$A$2:$F$500,5,FALSE),"")', False),
            (9, "Challan / Vehicle :", f'=IF(COUNTIF(Sales_Data!$A$2:$A${LOOKUP_MAX_ROW},{F2_INV_CELL})=0,"","Attached ("&COUNTIF(Sales_Data!$A$2:$A${LOOKUP_MAX_ROW},{F2_INV_CELL})&" Trips)")', False),
        ]
        for r_n, lbl, val, is_inp in meta_f2:
            ws2.merge_cells(start_row=r_n, start_column=6, end_row=r_n, end_column=8)
            cl = ws2.cell(row=r_n, column=5, value=lbl)
            cl.font = Font(name=font_family, size=9.5, bold=True, color=TEXT_MUTED)
            cl.alignment = Alignment(horizontal="left", vertical="center", indent=1)
            cv = ws2.cell(row=r_n, column=6, value=val)
            cv.font = Font(name=font_family, size=11 if is_inp else 9.5, bold=True, color=NAVY_DARK if is_inp else TEXT_DARK)
            cv.alignment = Alignment(horizontal="center" if is_inp else "right", vertical="center")
            if is_inp:
                cv.fill = PatternFill("solid", fgColor=INPUT_FILL)
            if r_n == 7:
                cv.number_format = "dd/mm/yyyy"
            ws2.row_dimensions[r_n].height = 20 if is_inp else 18

        for r_n in range(6, 10):
            for c_n in range(1, 9):
                ws2.cell(row=r_n, column=c_n).border = border_grid
        for c_n in range(6, 9):
            ws2.cell(row=6, column=c_n).border = border_input
        ws2.row_dimensions[10].height = 6

        for ci, txt in enumerate(["Sr.", "DATE", "VEHICLE NO.", "CH. NO.", "METAL", "TON", "RATE (₹)", "AMOUNT (₹)"], start=1):
            c = ws2.cell(row=11, column=ci, value=txt)
            c.font = Font(name=font_family, size=9.5, bold=True, color="FFFFFF")
            c.fill = PatternFill("solid", fgColor=NAVY_DARK)
            c.alignment = Alignment(horizontal="center", vertical="center")
            c.border = border_grid
        ws2.row_dimensions[11].height = 22

        F2_START, F2_END = 12, 36
        for idx, r_n in enumerate(range(F2_START, F2_END + 1), start=1):
            ws2.row_dimensions[r_n].height = 17
            c1 = ws2.cell(row=r_n, column=1, value=f'=IF(ISNUMBER(MATCH({idx},Sales_Data!$Q$2:$Q${LOOKUP_MAX_ROW},0)),{idx},"")')
            c2 = ws2.cell(row=r_n, column=2, value=f'=IFERROR(INDEX(Sales_Data!$D$2:$D${LOOKUP_MAX_ROW},MATCH({idx},Sales_Data!$Q$2:$Q${LOOKUP_MAX_ROW},0)),"")')
            c2.number_format = "dd-mmm-yy"
            c3 = ws2.cell(row=r_n, column=3, value=f'=IFERROR(INDEX(Sales_Data!$F$2:$F${LOOKUP_MAX_ROW},MATCH({idx},Sales_Data!$Q$2:$Q${LOOKUP_MAX_ROW},0)),"")')
            c4 = ws2.cell(row=r_n, column=4, value=f'=IFERROR(INDEX(Sales_Data!$E$2:$E${LOOKUP_MAX_ROW},MATCH({idx},Sales_Data!$Q$2:$Q${LOOKUP_MAX_ROW},0)),"")')
            c5 = ws2.cell(row=r_n, column=5, value=f'=IFERROR(INDEX(Sales_Data!$G$2:$G${LOOKUP_MAX_ROW},MATCH({idx},Sales_Data!$Q$2:$Q${LOOKUP_MAX_ROW},0)),"")')
            c6 = ws2.cell(row=r_n, column=6, value=f'=IFERROR(INDEX(Sales_Data!$I$2:$I${LOOKUP_MAX_ROW},MATCH({idx},Sales_Data!$Q$2:$Q${LOOKUP_MAX_ROW},0)),"")')
            c6.number_format = "#,##0.00"
            c7 = ws2.cell(row=r_n, column=7, value=f'=IFERROR(INDEX(Sales_Data!$J$2:$J${LOOKUP_MAX_ROW},MATCH({idx},Sales_Data!$Q$2:$Q${LOOKUP_MAX_ROW},0)),"")')
            c7.number_format = "#,##0.00"
            c8 = ws2.cell(row=r_n, column=8, value=f'=IF(F{r_n}="","",ROUND(F{r_n}*G{r_n},2))')
            c8.number_format = "#,##0.00"
            for ci, c in enumerate((c1, c2, c3, c4, c5, c6, c7, c8), start=1):
                c.font = Font(name=font_family, size=9.5, bold=(ci == 8), color=TEXT_DARK)
                c.border = border_grid
                c.alignment = Alignment(horizontal="right" if ci in (6, 7, 8) else "center", vertical="center")
                if idx % 2 == 0:
                    c.fill = PatternFill("solid", fgColor=ZEBRA_FILL)

        ws2.merge_cells("A37:E37")
        ws2["A37"] = "Total Quantity & Gross Taxable Value"
        ws2["A37"].font = Font(name=font_family, size=9.5, bold=True, color=NAVY_DARK)
        ws2["A37"].alignment = Alignment(horizontal="right", vertical="center")
        ws2["F37"] = "=SUM(F12:F36)"
        ws2["F37"].number_format = '#,##0.00" Ton"'
        ws2["F37"].font = Font(name=font_family, size=9.5, bold=True, color=NAVY_DARK)
        ws2["F37"].alignment = Alignment(horizontal="right", vertical="center")
        ws2["H37"] = "=SUM(H12:H36)"
        ws2["H37"].number_format = "#,##0.00"
        ws2["H37"].font = Font(name=font_family, size=10, bold=True, color=NAVY_DARK)
        ws2["H37"].alignment = Alignment(horizontal="right", vertical="center")
        for cc in range(1, 9):
            c = ws2.cell(row=37, column=cc)
            c.fill = PatternFill("solid", fgColor=TOTAL_FILL)
            c.border = border_total
        ws2.row_dimensions[37].height = 20

        ws2.merge_cells("A38:E38")
        ws2["A38"] = "Amount Chargeable (In Words)"
        ws2["A38"].font = Font(name=font_family, size=9, bold=True, color=NAVY_DARK)
        ws2["A38"].fill = PatternFill("solid", fgColor=SLATE_LIGHT)
        ws2["A38"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
        ws2.merge_cells("A39:E42")
        ws2["A39"] = make_inr_words_excel_formula("H42")
        ws2["A39"].font = Font(name=font_family, size=10, bold=True, italic=True, color=TEXT_DARK)
        ws2["A39"].alignment = Alignment(horizontal="left", vertical="center", wrap_text=True, indent=1)

        tax_f2 = [
            (38, "Gross Total", "=H37", False),
            (39, f"CGST @ {cgst_rate}%", f"=ROUND(H38*{cgst_rate/100},2)", False),
            (40, f"SGST @ {sgst_rate}%", f"=ROUND(H38*{sgst_rate/100},2)", False),
            (41, "Round Off", "=ROUND(H38+H39+H40,0)-(H38+H39+H40)", False),
            (42, "Grand Total (₹)", "=ROUND(H38+H39+H40,0)", True),
        ]
        for r_n, lbl, fm, is_g in tax_f2:
            ws2.merge_cells(start_row=r_n, start_column=6, end_row=r_n, end_column=7)
            cl = ws2.cell(row=r_n, column=6, value=lbl)
            cv = ws2.cell(row=r_n, column=8, value=fm)
            cl.font = Font(name=font_family, size=10 if is_g else 9.5, bold=is_g, color="FFFFFF" if is_g else TEXT_DARK)
            cv.font = Font(name=font_family, size=11 if is_g else 9.5, bold=True, color="FFFFFF" if is_g else TEXT_DARK)
            cl.alignment = Alignment(horizontal="left", vertical="center", indent=1)
            cv.alignment = Alignment(horizontal="right", vertical="center")
            cv.number_format = "₹#,##0.00" if is_g else "#,##0.00"
            if is_g:
                for cc in range(6, 9):
                    ws2.cell(row=r_n, column=cc).fill = PatternFill("solid", fgColor=NAVY_DARK)
            ws2.row_dimensions[r_n].height = 22 if is_g else 18

        for r_n in range(38, 43):
            for c_n in range(1, 9):
                ws2.cell(row=r_n, column=c_n).border = border_grid

        ws2.row_dimensions[43].height = 6
        ws2.merge_cells("A44:E44")
        ws2["A44"] = "Bank Details:"
        ws2["A44"].font = Font(name=font_family, size=9.5, bold=True, color="FFFFFF")
        ws2["A44"].fill = PatternFill("solid", fgColor=NAVY_MED)
        ws2["A44"].alignment = Alignment(horizontal="left", vertical="center", indent=1)

        ws2.merge_cells("F44:H44")
        ws2["F44"] = f"For: {seller['name']}"
        ws2["F44"].font = Font(name=font_family, size=9.5, bold=True, color="FFFFFF")
        ws2["F44"].fill = PatternFill("solid", fgColor=NAVY_MED)
        ws2["F44"].alignment = Alignment(horizontal="center", vertical="center")
        ws2.row_dimensions[44].height = 19

        for r_n, txt in [
            (45, f"Name: {seller['name']}   |   Account Type: {seller['acc_type']}"),
            (46, f"Bank Name: {seller['bank']}"),
            (47, f"Account No.: {seller['acc_no']}   |   IFSC Code: {seller['ifsc']}"),
            (48, "Subject to Bhiwandi / Thane Jurisdiction. E. & O.E."),
        ]:
            ws2.merge_cells(start_row=r_n, start_column=1, end_row=r_n, end_column=5)
            c = ws2.cell(row=r_n, column=1, value=txt)
            c.font = Font(name=font_family, size=8.5 if r_n == 48 else 9.5, bold=(r_n in (45, 47)), color=TEXT_MUTED if r_n == 48 else TEXT_DARK)
            c.alignment = Alignment(horizontal="left", vertical="center", indent=1)
            ws2.row_dimensions[r_n].height = 17

        ws2.merge_cells("F45:H47")
        ws2.merge_cells("F48:H48")
        ws2["F48"] = "Authorized Signatory"
        ws2["F48"].font = Font(name=font_family, size=9.5, bold=True, color=NAVY_DARK)
        ws2["F48"].alignment = Alignment(horizontal="center", vertical="center")
        for r_n in range(44, 49):
            for c_n in range(1, 9):
                ws2.cell(row=r_n, column=c_n).border = border_grid

        for col_i, w in {1:6, 2:13, 3:16, 4:11, 5:14, 6:12, 7:12, 8:16}.items():
            ws2.column_dimensions[get_column_letter(col_i)].width = w
        ws2.page_setup.orientation = ws2.ORIENTATION_PORTRAIT
        ws2.page_setup.paperSize = ws2.PAPERSIZE_A4
        ws2.sheet_properties.pageSetUpPr.fitToPage = True
        ws2.page_setup.fitToWidth = 1
        ws2.page_setup.fitToHeight = 1

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf.getvalue()


# ==============================================================================
# STREAMLIT UI
# ==============================================================================
st.title("🧾 Auto Tax Invoice Generator (2 Client Formats)")
st.caption("Offline Master Excel download karein → Apna data update karein → Offline ya Streamlit dono par invoice generate karein.")

with st.sidebar:
    st.header("⚙️ Company & Tax Settings")
    seller_cfg = {
        "name": st.text_input("Company Name", "SAIKRUPA ENTERPRISES"),
        "tagline": st.text_input("Tagline", "Water & Building Material Suppliers"),
        "gstin": st.text_input("GSTIN", "27AZRPP3943M1ZH"),
        "pan": st.text_input("PAN", "AZRPP3943M"),
        "address": st.text_area("Address", "At. Khandwal, Post. Amane, Tal. Bhiwandi, Dist. Thane, Maharashtra", height=68),
        "contact": st.text_input("Contact", "Dinesh Patil (9049855858 / 9881210811)"),
        "bank": st.text_input("Bank & Branch", "HDFC Bank (Padgha Branch)"),
        "acc_type": st.text_input("Account Type", "Current Account"),
        "acc_no": st.text_input("Account No.", "50200032971042"),
        "ifsc": st.text_input("IFSC Code", "HDFC0004696"),
    }
    col_t1, col_t2 = st.columns(2)
    cgst_pct = col_t1.number_input("CGST (%)", min_value=0.0, max_value=28.0, value=2.5, step=0.5)
    sgst_pct = col_t2.number_input("SGST (%)", min_value=0.0, max_value=28.0, value=2.5, step=0.5)

    st.divider()
    st.subheader("📄 Offline Master Excel")
    sample_sales_dl, sample_party_dl = get_sample_dataframes()
    offline_template_bytes = build_automated_excel(
        df_sales=sample_sales_dl,
        df_party=sample_party_dl,
        selected_inv_f1=115,
        selected_inv_f2=114,
        seller=seller_cfg,
        cgst_rate=cgst_pct,
        sgst_rate=sgst_pct,
        include_f1=True,
        include_f2=True,
    )
    st.download_button(
        label="⬇️ Download Offline Excel Master",
        data=offline_template_bytes,
        file_name="Saikrupa_Offline_Invoice_Master.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        use_container_width=True,
    )

    st.divider()
    st.subheader("📥 Upload Updated Excel")
    uploaded = st.file_uploader("Upload Sales Master Excel (.xlsx)", type=["xlsx"])
    use_sample = st.checkbox("Use Pre-loaded Sample Data (Inv 114, 115, 116)", value=(uploaded is None))

# Load Data
try:
    if uploaded is not None and not use_sample:
        df_sales, df_party = load_uploaded_excel(uploaded)
        st.success(f"Uploaded file loaded: {len(df_sales)} dispatch rows across {df_sales['Invoice No.'].nunique()} invoices.")
    else:
        df_sales, df_party = get_sample_dataframes()
        if uploaded is None:
            st.info("Showing sample data (Invoices 114, 115, 116). Sidebar se Offline Excel Master download karke apna data update karein.")
except Exception as exc:
    st.error(f"Excel read error: {exc}")
    st.stop()

inv_list = list(df_sales["Invoice No."].dropna().unique())
if not inv_list:
    st.warning("Sales sheet mein koi Invoice No. nahi mila.")
    st.stop()

# Controls Row
c1, c2, c3 = st.columns([2, 3, 2])
with c1:
    selected_inv = st.selectbox("🔎 Select Invoice No.", options=inv_list, index=0)
with c2:
    format_choice = st.radio(
        "📄 Invoice Format Preview",
        ["Format 1: Consolidated + Dispatch", "Format 2: Trip-Wise Detailed"],
        horizontal=True,
    )
with c3:
    export_mode = st.selectbox(
        "📦 Excel Export Sheets",
        ["Both Formats (2 Sheets)", "Format 1 Only", "Format 2 Only"],
    )

# Filter Data for Selected Invoice
inv_df = df_sales[df_sales["Invoice No."] == selected_inv].copy()
inv_df["Amount (₹)"] = (inv_df["Qty (Ton)"] * inv_df["Rate (₹/Ton)"]).round(2)

party_name = str(inv_df["Party Name"].iloc[0])
inv_date = pd.to_datetime(inv_df["Invoice Date"].iloc[0], errors="coerce")
inv_date_str = inv_date.strftime("%d/%m/%Y") if pd.notna(inv_date) else "-"
valid_disp_dates = pd.to_datetime(inv_df["Dispatch Date"], errors="coerce").dropna()
period_str = (
    f"{valid_disp_dates.min().strftime('%d-%b-%Y')} to {valid_disp_dates.max().strftime('%d-%b-%Y')}"
    if not valid_disp_dates.empty else "-"
)

party_match = df_party[df_party["Party Name"].astype(str).str.strip().str.upper() == party_name.upper()]
party_addr = str(party_match["Billing Address"].iloc[0]) if not party_match.empty else "-"
party_gst = str(party_match["GSTIN / PAN"].iloc[0]) if not party_match.empty else "-"

grouped = (
    inv_df.groupby(["Material / Metal", "HSN Code", "Rate (₹/Ton)"], sort=False, as_index=False)
    .agg(Trips=("Qty (Ton)", "count"), Total_Qty=("Qty (Ton)", "sum"), Amount=("Amount (₹)", "sum"))
)
grouped["Total_Qty"] = grouped["Total_Qty"].round(2)
grouped["Amount"] = (grouped["Total_Qty"] * grouped["Rate (₹/Ton)"]).round(2)

taxable_total = round(float(grouped["Amount"].sum()), 2)
cgst_amt = round(taxable_total * (cgst_pct / 100.0), 2)
sgst_amt = round(taxable_total * (sgst_pct / 100.0), 2)
grand_total = float(round(taxable_total + cgst_amt + sgst_amt, 0))
round_off = round(grand_total - (taxable_total + cgst_amt + sgst_amt), 2)
words_str = number_to_inr_words(grand_total)

# Metrics Banner
m1, m2, m3, m4 = st.columns(4)
m1.metric("Party", party_name[:26] + ("..." if len(party_name) > 26 else ""))
m2.metric("Total Trips", f"{len(inv_df)} Trips")
m3.metric("Total Qty", f"{inv_df['Qty (Ton)'].sum():,.2f} Ton")
m4.metric("Grand Total", f"₹ {grand_total:,.2f}")

st.divider()

st.markdown(f"**Billed To:** {party_name} &nbsp;|&nbsp; **GSTIN:** `{party_gst}` &nbsp;|&nbsp; **Invoice Date:** `{inv_date_str}` &nbsp;|&nbsp; **Period:** `{period_str}`")
st.caption(f"Address: {party_addr}")

if format_choice == "Format 1: Consolidated + Dispatch":
    st.subheader("1️⃣ Consolidated Material Summary (Unique Product + Rate)")
    disp_grp = grouped.copy()
    disp_grp.insert(0, "Sr.", range(1, len(disp_grp) + 1))
    disp_grp.columns = ["Sr.", "Material / Product", "HSN Code", "Rate (₹/Ton)", "Trips", "Total Qty (Ton)", "Amount (₹)"]
    disp_grp = disp_grp[["Sr.", "Material / Product", "Trips", "HSN Code", "Total Qty (Ton)", "Rate (₹/Ton)", "Amount (₹)"]]
    st.dataframe(disp_grp, use_container_width=True, hide_index=True)

    st.subheader("2️⃣ Trip-Wise Dispatch & Challan Details")
    disp_trips = inv_df[["Dispatch Date", "Challan No.", "Vehicle No.", "Material / Metal", "Qty (Ton)", "Royalty Brass"]].copy()
    disp_trips.insert(0, "Sr.", range(1, len(disp_trips) + 1))
    disp_trips["Dispatch Date"] = pd.to_datetime(disp_trips["Dispatch Date"], errors="coerce").dt.strftime("%d-%b-%y").fillna("")
    st.dataframe(disp_trips, use_container_width=True, hide_index=True)
else:
    st.subheader("📋 Trip-Wise Detailed Tax Invoice")
    disp_f2 = inv_df[["Dispatch Date", "Vehicle No.", "Challan No.", "Material / Metal", "Qty (Ton)", "Rate (₹/Ton)", "Amount (₹)"]].copy()
    disp_f2.insert(0, "Sr.", range(1, len(disp_f2) + 1))
    disp_f2["Dispatch Date"] = pd.to_datetime(disp_f2["Dispatch Date"], errors="coerce").dt.strftime("%d-%b-%y").fillna("")
    st.dataframe(disp_f2, use_container_width=True, hide_index=True)

t_col1, t_col2 = st.columns([3, 2])
with t_col1:
    st.info(f"**Amount in Words:** {words_str}")
with t_col2:
    tax_summary_df = pd.DataFrame([
        ("Taxable / Gross Total", f"₹ {taxable_total:,.2f}"),
        (f"CGST @ {cgst_pct}%", f"₹ {cgst_amt:,.2f}"),
        (f"SGST @ {sgst_pct}%", f"₹ {sgst_amt:,.2f}"),
        ("Round Off", f"₹ {round_off:,.2f}"),
        ("Grand Total", f"₹ {grand_total:,.2f}"),
    ], columns=["Particulars", "Amount"])
    st.table(tax_summary_df)

st.divider()
inc_f1 = export_mode in ("Both Formats (2 Sheets)", "Format 1 Only")
inc_f2 = export_mode in ("Both Formats (2 Sheets)", "Format 2 Only")

excel_bytes = build_automated_excel(
    df_sales=df_sales,
    df_party=df_party,
    selected_inv_f1=selected_inv,
    selected_inv_f2=selected_inv,
    seller=seller_cfg,
    cgst_rate=cgst_pct,
    sgst_rate=sgst_pct,
    include_f1=inc_f1,
    include_f2=inc_f2,
)

st.download_button(
    label=f"⬇️ Download Automated Formula-Driven Excel (Invoice #{selected_inv})",
    data=excel_bytes,
    file_name=f"Auto_Tax_Invoice_{selected_inv}.xlsx",
    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    type="primary",
    use_container_width=True,
)
