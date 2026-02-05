"""
Build the Engineering Labor Quote Escalation Model workbook per the SDD.
Produces: EngineeringLaborQuote.xlsx
"""

import openpyxl
from openpyxl.styles import (
    Font, PatternFill, Alignment, Border, Side, numbers
)
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.table import Table, TableStyleInfo
from openpyxl.formatting.rule import CellIsRule, FormulaRule
from openpyxl.workbook.defined_name import DefinedName

# ---------------------------------------------------------------------------
# Workbook & Style Constants
# ---------------------------------------------------------------------------
wb = openpyxl.Workbook()

HEADER_FONT = Font(bold=True, size=11, color="FFFFFF")
HEADER_FILL = PatternFill(start_color="2F5496", end_color="2F5496", fill_type="solid")
INPUT_FILL = PatternFill(start_color="FFF2CC", end_color="FFF2CC", fill_type="solid")  # yellow
CALC_FILL = PatternFill(start_color="D9E2F3", end_color="D9E2F3", fill_type="solid")  # light blue
PARAM_FILL = PatternFill(start_color="E2EFDA", end_color="E2EFDA", fill_type="solid")  # light green
WARN_FILL = PatternFill(start_color="FFC7CE", end_color="FFC7CE", fill_type="solid")   # red
THIN_BORDER = Border(
    left=Side(style="thin"), right=Side(style="thin"),
    top=Side(style="thin"), bottom=Side(style="thin"),
)
CURRENCY_FMT = '"$"#,##0.00'
PERCENT_FMT = '0.00%'

BASE_YEAR = 2026
DEFAULT_QUOTE_YEAR = 2027
YEAR_RANGE = list(range(2026, 2036))  # 2026-2035

# ---------------------------------------------------------------------------
# 14 Labor Categories
# ---------------------------------------------------------------------------
ROLES = [
    ("PE-SR",  "Senior Project Engineer",         185.00),
    ("PE-JR",  "Junior Project Engineer",          135.00),
    ("EE-SR",  "Senior Electrical Engineer",       175.00),
    ("EE-JR",  "Junior Electrical Engineer",       130.00),
    ("ME-SR",  "Senior Mechanical Engineer",       170.00),
    ("ME-JR",  "Junior Mechanical Engineer",       125.00),
    ("CE-SR",  "Senior Controls Engineer",         180.00),
    ("CE-JR",  "Junior Controls Engineer",         132.00),
    ("FE-SR",  "Senior Field Engineer",            160.00),
    ("FE-JR",  "Junior Field Engineer",            115.00),
    ("TECH-SR","Senior Technician",                120.00),
    ("TECH-JR","Junior Technician",                 90.00),
    ("PM",     "Project Manager",                  195.00),
    ("QA",     "Quality Assurance Engineer",       150.00),
]

# ---------------------------------------------------------------------------
# Escalation assumptions (annual %)
# ---------------------------------------------------------------------------
ESC_RATES = {
    "Low":    [0.0, 0.0200, 0.0200, 0.0225, 0.0225, 0.0250, 0.0250, 0.0250, 0.0275, 0.0275],
    "Medium": [0.0, 0.0300, 0.0325, 0.0325, 0.0350, 0.0350, 0.0375, 0.0375, 0.0400, 0.0400],
    "High":   [0.0, 0.0400, 0.0425, 0.0450, 0.0475, 0.0500, 0.0500, 0.0525, 0.0550, 0.0550],
}

QUOTE_LINES = 20  # pre-populated blank quote lines


def style_header_row(ws, row, max_col):
    """Apply header styling to a row."""
    for col in range(1, max_col + 1):
        cell = ws.cell(row=row, column=col)
        cell.font = HEADER_FONT
        cell.fill = HEADER_FILL
        cell.alignment = Alignment(horizontal="center", wrap_text=True)
        cell.border = THIN_BORDER


def auto_width(ws, min_width=10, max_width=30):
    """Set column widths based on content."""
    for col in ws.columns:
        max_len = 0
        col_letter = get_column_letter(col[0].column)
        for cell in col:
            if cell.value is not None:
                max_len = max(max_len, len(str(cell.value)))
        width = min(max(max_len + 2, min_width), max_width)
        ws.column_dimensions[col_letter].width = width


# ===================================================================
# 1. README Sheet
# ===================================================================
ws_readme = wb.active
ws_readme.title = "README"
ws_readme.sheet_properties.tabColor = "2F5496"

readme_text = [
    ("Engineering Labor Quote Escalation Model", True, 16),
    ("", False, 11),
    ("PURPOSE", True, 12),
    ("This workbook prices labor-only on-site engineering time using", False, 11),
    ("CPI-type, year-over-year compounded escalation. It supports", False, 11),
    ("Low / Medium / High scenario-based escalation and produces", False, 11),
    ("totals suitable for manual entry into the ERP.", False, 11),
    ("", False, 11),
    ("HOW TO USE", True, 12),
    ("1. Go to the Parameters sheet and set Scenario, BaseYear,", False, 11),
    ("   and DefaultQuoteYear.", False, 11),
    ("2. Review/update labor rates on the Roles sheet.", False, 11),
    ("3. Review/update escalation assumptions on the Escalation sheet.", False, 11),
    ("4. Enter quote lines on Quote_Input (select Role, enter Hours).", False, 11),
    ("5. Review totals on Quote_Summary for ERP entry.", False, 11),
    ("", False, 11),
    ("COLOR CODING", True, 12),
    ("  Yellow cells = User input", False, 11),
    ("  Blue cells   = Calculated (do not edit)", False, 11),
    ("  Green cells  = Parameter selections", False, 11),
    ("  Red cells    = Warning / error highlight", False, 11),
    ("", False, 11),
    ("REQUIREMENTS", True, 12),
    ("  Microsoft Excel 365 or Excel 2021+ (uses XLOOKUP, LET, FILTER)", False, 11),
    ("", False, 11),
    ("VERSION", True, 12),
    ("  v1.0 — 2026-02-04", False, 11),
]

for i, (text, bold, size) in enumerate(readme_text, start=1):
    cell = ws_readme.cell(row=i, column=1, value=text)
    cell.font = Font(bold=bold, size=size)

ws_readme.column_dimensions["A"].width = 70

# ===================================================================
# 2. Parameters Sheet
# ===================================================================
ws_params = wb.create_sheet("Parameters")
ws_params.sheet_properties.tabColor = "548235"

ws_params.cell(row=1, column=1, value="Parameter").font = HEADER_FONT
ws_params.cell(row=1, column=1).fill = HEADER_FILL
ws_params.cell(row=1, column=1).border = THIN_BORDER
ws_params.cell(row=1, column=2, value="Value").font = HEADER_FONT
ws_params.cell(row=1, column=2).fill = HEADER_FILL
ws_params.cell(row=1, column=2).border = THIN_BORDER
ws_params.cell(row=1, column=3, value="Description").font = HEADER_FONT
ws_params.cell(row=1, column=3).fill = HEADER_FILL
ws_params.cell(row=1, column=3).border = THIN_BORDER

params = [
    ("Scenario",         "Medium",            "Escalation scenario: Low, Medium, or High"),
    ("BaseYear",         BASE_YEAR,            "Year corresponding to current base rates (no escalation)"),
    ("DefaultQuoteYear", DEFAULT_QUOTE_YEAR,   "Default year for new quote lines"),
]

for i, (name, value, desc) in enumerate(params, start=2):
    ws_params.cell(row=i, column=1, value=name).font = Font(bold=True)
    ws_params.cell(row=i, column=1).border = THIN_BORDER
    c = ws_params.cell(row=i, column=2, value=value)
    c.fill = PARAM_FILL
    c.border = THIN_BORDER
    c.alignment = Alignment(horizontal="center")
    ws_params.cell(row=i, column=3, value=desc).border = THIN_BORDER

# Data validation for Scenario
dv_scenario = DataValidation(
    type="list", formula1='"Low,Medium,High"', allow_blank=False
)
dv_scenario.error = "Please select Low, Medium, or High"
dv_scenario.errorTitle = "Invalid Scenario"
ws_params.add_data_validation(dv_scenario)
dv_scenario.add(ws_params["B2"])

# Named ranges  (sheet-scoped references)
# Scenario  = Parameters!$B$2
# BaseYear  = Parameters!$B$3
# DefaultQuoteYear = Parameters!$B$4
for name, cell_ref in [("Scenario", "$B$2"), ("BaseYear", "$B$3"), ("DefaultQuoteYear", "$B$4")]:
    dn = DefinedName(name, attr_text=f"Parameters!{cell_ref}")
    wb.defined_names.add(dn)

ws_params.column_dimensions["A"].width = 22
ws_params.column_dimensions["B"].width = 14
ws_params.column_dimensions["C"].width = 55

# ===================================================================
# 3. Roles Sheet  (tblRoles)
# ===================================================================
ws_roles = wb.create_sheet("Roles")
ws_roles.sheet_properties.tabColor = "BF8F00"

role_headers = ["RoleCode", "RoleName", "BaseRate", "UOM", "Active", "Notes"]
for col, h in enumerate(role_headers, start=1):
    ws_roles.cell(row=1, column=col, value=h)
style_header_row(ws_roles, 1, len(role_headers))

for i, (code, name, rate) in enumerate(ROLES, start=2):
    ws_roles.cell(row=i, column=1, value=code).border = THIN_BORDER
    ws_roles.cell(row=i, column=2, value=name).border = THIN_BORDER
    c = ws_roles.cell(row=i, column=3, value=rate)
    c.number_format = CURRENCY_FMT
    c.border = THIN_BORDER
    ws_roles.cell(row=i, column=4, value="hr").border = THIN_BORDER
    ws_roles.cell(row=i, column=5, value=True).border = THIN_BORDER
    ws_roles.cell(row=i, column=6, value="").border = THIN_BORDER

# Create table
tbl_roles = Table(
    displayName="tblRoles",
    ref=f"A1:F{1 + len(ROLES)}"
)
tbl_roles.tableStyleInfo = TableStyleInfo(
    name="TableStyleMedium9", showFirstColumn=False,
    showLastColumn=False, showRowStripes=True, showColumnStripes=False,
)
ws_roles.add_table(tbl_roles)
auto_width(ws_roles)

# ===================================================================
# 4. Escalation Sheet (tblEsc)
# ===================================================================
ws_esc = wb.create_sheet("Escalation")
ws_esc.sheet_properties.tabColor = "C00000"

esc_headers = ["Scenario", "Year", "EscPct", "Notes"]
for col, h in enumerate(esc_headers, start=1):
    ws_esc.cell(row=1, column=col, value=h)
style_header_row(ws_esc, 1, len(esc_headers))

row = 2
for scenario in ["Low", "Medium", "High"]:
    for j, year in enumerate(YEAR_RANGE):
        ws_esc.cell(row=row, column=1, value=scenario).border = THIN_BORDER
        c_yr = ws_esc.cell(row=row, column=2, value=year)
        c_yr.border = THIN_BORDER
        c_yr.number_format = "0"  # plain number, not date
        c_pct = ws_esc.cell(row=row, column=3, value=ESC_RATES[scenario][j])
        c_pct.number_format = PERCENT_FMT
        c_pct.border = THIN_BORDER
        ws_esc.cell(row=row, column=4, value="").border = THIN_BORDER
        row += 1

esc_last_row = row - 1
tbl_esc = Table(
    displayName="tblEsc",
    ref=f"A1:D{esc_last_row}"
)
tbl_esc.tableStyleInfo = TableStyleInfo(
    name="TableStyleMedium3", showFirstColumn=False,
    showLastColumn=False, showRowStripes=True, showColumnStripes=False,
)
ws_esc.add_table(tbl_esc)
auto_width(ws_esc)

# ===================================================================
# 5. Quote_Input Sheet (tblQuote)
# ===================================================================
ws_quote = wb.create_sheet("Quote_Input")
ws_quote.sheet_properties.tabColor = "0070C0"

quote_headers = [
    "Line", "RoleCode", "Hours", "QuoteYear",
    "BaseRate", "EscFactor", "EscRate", "ExtendedCost", "LineNotes"
]
for col, h in enumerate(quote_headers, start=1):
    ws_quote.cell(row=1, column=col, value=h)
style_header_row(ws_quote, 1, len(quote_headers))

# Build role code list string for data validation
role_codes = ",".join([r[0] for r in ROLES])

# Data validation: RoleCode dropdown (direct range ref — table refs break in openpyxl)
dv_role = DataValidation(
    type="list",
    formula1=f"=Roles!$A$2:$A${1 + len(ROLES)}",
    allow_blank=True,
)
dv_role.error = "Select a valid Role Code from the Roles sheet."
dv_role.errorTitle = "Invalid Role"
ws_quote.add_data_validation(dv_role)

# Data validation: Hours >= 0
dv_hours = DataValidation(
    type="decimal", operator="greaterThanOrEqual", formula1="0",
    allow_blank=True
)
dv_hours.error = "Hours must be a non-negative number."
dv_hours.errorTitle = "Invalid Hours"
ws_quote.add_data_validation(dv_hours)

# Data validation: QuoteYear numeric
dv_qy = DataValidation(
    type="whole", operator="between",
    formula1="2026", formula2="2050",
    allow_blank=True
)
dv_qy.error = "Enter a valid year (2026-2050)."
dv_qy.errorTitle = "Invalid Year"
ws_quote.add_data_validation(dv_qy)

# Direct range references for Roles and Escalation tables
# (openpyxl can't serialize structured table refs like tblRoles[RoleCode] in formulas)
ROLES_LAST = 1 + len(ROLES)          # row 15
ESC_LAST = 1 + len(YEAR_RANGE) * 3   # row 31
REF_ROLE_CODE = f"Roles!$A$2:$A${ROLES_LAST}"
REF_ROLE_RATE = f"Roles!$C$2:$C${ROLES_LAST}"
REF_ESC_SCN   = f"Escalation!$A$2:$A${ESC_LAST}"
REF_ESC_YR    = f"Escalation!$B$2:$B${ESC_LAST}"
REF_ESC_PCT   = f"Escalation!$C$2:$C${ESC_LAST}"

for i in range(1, QUOTE_LINES + 1):
    r = i + 1  # data row

    # Line number
    ws_quote.cell(row=r, column=1, value=i).border = THIN_BORDER

    # RoleCode (input)
    c_rc = ws_quote.cell(row=r, column=2, value="")
    c_rc.fill = INPUT_FILL
    c_rc.border = THIN_BORDER
    dv_role.add(c_rc)

    # Hours (input)
    c_hr = ws_quote.cell(row=r, column=3, value="")
    c_hr.fill = INPUT_FILL
    c_hr.border = THIN_BORDER
    c_hr.number_format = "#,##0.00"
    dv_hours.add(c_hr)

    # QuoteYear (input, default formula)
    c_qy = ws_quote.cell(row=r, column=4, value="")
    c_qy.fill = INPUT_FILL
    c_qy.border = THIN_BORDER
    c_qy.number_format = "0"
    dv_qy.add(c_qy)

    # BaseRate (lookup formula) — _xlfn. prefix required for XLOOKUP in OOXML
    c_br = ws_quote.cell(row=r, column=5)
    c_br.value = f'=IFERROR(_xlfn.XLOOKUP(B{r},{REF_ROLE_CODE},{REF_ROLE_RATE},""),"")'
    c_br.number_format = CURRENCY_FMT
    c_br.fill = CALC_FILL
    c_br.border = THIN_BORDER

    # EscFactor (compound escalation formula)
    # Simplified: FILTER directly inside PRODUCT, no LET needed
    # _xlfn._xlws.FILTER prefix required for OOXML
    c_ef = ws_quote.cell(row=r, column=6)
    c_ef.value = (
        f'=IF(OR(B{r}="",D{r}=""),"",'
        f'IF(D{r}<=BaseYear,0,'
        f'IFERROR(PRODUCT(1+_xlfn._xlws.FILTER({REF_ESC_PCT},'
        f'({REF_ESC_SCN}=Scenario)*({REF_ESC_YR}>BaseYear)*({REF_ESC_YR}<=D{r})))-1,0)))'
    )
    c_ef.number_format = PERCENT_FMT
    c_ef.fill = CALC_FILL
    c_ef.border = THIN_BORDER

    # EscRate
    c_er = ws_quote.cell(row=r, column=7)
    c_er.value = f'=IF(E{r}="","",E{r}*(1+F{r}))'
    c_er.number_format = CURRENCY_FMT
    c_er.fill = CALC_FILL
    c_er.border = THIN_BORDER

    # ExtendedCost
    c_ec = ws_quote.cell(row=r, column=8)
    c_ec.value = f'=IF(OR(G{r}="",C{r}=""),"",G{r}*C{r})'
    c_ec.number_format = CURRENCY_FMT
    c_ec.fill = CALC_FILL
    c_ec.border = THIN_BORDER

    # LineNotes (input)
    c_ln = ws_quote.cell(row=r, column=9, value="")
    c_ln.fill = INPUT_FILL
    c_ln.border = THIN_BORDER

# NOTE: Not creating an Excel Table for tblQuote — openpyxl cannot reliably
# write tables that contain cell formulas. The formulas use regular cell
# references (B2, D2, etc.) and the Summary sheet uses direct range refs.

# Conditional formatting: highlight rows where BaseRate lookup failed (E col is empty but B col is not)
ws_quote.conditional_formatting.add(
    f"E2:E{QUOTE_LINES + 1}",
    FormulaRule(
        formula=[f'AND(B2<>"",E2="")'],
        fill=WARN_FILL,
    )
)

# Conditional formatting: highlight QuoteYear outside escalation range
ws_quote.conditional_formatting.add(
    f"D2:D{QUOTE_LINES + 1}",
    FormulaRule(
        formula=[f'AND(D2<>"",OR(D2<{YEAR_RANGE[0]},D2>{YEAR_RANGE[-1]}))'],
        fill=WARN_FILL,
    )
)

# Freeze panes (freeze header row)
ws_quote.freeze_panes = "A2"

# Column widths
col_widths_q = [6, 12, 10, 12, 14, 12, 14, 16, 25]
for i, w in enumerate(col_widths_q, start=1):
    ws_quote.column_dimensions[get_column_letter(i)].width = w

# ===================================================================
# 6. Quote_Summary Sheet
# ===================================================================
ws_summary = wb.create_sheet("Quote_Summary")
ws_summary.sheet_properties.tabColor = "7030A0"

# Title
ws_summary.cell(row=1, column=1, value="Quote Summary").font = Font(bold=True, size=14)
ws_summary.merge_cells("A1:D1")

# Scenario / BaseYear readback
ws_summary.cell(row=3, column=1, value="Scenario:").font = Font(bold=True)
ws_summary.cell(row=3, column=2, value="=Scenario")
ws_summary.cell(row=4, column=1, value="Base Year:").font = Font(bold=True)
ws_summary.cell(row=4, column=2, value="=BaseYear")
ws_summary.cell(row=4, column=2).number_format = "0"

# Grand totals
ws_summary.cell(row=6, column=1, value="Grand Totals").font = Font(bold=True, size=12)
style_header_row(ws_summary, 7, 2)
ws_summary.cell(row=7, column=1, value="Metric")
ws_summary.cell(row=7, column=2, value="Value")

QLAST = QUOTE_LINES + 1  # last data row in Quote_Input

ws_summary.cell(row=8, column=1, value="Total Hours").border = THIN_BORDER
c_th = ws_summary.cell(row=8, column=2)
c_th.value = f'=SUM(Quote_Input!C2:C{QLAST})'
c_th.number_format = "#,##0.00"
c_th.border = THIN_BORDER

ws_summary.cell(row=9, column=1, value="Total Extended Cost").border = THIN_BORDER
c_tc = ws_summary.cell(row=9, column=2)
c_tc.value = f'=SUM(Quote_Input!H2:H{QLAST})'
c_tc.number_format = CURRENCY_FMT
c_tc.border = THIN_BORDER

# By-Year breakdown
ws_summary.cell(row=11, column=1, value="Extended Cost by Quote Year").font = Font(bold=True, size=12)
style_header_row(ws_summary, 12, 2)
ws_summary.cell(row=12, column=1, value="Quote Year")
ws_summary.cell(row=12, column=2, value="Extended Cost")

for idx, year in enumerate(YEAR_RANGE):
    r = 13 + idx
    c_y = ws_summary.cell(row=r, column=1, value=year)
    c_y.number_format = "0"
    c_y.border = THIN_BORDER
    c_cost = ws_summary.cell(row=r, column=2)
    c_cost.value = f'=SUMIFS(Quote_Input!H$2:H${QLAST},Quote_Input!D$2:D${QLAST},A{r})'
    c_cost.number_format = CURRENCY_FMT
    c_cost.border = THIN_BORDER

ws_summary.column_dimensions["A"].width = 28
ws_summary.column_dimensions["B"].width = 22

# Freeze
ws_summary.freeze_panes = "A2"

# ===================================================================
# Save
# ===================================================================
OUTPUT_PATH = "/Users/jaysamples/devproj/QuoteWorkSheets/EngineeringLaborQuote.xlsx"
wb.save(OUTPUT_PATH)
print(f"Workbook saved to: {OUTPUT_PATH}")
