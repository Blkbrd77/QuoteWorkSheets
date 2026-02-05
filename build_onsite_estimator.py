"""
Build the On-Site Engineer Trip Quote Workbook per the OnSiteEstimator SDD.
Produces: OnSiteEstimator.xlsx

Design decisions (open items from SDD resolved for MVP):
- First/last travel day M&IE at 75% of full rate
- Fixed meals apply to all trip days (travel + work)
- Single labor rate per trip
- 30-day max trip support
"""

import openpyxl
from openpyxl.styles import (
    Font, PatternFill, Alignment, Border, Side, numbers
)
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.table import Table, TableStyleInfo
from openpyxl.formatting.rule import FormulaRule
from openpyxl.workbook.defined_name import DefinedName

# ---------------------------------------------------------------------------
# Style Constants
# ---------------------------------------------------------------------------
wb = openpyxl.Workbook()

HEADER_FONT = Font(bold=True, size=11, color="FFFFFF")
HEADER_FILL = PatternFill(start_color="2F5496", end_color="2F5496", fill_type="solid")
INPUT_FILL = PatternFill(start_color="FFF2CC", end_color="FFF2CC", fill_type="solid")
CALC_FILL = PatternFill(start_color="D9E2F3", end_color="D9E2F3", fill_type="solid")
PARAM_FILL = PatternFill(start_color="E2EFDA", end_color="E2EFDA", fill_type="solid")
WARN_FILL = PatternFill(start_color="FFC7CE", end_color="FFC7CE", fill_type="solid")
SECTION_FILL = PatternFill(start_color="D6DCE4", end_color="D6DCE4", fill_type="solid")
TOTAL_FILL = PatternFill(start_color="BDD7EE", end_color="BDD7EE", fill_type="solid")
THIN_BORDER = Border(
    left=Side(style="thin"), right=Side(style="thin"),
    top=Side(style="thin"), bottom=Side(style="thin"),
)
CURRENCY_FMT = '"$"#,##0.00'
PERCENT_FMT = '0.00%'
DATE_FMT = 'MM/DD/YYYY'
INT_FMT = '0'

MAX_DAYS = 30  # max trip length


def style_header_row(ws, row, max_col):
    for col in range(1, max_col + 1):
        cell = ws.cell(row=row, column=col)
        cell.font = HEADER_FONT
        cell.fill = HEADER_FILL
        cell.alignment = Alignment(horizontal="center", wrap_text=True)
        cell.border = THIN_BORDER


def set_col_widths(ws, widths):
    for i, w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(i)].width = w


def make_input_cell(ws, row, col, value="", fmt=None):
    c = ws.cell(row=row, column=col, value=value)
    c.fill = INPUT_FILL
    c.border = THIN_BORDER
    if fmt:
        c.number_format = fmt
    return c


def make_calc_cell(ws, row, col, formula, fmt=None):
    c = ws.cell(row=row, column=col, value=formula)
    c.fill = CALC_FILL
    c.border = THIN_BORDER
    if fmt:
        c.number_format = fmt
    return c


def make_label(ws, row, col, text, bold=True):
    c = ws.cell(row=row, column=col, value=text)
    c.font = Font(bold=bold)
    c.border = THIN_BORDER
    return c


# ===================================================================
# 1. README
# ===================================================================
ws_readme = wb.active
ws_readme.title = "README"
ws_readme.sheet_properties.tabColor = "2F5496"

readme_lines = [
    ("On-Site Engineer Trip Quote Workbook", True, 16),
    ("", False, 11),
    ("PURPOSE", True, 12),
    ("Automated Excel workbook for generating on-site engineer trip", False, 11),
    ("quotes. Computes labor hours, travel hours, overtime, per diem,", False, 11),
    ("meals, and travel expenses according to defined business rules.", False, 11),
    ("Produces a summary suitable for ERP input.", False, 11),
    ("", False, 11),
    ("HOW TO USE", True, 12),
    ("1. Set labor and meal rates on Rates_Config.", False, 11),
    ("2. Enter trip details on Trip_Input (dates, customer, country).", False, 11),
    ("3. Fill in the day-by-day schedule on Schedule_Input.", False, 11),
    ("4. Enter overnight locations and per diem rates on Overnights_Input.", False, 11),
    ("5. Review calculations on Calc_Engine.", False, 11),
    ("6. Use Summary_Output totals for ERP entry.", False, 11),
    ("7. Audit_Detail provides full day-by-day cost traceability.", False, 11),
    ("", False, 11),
    ("COLOR CODING", True, 12),
    ("  Yellow cells  = User input", False, 11),
    ("  Blue cells    = Calculated (do not edit)", False, 11),
    ("  Green cells   = Configuration / parameters", False, 11),
    ("  Red highlight = Warning / validation error", False, 11),
    ("", False, 11),
    ("BUSINESS RULES", True, 12),
    ("  OT: Hours > 8/day paid at OT multiplier (default 1.5x)", False, 11),
    ("  OT Premium = OT_Hours x (OT_Multiplier - 1) x BaseRate", False, 11),
    ("  Travel hours: manually designated per day", False, 11),
    ("  M&IE: First/last travel day at 75% (configurable)", False, 11),
    ("  Meals: Per Diem (OSD table) or Fixed rate (domestic/foreign)", False, 11),
    ("", False, 11),
    ("OPEN DECISIONS (resolved for MVP)", True, 12),
    ("  First/last day M&IE = 75% of full rate", False, 11),
    ("  Fixed meals apply to all trip days", False, 11),
    ("  Single labor rate per trip", False, 11),
    ("", False, 11),
    ("REQUIREMENTS", True, 12),
    ("  Microsoft Excel 365 or Excel 2021+", False, 11),
    ("", False, 11),
    ("VERSION", True, 12),
    ("  v1.0 MVP — 2026-02-04", False, 11),
]
for i, (text, bold, size) in enumerate(readme_lines, start=1):
    ws_readme.cell(row=i, column=1, value=text).font = Font(bold=bold, size=size)
ws_readme.column_dimensions["A"].width = 70

# ===================================================================
# 2. Trip_Input
# ===================================================================
ws_trip = wb.create_sheet("Trip_Input")
ws_trip.sheet_properties.tabColor = "548235"

ws_trip.cell(row=1, column=1, value="On-Site Engineer Trip Quote").font = Font(bold=True, size=14)
ws_trip.merge_cells("A1:C1")

# Labels and input cells
trip_fields = [
    # (row, label, named_range, default_value, fmt, description)
    (3,  "Trip Name",           "TripName",     "",     None,         "Name or identifier for this trip"),
    (4,  "Quote ID",            "QuoteID",      "",     None,         "Quote reference number"),
    (5,  "Customer",            "Customer",      "",     None,         "Customer name"),
    (6,  "Program",             "Program",       "",     None,         "Program or project name"),
    (7,  "Travel Year",         "TravelYear",    2026,   INT_FMT,     "Fiscal/calendar year for per diem rates"),
    (8,  "Destination Country", "DestCountry",   "",     None,         'Enter "USA" for domestic'),
    (9,  "Departure Date",      "DepartDate",    "",     DATE_FMT,    "Trip start date"),
    (10, "Return Date",         "ReturnDate",    "",     DATE_FMT,    "Trip end date"),
]

for row, label, name, default, fmt, desc in trip_fields:
    make_label(ws_trip, row, 1, label)
    make_input_cell(ws_trip, row, 2, default, fmt)
    ws_trip.cell(row=row, column=3, value=desc).font = Font(italic=True, color="808080")
    ws_trip.cell(row=row, column=3).border = THIN_BORDER

# Calculated fields
make_label(ws_trip, 11, 1, "Trip Days")
make_calc_cell(ws_trip, 11, 2, '=IF(OR(DepartDate="",ReturnDate=""),"",ReturnDate-DepartDate+1)', INT_FMT)
ws_trip.cell(row=11, column=3, value="Auto-calculated from dates").font = Font(italic=True, color="808080")

make_label(ws_trip, 12, 1, "Trip Type")
make_calc_cell(ws_trip, 12, 2,
    '=IF(DestCountry="","",IF(OR(UPPER(DestCountry)="USA",UPPER(DestCountry)="US",UPPER(DestCountry)="UNITED STATES"),"Domestic","Foreign"))')
ws_trip.cell(row=12, column=3, value="Domestic if USA, Foreign otherwise").font = Font(italic=True, color="808080")

# Meals billing method
make_label(ws_trip, 13, 1, "Meals Billing")
make_input_cell(ws_trip, 13, 2, "PerDiem")
ws_trip.cell(row=13, column=3, value="PerDiem = OSD rates; Fixed = flat daily rate").font = Font(italic=True, color="808080")

dv_meals = DataValidation(type="list", formula1='"PerDiem,Fixed"', allow_blank=False)
dv_meals.error = "Select PerDiem or Fixed"
ws_trip.add_data_validation(dv_meals)
dv_meals.add(ws_trip["B13"])

# Travel expenses section
ws_trip.cell(row=15, column=1, value="Travel Expenses (Manual Entry)").font = Font(bold=True, size=12)

travel_fields = [
    (16, "Airfare",    "Airfare",    0, CURRENCY_FMT, "Round-trip airfare estimate"),
    (17, "Hotel",      "HotelCost",  0, CURRENCY_FMT, "Hotel cost estimate (if not using per diem lodging)"),
    (18, "Rental Car", "RentalCar",  0, CURRENCY_FMT, "Rental car estimate"),
]
for row, label, name, default, fmt, desc in travel_fields:
    make_label(ws_trip, row, 1, label)
    make_input_cell(ws_trip, row, 2, default, fmt)
    ws_trip.cell(row=row, column=3, value=desc).font = Font(italic=True, color="808080")

# Named ranges for Trip_Input
named_ranges_trip = {
    "TripName": "$B$3", "QuoteID": "$B$4", "Customer": "$B$5",
    "Program": "$B$6", "TravelYear": "$B$7", "DestCountry": "$B$8",
    "DepartDate": "$B$9", "ReturnDate": "$B$10", "TripDays": "$B$11",
    "TripType": "$B$12", "BillMeals": "$B$13",
    "Airfare": "$B$16", "HotelCost": "$B$17", "RentalCar": "$B$18",
}
for name, ref in named_ranges_trip.items():
    wb.defined_names.add(DefinedName(name, attr_text=f"Trip_Input!{ref}"))

set_col_widths(ws_trip, [22, 18, 45])

# ===================================================================
# 3. Rates_Config
# ===================================================================
ws_rates = wb.create_sheet("Rates_Config")
ws_rates.sheet_properties.tabColor = "BF8F00"

ws_rates.cell(row=1, column=1, value="Rate Configuration").font = Font(bold=True, size=14)
ws_rates.merge_cells("A1:C1")

headers_rates = ["Setting", "Value", "Description"]
for col, h in enumerate(headers_rates, start=1):
    ws_rates.cell(row=3, column=col, value=h)
style_header_row(ws_rates, 3, 3)

rate_items = [
    (4, "BaseHourlyRate",   150.00, CURRENCY_FMT, "Base hourly labor rate for the trip"),
    (5, "OT_Multiplier",    1.5,    "0.0",        "Overtime pay multiplier (1.5 = time and a half)"),
    (6, "TravelHourRate",   150.00, CURRENCY_FMT, "Hourly rate for billable travel time"),
    (7, "DomesticMealRate", 59.00,  CURRENCY_FMT, "Fixed daily meal rate (domestic trips)"),
    (8, "ForeignMealRate",  120.00, CURRENCY_FMT, "Fixed daily meal rate (foreign trips)"),
    (9, "FirstLastDayPct",  0.75,   PERCENT_FMT,  "M&IE percentage for first/last travel day"),
]
for row, label, value, fmt, desc in rate_items:
    make_label(ws_rates, row, 1, label)
    c = ws_rates.cell(row=row, column=2, value=value)
    c.fill = PARAM_FILL
    c.border = THIN_BORDER
    c.number_format = fmt
    ws_rates.cell(row=row, column=3, value=desc).border = THIN_BORDER

named_ranges_rates = {
    "BaseHourlyRate": "$B$4", "OT_Multiplier": "$B$5",
    "TravelHourRate": "$B$6", "DomesticMealRate": "$B$7",
    "ForeignMealRate": "$B$8", "FirstLastDayPct": "$B$9",
}
for name, ref in named_ranges_rates.items():
    wb.defined_names.add(DefinedName(name, attr_text=f"Rates_Config!{ref}"))

set_col_widths(ws_rates, [22, 14, 50])

# ===================================================================
# 4. PerDiem_Table (reference data)
# ===================================================================
ws_perdiem = wb.create_sheet("PerDiem_Table")
ws_perdiem.sheet_properties.tabColor = "7030A0"

pd_headers = ["Location", "State_Country", "FY_Year", "MaxLodging", "MIE", "Notes"]
for col, h in enumerate(pd_headers, start=1):
    ws_perdiem.cell(row=1, column=col, value=h)
style_header_row(ws_perdiem, 1, len(pd_headers))

perdiem_data = [
    ("Standard CONUS",  "US",           2026, 107, 59,  "Default rate for unlisted US locations"),
    ("Washington DC",   "DC",           2026, 258, 79,  ""),
    ("New York City",   "NY",           2026, 282, 79,  ""),
    ("San Francisco",   "CA",           2026, 261, 79,  ""),
    ("Los Angeles",     "CA",           2026, 222, 74,  ""),
    ("Chicago",         "IL",           2026, 227, 79,  ""),
    ("Houston",         "TX",           2026, 161, 69,  ""),
    ("Seattle",         "WA",           2026, 222, 79,  ""),
    ("Denver",          "CO",           2026, 199, 74,  ""),
    ("Atlanta",         "GA",           2026, 170, 69,  ""),
    ("Boston",          "MA",           2026, 257, 79,  ""),
    ("London",          "United Kingdom", 2026, 375, 138, "OCONUS"),
    ("Tokyo",           "Japan",        2026, 219, 176, "OCONUS"),
    ("Berlin",          "Germany",      2026, 193, 106, "OCONUS"),
    ("Seoul",           "South Korea",  2026, 218, 129, "OCONUS"),
    ("Singapore",       "Singapore",    2026, 317, 155, "OCONUS"),
]

for i, (loc, state, yr, lodg, mie, note) in enumerate(perdiem_data, start=2):
    ws_perdiem.cell(row=i, column=1, value=loc).border = THIN_BORDER
    ws_perdiem.cell(row=i, column=2, value=state).border = THIN_BORDER
    c = ws_perdiem.cell(row=i, column=3, value=yr)
    c.border = THIN_BORDER
    c.number_format = INT_FMT
    c = ws_perdiem.cell(row=i, column=4, value=lodg)
    c.border = THIN_BORDER
    c.number_format = CURRENCY_FMT
    c = ws_perdiem.cell(row=i, column=5, value=mie)
    c.border = THIN_BORDER
    c.number_format = CURRENCY_FMT
    ws_perdiem.cell(row=i, column=6, value=note).border = THIN_BORDER

pd_last = 1 + len(perdiem_data)
tbl_pd = Table(displayName="tblPerDiem", ref=f"A1:F{pd_last}")
tbl_pd.tableStyleInfo = TableStyleInfo(
    name="TableStyleMedium3", showFirstColumn=False,
    showLastColumn=False, showRowStripes=True, showColumnStripes=False,
)
ws_perdiem.add_table(tbl_pd)
set_col_widths(ws_perdiem, [20, 18, 10, 14, 10, 25])

# ===================================================================
# 5. Schedule_Input
# ===================================================================
ws_sched = wb.create_sheet("Schedule_Input")
ws_sched.sheet_properties.tabColor = "0070C0"

sched_headers = [
    "Day", "Date", "DayType", "WorkHours", "TravelDay",
    "TravelHours", "RegHours", "OTHours", "Notes"
]
for col, h in enumerate(sched_headers, start=1):
    ws_sched.cell(row=1, column=col, value=h)
style_header_row(ws_sched, 1, len(sched_headers))

# Data validations
dv_travel_day = DataValidation(type="list", formula1='"Yes,No"', allow_blank=True)
dv_travel_day.error = "Select Yes or No"
ws_sched.add_data_validation(dv_travel_day)

dv_work_hrs = DataValidation(type="decimal", operator="between", formula1="0", formula2="24", allow_blank=True)
dv_work_hrs.error = "Enter hours between 0 and 24"
ws_sched.add_data_validation(dv_work_hrs)

dv_trav_hrs = DataValidation(type="decimal", operator="between", formula1="0", formula2="24", allow_blank=True)
dv_trav_hrs.error = "Enter hours between 0 and 24"
ws_sched.add_data_validation(dv_trav_hrs)

SCHED_LAST = MAX_DAYS + 1  # row 31

for i in range(1, MAX_DAYS + 1):
    r = i + 1

    # Day number
    ws_sched.cell(row=r, column=1, value=i).border = THIN_BORDER

    # Date (auto from DepartDate)
    make_calc_cell(ws_sched, r, 2,
        f'=IF(OR(DepartDate="",ReturnDate="",A{r}>TripDays),"",DepartDate+A{r}-1)', DATE_FMT)

    # DayType
    make_calc_cell(ws_sched, r, 3,
        f'=IF(B{r}="","",IF(WEEKDAY(B{r},2)<=5,"Weekday","Weekend"))')

    # WorkHours (input)
    c = make_input_cell(ws_sched, r, 4, "", "#,##0.00")
    dv_work_hrs.add(c)

    # TravelDay (input dropdown)
    c = make_input_cell(ws_sched, r, 5, "")
    dv_travel_day.add(c)

    # TravelHours (input)
    c = make_input_cell(ws_sched, r, 6, "", "#,##0.00")
    dv_trav_hrs.add(c)

    # RegHours (calc)
    make_calc_cell(ws_sched, r, 7,
        f'=IF(OR(B{r}="",D{r}=""),"",MIN(D{r},8))', "#,##0.00")

    # OTHours (calc)
    make_calc_cell(ws_sched, r, 8,
        f'=IF(OR(B{r}="",D{r}=""),"",MAX(0,D{r}-8))', "#,##0.00")

    # Notes (input)
    make_input_cell(ws_sched, r, 9, "")

# Conditional formatting: TravelDay=Yes but TravelHours empty/0
ws_sched.conditional_formatting.add(
    f"F2:F{SCHED_LAST}",
    FormulaRule(
        formula=[f'AND(E2="Yes",OR(F2="",F2=0))'],
        fill=WARN_FILL,
    )
)

# Conditional formatting: TravelHours>0 but TravelDay not Yes
ws_sched.conditional_formatting.add(
    f"E2:E{SCHED_LAST}",
    FormulaRule(
        formula=[f'AND(F2>0,E2<>"Yes")'],
        fill=WARN_FILL,
    )
)

ws_sched.freeze_panes = "A2"
set_col_widths(ws_sched, [6, 14, 12, 12, 12, 14, 12, 12, 25])

# ===================================================================
# 6. Overnights_Input
# ===================================================================
ws_nights = wb.create_sheet("Overnights_Input")
ws_nights.sheet_properties.tabColor = "C00000"

night_headers = [
    "Day", "Date", "Location", "LodgingRate", "MIE_FullRate",
    "FirstLastDay", "AdjMIE", "Notes"
]
for col, h in enumerate(night_headers, start=1):
    ws_nights.cell(row=1, column=col, value=h)
style_header_row(ws_nights, 1, len(night_headers))

NIGHT_LAST = MAX_DAYS + 1

for i in range(1, MAX_DAYS + 1):
    r = i + 1

    # Day
    ws_nights.cell(row=r, column=1, value=i).border = THIN_BORDER

    # Date
    make_calc_cell(ws_nights, r, 2,
        f'=IF(OR(DepartDate="",ReturnDate="",A{r}>TripDays),"",DepartDate+A{r}-1)', DATE_FMT)

    # Location (input)
    make_input_cell(ws_nights, r, 3, "")

    # LodgingRate (input)
    make_input_cell(ws_nights, r, 4, "", CURRENCY_FMT)

    # MIE_FullRate (input)
    make_input_cell(ws_nights, r, 5, "", CURRENCY_FMT)

    # FirstLastDay (calc)
    make_calc_cell(ws_nights, r, 6,
        f'=IF(B{r}="","",IF(OR(A{r}=1,A{r}=TripDays),"Yes","No"))')

    # AdjMIE (calc: 75% on first/last day)
    make_calc_cell(ws_nights, r, 7,
        f'=IF(OR(B{r}="",E{r}=""),"",IF(F{r}="Yes",E{r}*FirstLastDayPct,E{r}))',
        CURRENCY_FMT)

    # Notes (input)
    make_input_cell(ws_nights, r, 8, "")

ws_nights.freeze_panes = "A2"
set_col_widths(ws_nights, [6, 14, 20, 14, 14, 14, 12, 25])

# ===================================================================
# 7. Calc_Engine
# ===================================================================
ws_calc = wb.create_sheet("Calc_Engine")
ws_calc.sheet_properties.tabColor = "808080"

ws_calc.cell(row=1, column=1, value="Calculation Engine").font = Font(bold=True, size=14)
ws_calc.merge_cells("A1:C1")
ws_calc.cell(row=2, column=1, value="Do not edit — all values are calculated").font = Font(
    italic=True, color="808080")

# --- Section 1: Schedule Totals ---
sec1_row = 4
ws_calc.cell(row=sec1_row, column=1, value="Schedule Totals").font = Font(bold=True, size=12)
ws_calc.cell(row=sec1_row, column=1).fill = SECTION_FILL
ws_calc.cell(row=sec1_row, column=2).fill = SECTION_FILL

SR = f"Schedule_Input!D$2:D${SCHED_LAST}"  # WorkHours range
SR_REG = f"Schedule_Input!G$2:G${SCHED_LAST}"  # RegHours
SR_OT = f"Schedule_Input!H$2:H${SCHED_LAST}"   # OTHours
SR_TRAV = f"Schedule_Input!F$2:F${SCHED_LAST}"  # TravelHours
SR_TYPE = f"Schedule_Input!C$2:C${SCHED_LAST}"  # DayType

calc_sched = [
    (sec1_row+1, "Total Work Days",       f'=COUNTIF({SR},">"&0)',                            INT_FMT),
    (sec1_row+2, "Total Work Hours",       f'=SUM({SR})',                                      "#,##0.00"),
    (sec1_row+3, "Total Regular Hours",    f'=SUM({SR_REG})',                                  "#,##0.00"),
    (sec1_row+4, "Total OT Hours",         f'=SUM({SR_OT})',                                   "#,##0.00"),
    (sec1_row+5, "Total Travel Hours",     f'=SUM({SR_TRAV})',                                 "#,##0.00"),
    (sec1_row+6, "Weekday Work Hours",     f'=SUMIFS({SR},{SR_TYPE},"Weekday")',               "#,##0.00"),
    (sec1_row+7, "Weekend Work Hours",     f'=SUMIFS({SR},{SR_TYPE},"Weekend")',               "#,##0.00"),
    (sec1_row+8, "Weekday Travel Hours",   f'=SUMIFS({SR_TRAV},{SR_TYPE},"Weekday")',          "#,##0.00"),
    (sec1_row+9, "Weekend Travel Hours",   f'=SUMIFS({SR_TRAV},{SR_TYPE},"Weekend")',          "#,##0.00"),
]
for row, label, formula, fmt in calc_sched:
    make_label(ws_calc, row, 1, label, bold=False)
    make_calc_cell(ws_calc, row, 2, formula, fmt)

# --- Section 2: Per Diem Totals ---
sec2_row = sec1_row + 11
ws_calc.cell(row=sec2_row, column=1, value="Per Diem Totals").font = Font(bold=True, size=12)
ws_calc.cell(row=sec2_row, column=1).fill = SECTION_FILL
ws_calc.cell(row=sec2_row, column=2).fill = SECTION_FILL

NR_LODG = f"Overnights_Input!D$2:D${NIGHT_LAST}"
NR_MIE_ADJ = f"Overnights_Input!G$2:G${NIGHT_LAST}"

calc_perdiem = [
    (sec2_row+1, "Total Lodging",       f'=SUM({NR_LODG})',       CURRENCY_FMT),
    (sec2_row+2, "Total M&IE (Adj)",    f'=SUM({NR_MIE_ADJ})',    CURRENCY_FMT),
    (sec2_row+3, "Total Per Diem",      f'=B{sec2_row+1}+B{sec2_row+2}', CURRENCY_FMT),
]
for row, label, formula, fmt in calc_perdiem:
    make_label(ws_calc, row, 1, label, bold=False)
    make_calc_cell(ws_calc, row, 2, formula, fmt)

# --- Section 3: Cost Calculations ---
sec3_row = sec2_row + 5
ws_calc.cell(row=sec3_row, column=1, value="Cost Calculations").font = Font(bold=True, size=12)
ws_calc.cell(row=sec3_row, column=1).fill = SECTION_FILL
ws_calc.cell(row=sec3_row, column=2).fill = SECTION_FILL

r_workhrs = f"B{sec1_row+2}"    # Total Work Hours
r_reghrs = f"B{sec1_row+3}"     # Total Regular Hours
r_othrs = f"B{sec1_row+4}"      # Total OT Hours
r_travhrs = f"B{sec1_row+5}"    # Total Travel Hours
r_workdays = f"B{sec1_row+1}"   # Total Work Days
r_lodging = f"B{sec2_row+1}"    # Total Lodging
r_mie = f"B{sec2_row+2}"        # Total M&IE

calc_costs = [
    (sec3_row+1, "Straight Time Labor",
        f'={r_workhrs}*BaseHourlyRate', CURRENCY_FMT),
    (sec3_row+2, "OT Premium",
        f'={r_othrs}*(OT_Multiplier-1)*BaseHourlyRate', CURRENCY_FMT),
    (sec3_row+3, "Total Labor Cost",
        f'=B{sec3_row+1}+B{sec3_row+2}', CURRENCY_FMT),
    (sec3_row+4, "Travel Time Cost",
        f'={r_travhrs}*TravelHourRate', CURRENCY_FMT),
    (sec3_row+5, "Meals Cost",
        f'=IF(BillMeals="PerDiem",{r_mie},IF(TripType="Domestic",TripDays*DomesticMealRate,TripDays*ForeignMealRate))',
        CURRENCY_FMT),
    (sec3_row+6, "Lodging Cost", f'={r_lodging}', CURRENCY_FMT),
    (sec3_row+7, "Travel Expenses",
        f'=Airfare+HotelCost+RentalCar', CURRENCY_FMT),
    (sec3_row+8, "Grand Total",
        f'=SUM(B{sec3_row+3}:B{sec3_row+4})+B{sec3_row+5}+B{sec3_row+6}+B{sec3_row+7}',
        CURRENCY_FMT),
]
for row, label, formula, fmt in calc_costs:
    make_label(ws_calc, row, 1, label, bold=(label in ("Total Labor Cost", "Grand Total")))
    c = make_calc_cell(ws_calc, row, 2, formula, fmt)
    if label == "Grand Total":
        c.font = Font(bold=True, size=12)
        c.fill = TOTAL_FILL

# Named ranges for key calc engine cells (used by Summary)
calc_named = {
    "CalcTotalWorkHours":  f"$B${sec1_row+2}",
    "CalcTotalRegHours":   f"$B${sec1_row+3}",
    "CalcTotalOTHours":    f"$B${sec1_row+4}",
    "CalcTotalTravHours":  f"$B${sec1_row+5}",
    "CalcStraightTime":    f"$B${sec3_row+1}",
    "CalcOTPremium":       f"$B${sec3_row+2}",
    "CalcTotalLabor":      f"$B${sec3_row+3}",
    "CalcTravelTimeCost":  f"$B${sec3_row+4}",
    "CalcMealsCost":       f"$B${sec3_row+5}",
    "CalcLodgingCost":     f"$B${sec3_row+6}",
    "CalcTravelExpenses":  f"$B${sec3_row+7}",
    "CalcGrandTotal":      f"$B${sec3_row+8}",
}
for name, ref in calc_named.items():
    wb.defined_names.add(DefinedName(name, attr_text=f"Calc_Engine!{ref}"))

set_col_widths(ws_calc, [26, 18])
ws_calc.protection.sheet = True
ws_calc.protection.password = ""  # protected but no password for MVP

# ===================================================================
# 8. Summary_Output
# ===================================================================
ws_summary = wb.create_sheet("Summary_Output")
ws_summary.sheet_properties.tabColor = "7030A0"

ws_summary.cell(row=1, column=1, value="Trip Quote Summary — ERP Entry").font = Font(bold=True, size=14)
ws_summary.merge_cells("A1:E1")

# Trip info readback
info_rows = [
    (3, "Trip Name:",  "=TripName"),
    (4, "Quote ID:",   "=QuoteID"),
    (5, "Customer:",   "=Customer"),
    (6, "Program:",    "=Program"),
    (7, "Trip Type:",  "=TripType"),
    (8, "Trip Dates:", '=IF(DepartDate="","",TEXT(DepartDate,"MM/DD/YYYY")&" — "&TEXT(ReturnDate,"MM/DD/YYYY"))'),
    (9, "Trip Days:",  "=TripDays"),
]
for row, label, formula in info_rows:
    make_label(ws_summary, row, 1, label)
    ws_summary.cell(row=row, column=2, value=formula).border = THIN_BORDER

# Summary table
sum_start = 11
sum_headers = ["Line", "Category", "Description", "Quantity", "Amount"]
for col, h in enumerate(sum_headers, start=1):
    ws_summary.cell(row=sum_start, column=col, value=h)
style_header_row(ws_summary, sum_start, len(sum_headers))

summary_lines = [
    (1, "Labor",    "Regular Time (Straight Time)", "=CalcTotalWorkHours",  "=CalcStraightTime"),
    (2, "Labor",    "Overtime Premium",              "=CalcTotalOTHours",    "=CalcOTPremium"),
    (3, "Labor",    "Travel Time",                   "=CalcTotalTravHours",  "=CalcTravelTimeCost"),
    (4, "Per Diem", "Lodging",                       "=TripDays",            "=CalcLodgingCost"),
    (5, "Per Diem", "Meals & Incidentals",           "=TripDays",            "=CalcMealsCost"),
    (6, "Travel",   "Airfare",                       1,                       "=Airfare"),
    (7, "Travel",   "Hotel",                         1,                       "=HotelCost"),
    (8, "Travel",   "Rental Car",                    1,                       "=RentalCar"),
]

for i, (line, cat, desc, qty, amount) in enumerate(summary_lines):
    r = sum_start + 1 + i
    ws_summary.cell(row=r, column=1, value=line).border = THIN_BORDER
    ws_summary.cell(row=r, column=2, value=cat).border = THIN_BORDER
    ws_summary.cell(row=r, column=3, value=desc).border = THIN_BORDER
    c = ws_summary.cell(row=r, column=4, value=qty)
    c.border = THIN_BORDER
    c.number_format = "#,##0.00"
    c = ws_summary.cell(row=r, column=5, value=amount)
    c.border = THIN_BORDER
    c.number_format = CURRENCY_FMT

# Grand total row
gt_row = sum_start + 1 + len(summary_lines)
ws_summary.cell(row=gt_row, column=1).border = THIN_BORDER
ws_summary.cell(row=gt_row, column=2).border = THIN_BORDER
ws_summary.cell(row=gt_row, column=3, value="GRAND TOTAL").font = Font(bold=True, size=12)
ws_summary.cell(row=gt_row, column=3).border = THIN_BORDER
ws_summary.cell(row=gt_row, column=4).border = THIN_BORDER
c = ws_summary.cell(row=gt_row, column=5, value="=CalcGrandTotal")
c.font = Font(bold=True, size=12)
c.number_format = CURRENCY_FMT
c.fill = TOTAL_FILL
c.border = THIN_BORDER

# Apply total fill to whole row
for col in range(1, 5):
    ws_summary.cell(row=gt_row, column=col).fill = TOTAL_FILL

set_col_widths(ws_summary, [6, 12, 30, 12, 18])
ws_summary.freeze_panes = "A2"

# ===================================================================
# 9. Audit_Detail
# ===================================================================
ws_audit = wb.create_sheet("Audit_Detail")
ws_audit.sheet_properties.tabColor = "385723"

ws_audit.cell(row=1, column=1, value="Day-by-Day Cost Audit Trail").font = Font(bold=True, size=14)
ws_audit.merge_cells("A1:L1")

audit_headers = [
    "Day", "Date", "DayType", "WorkHrs", "RegHrs", "OTHrs",
    "TravHrs", "RegLabor$", "OTPremium$", "Travel$",
    "Lodging$", "MIE$", "DayTotal$"
]
for col, h in enumerate(audit_headers, start=1):
    ws_audit.cell(row=2, column=col, value=h)
style_header_row(ws_audit, 2, len(audit_headers))

for i in range(1, MAX_DAYS + 1):
    r = i + 2  # data starts row 3
    sr = i + 1  # corresponding Schedule_Input row
    nr = i + 1  # corresponding Overnights_Input row

    # Day
    ws_audit.cell(row=r, column=1, value=i).border = THIN_BORDER

    # Date (from schedule)
    make_calc_cell(ws_audit, r, 2, f'=Schedule_Input!B{sr}', DATE_FMT)

    # DayType
    make_calc_cell(ws_audit, r, 3, f'=Schedule_Input!C{sr}')

    # WorkHrs
    make_calc_cell(ws_audit, r, 4, f'=Schedule_Input!D{sr}', "#,##0.00")

    # RegHrs
    make_calc_cell(ws_audit, r, 5, f'=Schedule_Input!G{sr}', "#,##0.00")

    # OTHrs
    make_calc_cell(ws_audit, r, 6, f'=Schedule_Input!H{sr}', "#,##0.00")

    # TravHrs
    make_calc_cell(ws_audit, r, 7, f'=Schedule_Input!F{sr}', "#,##0.00")

    # RegLabor$ = WorkHours * BaseHourlyRate (straight time for all work hours)
    make_calc_cell(ws_audit, r, 8,
        f'=IF(D{r}="","",D{r}*BaseHourlyRate)', CURRENCY_FMT)

    # OTPremium$ = OTHours * (OT_Multiplier - 1) * BaseHourlyRate
    make_calc_cell(ws_audit, r, 9,
        f'=IF(F{r}="","",F{r}*(OT_Multiplier-1)*BaseHourlyRate)', CURRENCY_FMT)

    # Travel$ = TravelHours * TravelHourRate
    make_calc_cell(ws_audit, r, 10,
        f'=IF(G{r}="","",G{r}*TravelHourRate)', CURRENCY_FMT)

    # Lodging$
    make_calc_cell(ws_audit, r, 11,
        f'=IF(Overnights_Input!D{nr}="","",Overnights_Input!D{nr})', CURRENCY_FMT)

    # MIE$ (adjusted)
    make_calc_cell(ws_audit, r, 12,
        f'=IF(Overnights_Input!G{nr}="","",Overnights_Input!G{nr})', CURRENCY_FMT)

    # DayTotal$
    make_calc_cell(ws_audit, r, 13,
        f'=SUM(H{r}:L{r})', CURRENCY_FMT)

# Totals row
tot_row = MAX_DAYS + 3
ws_audit.cell(row=tot_row, column=1, value="TOTALS").font = Font(bold=True)
for col in range(1, 14):
    ws_audit.cell(row=tot_row, column=col).fill = TOTAL_FILL
    ws_audit.cell(row=tot_row, column=col).border = THIN_BORDER
    ws_audit.cell(row=tot_row, column=col).font = Font(bold=True)

for col in range(4, 14):
    letter = get_column_letter(col)
    c = ws_audit.cell(row=tot_row, column=col,
        value=f'=SUM({letter}3:{letter}{MAX_DAYS+2})')
    c.number_format = CURRENCY_FMT if col >= 8 else "#,##0.00"
    c.fill = TOTAL_FILL
    c.border = THIN_BORDER
    c.font = Font(bold=True)

ws_audit.freeze_panes = "A3"
set_col_widths(ws_audit, [6, 14, 10, 10, 10, 10, 10, 14, 14, 12, 12, 12, 14])

# ===================================================================
# Save
# ===================================================================
OUTPUT = "/Users/jaysamples/devproj/QuoteWorkSheets/OnSiteEstimator.xlsx"
wb.save(OUTPUT)
print(f"Workbook saved to: {OUTPUT}")
