"""
Comparison Report Builder
=========================

Reads the 6 weekly Raiser's Edge "Comparison Report 5 Yrs" exports from the
Downloads folder, duplicates the master Comparison Report template, populates
it, updates all date fields to today, and cross-checks the Grand Total against
the "Grand Total Check 5 Yrs" report.

Usage:
    python build_comparison_report.py
    python build_comparison_report.py --run-date 2026-07-09   (for testing)

Expected input files (in DOWNLOADS_DIR), saved as .xlsx:
    Unrestricted Comparison Report 5 Yrs.xlsx
    Restricted Comparison Report 5 Yrs.xlsx
    Alumni Functions Comparison Report 5 Yrs.xlsx
    Donor Count Comparison 5 Yrs - Alumni.xlsx
    Donor Count Comparison 5 Yrs - All.xlsx
    Grand Total Check 5 Yrs.xlsx

Output:
    A new copy of the template, saved into OUTPUT_DIR, named with today's date.
"""

import argparse
import io
import re
import shutil
import sys
import zipfile
from datetime import date
from pathlib import Path
 
from openpyxl import load_workbook
# ----------
# CONFIGURATION - adjust these paths for your machine

DOWNLOADS_DIR = Path.home() / r"C:\Users\daniel.melia\Downloads"
TEMPLATE_PATH = Path.home() / r"C:\Users\daniel.melia\OneDrive - manhattan.edu\Desktop\Completed Tasks\Comparison Reports\New Template Comparison Report.xlsx"
OUTPUT_DIR = Path.home() / r"C:\Users\daniel.melia\OneDrive - manhattan.edu\Desktop\Completed Tasks\Comparison Reports"
 
 
# Fixed filenames (without extension) the 6 RE exports always use
FEEDER_FILENAMES = {
    "unrestricted": "Unrestricted Comparison Report 5 Yrs",
    "restricted": "Restricted Comparison Report 5 Yrs",
    "alumni_functions": "Alumni Functions Comparison Report 5 Yrs",
    "donor_count_alumni": "Donor Count Comparison 5 Yrs - Alumni",
    "donor_count_all": "Donor Count Comparison 5 Yrs - All",
    "grand_total_check": "Grand Total Check 5 Yrs",
}
 
# Row in the template for each Unrestricted fund, matched by fund name as it
# appears in column A of the Unrestricted feeder report
UNRESTRICTED_FUND_ROW_MAP = {
    "Anniversary Class Fund": 7,
    "Annual Fund": 8,
    "Parents Fund": 9,
    # row 10 "Fund for Manhattan" is a template formula - not fed externally
    "Bequests": 11,
    "Brothers of the Christian Schools DENA Unrestricted Fund": 12,
    "De La Salle Dinner": 13,
    # row 14 "Alumni Functions" comes from its own report, not this one
    "Jasper Open": 15,
    "Memorial Gifts": 16,
    "Royalties/Dividends": 17
}
 
# Template columns for FY26 (current) -> FY22 (4 years back), in the
# "Total"/dollar rows (7-16, 19) and the donor-count rows (23-24)
TOTALS_COLS = ["E", "G", "J", "M", "P"]
DONOR_COLS = ["D", "G", "J", "M", "P"]
 
# Column order in each feeder file, left (current FY) to right (4 yrs back)
FEEDER_COLS = ["B", "C", "D", "E", "F"]
 
# Grand Total Check report: "Total given" column per FY (paired with a
# "Number of Donors" column we don't need, e.g. B/C=FY26, D/E=FY25, etc.)
GRAND_TOTAL_CHECK_COLS = ["C", "E", "G", "I", "K"]
 
FY_LABELS = ["FY27", "FY26", "FY25", "FY24", "FY23"]
 
 
def last_data_row(ws, cols) -> int:
    """
    Find the last (bottom-most) row that has a value in any of the given
    columns. Used for feeder reports whose total row shifts up or down as
    funds are added/removed over time - the grand total is always the very
    last populated row, so we just scan up from the bottom of the sheet.
    """
    for row_idx in range(ws.max_row, 0, -1):
        for col in cols:
            if ws[f"{col}{row_idx}"].value is not None:
                return row_idx
    raise ValueError(
        f"Could not find any data in columns {cols} - sheet may be empty "
        f"or have an unexpected layout."
    )
 
 
# --------------------------------------------------------------------------
# FILE HANDLING
# --------------------------------------------------------------------------
 
def find_feeder_file(base_name: str) -> Path:
    """Locate a feeder export (.xlsx) in Downloads."""
    candidate = DOWNLOADS_DIR / f"{base_name}.xlsx"
    if candidate.exists():
        return candidate
    raise FileNotFoundError(
        f'Could not find "{base_name}.xlsx" in {DOWNLOADS_DIR}. '
        f"Make sure it's been exported from Raiser's Edge and saved as .xlsx "
        f"with that exact name."
    )
 
 
def repair_stylesheet(path: Path) -> io.BytesIO:
    """
    Raiser's Edge / Crystal Reports "Excel Workbook" exports sometimes write
    a font 'family' value outside Excel's allowed range (0-14), which openpyxl
    rejects outright even though Excel itself opens the file fine. Clamp any
    out-of-range family values to 0 and rebuild the workbook fully in memory
    (no temp file on disk - avoids Windows locking the file while openpyxl
    still has it open).
    """
    with zipfile.ZipFile(path, "r") as zin:
        contents = {name: zin.read(name) for name in zin.namelist()}
 
    if "xl/styles.xml" not in contents:
        raise ValueError(f"{path} doesn't look like a valid .xlsx file (no styles.xml).")
 
    styles_xml = contents["xl/styles.xml"].decode("utf-8")
 
    def clamp(match):
        value = int(match.group(1))
        return f'<family val="{value if 0 <= value <= 14 else 0}"'
 
    contents["xl/styles.xml"] = re.sub(r'<family val="(\d+)"', clamp, styles_xml).encode("utf-8")
 
    buffer = io.BytesIO()
    with zipfile.ZipFile(buffer, "w", zipfile.ZIP_DEFLATED) as zout:
        for name, content in contents.items():
            zout.writestr(name, content)
    buffer.seek(0)
    return buffer
 
 
def load_feeder_workbook(path: Path):
    try:
        return load_workbook(path, data_only=True)
    except ValueError as e:
        if "stylesheet" not in str(e).lower():
            raise
        # Malformed font metadata from the RE export - repair in memory and retry
        return load_workbook(repair_stylesheet(path), data_only=True)
 
 
# --------------------------------------------------------------------------
# DATE HANDLING
# --------------------------------------------------------------------------
 
def ordinal_suffix(day: int) -> str:
    if 11 <= day % 100 <= 13:
        return "th"
    return {1: "st", 2: "nd", 3: "rd"}.get(day % 10, "th")
 
 
def update_dates(ws, run_date: date):
    """Update all 7 date-bearing cells in the template. FY labels (row 4)
    and the budget column are intentionally left untouched."""
    month_day_year = f"{run_date.strftime('%B')} {run_date.day}"
    suffix = ordinal_suffix(run_date.day)
 
    # B5: "(Figures as of June 30th, 2026)" - current year, has ordinal suffix
    ws["B5"] = f"(Figures as of {month_day_year}{suffix}, {run_date.year})"
 
    # G5/J5/M5/P5: "(Figures as of 6/30/25)" - one year back per column, no leading zeros
    for col, years_back in zip(("G", "J", "M", "P"), (1, 2, 3, 4)):
        yr = run_date.year - years_back
        ws[f"{col}5"] = f"(Figures as of {run_date.month}/{run_date.day}/{yr % 100:02d})"
 
    # B27: "Campaign Reports - June 30, 2026" - no ordinal suffix
    ws["B28"] = f"Campaign Reports - {month_day_year}, {run_date.year}"
 
    # B29: "(Figures as of June 30, 2026)" - no ordinal suffix
    ws["B30"] = f"(Figures as of {month_day_year}, {run_date.year})"
 
 
# --------------------------------------------------------------------------
# POPULATING FIGURES
# --------------------------------------------------------------------------
 
def populate_unrestricted(ws, feeder_wb):
    """Write each named fund's 5 years of totals into its template row, then
    (re)write the Fund for Manhattan formula (row 10) as the sum of
    Anniversary Class + Annual Fund + Parents Fund for each year column.
    Row 10's Budget column (D) is left alone - that's entered manually.
    Returns (fund_for_manhattan, row_values) so the caller can compute
    TOTAL UNRESTRICTED in Python for the Grand Total validation step."""
    fsheet = feeder_wb.active
    # Build a lookup of fund name -> feeder row, using column A
    name_to_row = {}
    for row in fsheet.iter_rows(min_row=1, max_col=1):
        cell = row[0]
        if cell.value and cell.value in UNRESTRICTED_FUND_ROW_MAP:
            # Each fund name appears twice (wrapped label); keep the row
            # that actually has numbers next to it
            if fsheet[f"B{cell.row}"].value is not None:
                name_to_row[cell.value] = cell.row
 
    missing = set(UNRESTRICTED_FUND_ROW_MAP) - set(name_to_row)
    if missing:
        print(
            f"Note: {', '.join(sorted(missing))} had no activity in any of the "
            f"5 fiscal years and didn't appear in the export - imputing $0."
        )
 
    row_values = {row: {} for row in [7, 8, 9, 11, 12, 13, 15, 16, 17]}
    # old code: row_values = {row: {} for row in [7, 8, 9, 11, 12, 14, 15, 16]}
    
    for fund_name, template_row in UNRESTRICTED_FUND_ROW_MAP.items():
        feeder_row = name_to_row.get(fund_name)
        for feeder_col, template_col in zip(FEEDER_COLS, TOTALS_COLS):
            value = (fsheet[f"{feeder_col}{feeder_row}"].value or 0) if feeder_row else 0
            ws[f"{template_col}{template_row}"] = value
            row_values[template_row][template_col] = value
 
    # Fund for Manhattan (row 10) = Anniv. Class (7) + Annual Fund (8) + Parents Fund (9)
    fund_for_manhattan = {}
    for col in TOTALS_COLS:
        ws[f"{col}10"] = f"={col}7+{col}8+{col}9"
        fund_for_manhattan[col] = row_values[7][col] + row_values[8][col] + row_values[9][col]
 
    return fund_for_manhattan, row_values
 
 
def populate_single_total_row(ws, feeder_wb, template_row, template_cols=TOTALS_COLS):
    """For feeder reports where we only need their own bottom-line total
    row (Alumni Functions, Restricted, Donor Counts) mapped to one
    template row. The feeder's total row is found dynamically as the last
    populated row, since the number of funds - and therefore the total
    row's position - can change over time. Returns {template_col: value}
    for validation use."""
    fsheet = feeder_wb.active
    feeder_total_row = last_data_row(fsheet, FEEDER_COLS)
    values = {}
    for feeder_col, template_col in zip(FEEDER_COLS, template_cols):
        value = fsheet[f"{feeder_col}{feeder_total_row}"].value or 0
        ws[f"{template_col}{template_row}"] = value
        values[template_col] = value
    return values
 
 
# --------------------------------------------------------------------------
# GRAND TOTAL VALIDATION (computed in Python - no need for Excel to
# recalculate first, so no LibreOffice dependency)
# --------------------------------------------------------------------------
 
def check_grand_totals(fund_for_manhattan, row_values, restricted_values,
                        grand_total_check_wb):
    """
    Independently compute GRAND TOTAL per year (TOTAL UNRESTRICTED +
    TOTAL RESTRICTED, mirroring the template's own formulas) and compare
    against the Grand Total Check report. Returns a list of discrepancy
    strings (empty if all match).
    """
    check_sheet = grand_total_check_wb.active
    check_total_row = last_data_row(check_sheet, GRAND_TOTAL_CHECK_COLS)
    discrepancies = []
 
    for fy_label, template_col, check_col in zip(FY_LABELS, TOTALS_COLS, GRAND_TOTAL_CHECK_COLS):
        total_unrestricted = fund_for_manhattan[template_col] + sum(
            row_values[row][template_col] for row in [11, 12, 13, 14, 15, 16, 17]
        )
        grand_total = total_unrestricted + restricted_values[template_col]
 
        check_value = check_sheet[f"{check_col}{check_total_row}"].value or 0
 
        if grand_total != check_value:
            discrepancies.append(
                f"{fy_label}: computed GRAND TOTAL = {grand_total:,.2f}, "
                f"Grand Total Check = {check_value:,.2f} "
                f"(difference: {grand_total - check_value:,.2f})"
            )
 
    return discrepancies
 
 
# --------------------------------------------------------------------------
# MAIN
# --------------------------------------------------------------------------
 
def main():
    parser = argparse.ArgumentParser()
    parser.add_argument(
        "--run-date", type=str, default=None,
        help="Override run date as YYYY-MM-DD (defaults to today; for testing)",
    )
    args = parser.parse_args()
    run_date = date.fromisoformat(args.run_date) if args.run_date else date.today()
 
    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
 
    # 1. Duplicate the template
    output_name = f"Comparison Report {run_date.strftime('%m.%d.%y')}.xlsx"
    output_path = OUTPUT_DIR / output_name
    shutil.copy(TEMPLATE_PATH, output_path)
    print(f"Duplicated template -> {output_path}")
 
    wb = load_workbook(output_path)
    ws = wb.active
 
    # 2. Update dates
    update_dates(ws, run_date)
    print("Updated date fields.")
 
    # 3. Populate from each feeder report (also collecting values in Python
    #    for the Grand Total check at the end)
    unrestricted_path = find_feeder_file(FEEDER_FILENAMES["unrestricted"])
    fund_for_manhattan, row_values = populate_unrestricted(
        ws, load_feeder_workbook(unrestricted_path)
    )
    print("Populated Unrestricted figures.")
 
    alumni_func_path = find_feeder_file(FEEDER_FILENAMES["alumni_functions"])
    row_values[14] = populate_single_total_row(
        ws, load_feeder_workbook(alumni_func_path), template_row=14,
    )
    print("Populated Alumni Functions total.")
 
    restricted_path = find_feeder_file(FEEDER_FILENAMES["restricted"])
    restricted_values = populate_single_total_row(
        ws, load_feeder_workbook(restricted_path), template_row=20,
    )
    print("Populated TOTAL RESTRICTED.")
 
    donor_alumni_path = find_feeder_file(FEEDER_FILENAMES["donor_count_alumni"])
    populate_single_total_row(
        ws, load_feeder_workbook(donor_alumni_path),
        template_row=24, template_cols=DONOR_COLS,
    )
    print("Populated Alumni Donors.")
 
    donor_all_path = find_feeder_file(FEEDER_FILENAMES["donor_count_all"])
    populate_single_total_row(
        ws, load_feeder_workbook(donor_all_path),
        template_row=25, template_cols=DONOR_COLS,
    )
    print("Populated Total Donors.")
 
    wb.save(output_path)
 
    # 4. Cross-check Grand Total (computed in Python; the file's own
    #    formulas will recalculate normally the next time it's opened
    #    in Excel - no need to force recalculation here)
    grand_total_check_path = find_feeder_file(FEEDER_FILENAMES["grand_total_check"])
    discrepancies = check_grand_totals(
        fund_for_manhattan, row_values, restricted_values,
        load_feeder_workbook(grand_total_check_path),
    )
 
    print()
    if discrepancies:
        print("Completed - with Grand Total discrepancies:")
        for d in discrepancies:
            print(f"  - {d}")
    else:
        print("Completed")
 
    return 0 if not discrepancies else 1
 
 
if __name__ == "__main__":
    sys.exit(main())