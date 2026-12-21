"""
Extract data from a weekly "(M)M.(D)D.YY Comparison Report.xlsx" file into a
DuckDB database (reports.duckdb).

Run:  python extract_report.py <path_to_xlsx> [<path_to_xlsx> ...]

TABLES
------
fy_budgets      : fiscal_year, category, budget (DOUBLE)  -- one row per fund
                  per fiscal year, set once at the start of the FY and only
                  updated if a value legitimately changes later.
fund_totals     : report_date, fiscal_year, as_of_date, category, total (DOUBLE)
                  -- weekly dollar totals for each fund + summary row, for every
                  fiscal year column (current + historical comparison years).
pct_of_budget   : report_date, fiscal_year, category, pct (DOUBLE)
                  -- percentage of budget spent, stored as a real percentage
                  number (e.g. 87.43 meaning 87.43%), only exists for the
                  current fiscal year column since that's the only one with
                  a budget to compare against.
donor_counts    : report_date, fiscal_year, category, count (INTEGER)
campaign_report : report_date, section, category, value (DOUBLE)

The report date is parsed from the FILENAME (e.g. "7.6.26 Comparison Report.xlsx"
-> 2026-07-06). Re-running on a file for a report_date that's already stored
replaces that week's rows rather than duplicating them (fy_budgets is the one
exception -- it's keyed on fiscal_year+category, not report_date, since it
isn't tied to any single week).
"""
import sys
import re
from pathlib import Path
from datetime import datetime, date
from dateutil import parser as dateparser
import pandas as pd
import duckdb
from openpyxl import load_workbook

DB_PATH = Path("reports.duckdb")

# --- Structural map: update this if the template layout ever changes ---
# Columns are structural (position never changes); fiscal-year LABELS are read
# live from row 4 each run, since they roll forward every year (FY26 -> FY27 -> ...).
YEAR_COL_GROUPS = [
    {"header_col": "B", "metric_cols": {"Budget": "D", "Total": "E", "% of Budget": "F"}},
    {"header_col": "G", "metric_cols": {"Total": "G"}},
    {"header_col": "J", "metric_cols": {"Total": "J"}},
    {"header_col": "M", "metric_cols": {"Total": "M"}},
    {"header_col": "P", "metric_cols": {"Total": "P"}},
]

FUND_ROWS = range(7, 17)          # individual revenue fund line items
SUMMARY_ROWS = {17: "TOTAL UNRESTRICTED", 19: "TOTAL RESTRICTED", 21: "GRAND TOTAL"}
DONOR_ROWS = {23: "Alumni Donors", 24: "Total Donors"}
DONOR_VALUE_COLS = {"B": "D", "G": "G", "J": "J", "M": "M", "P": "P"}  # keyed by header_col

CAMPAIGN_BLOCKS = {
    "Invest in the Vision": {"label_col": "B", "value_col": "E", "rows": range(32, 35), "total_row": 35},
    "New Campaign": {"label_col": "H", "value_col": "M", "rows": range(32, 35), "total_row": 35},
}
CAMPAIGN_RECAP_ROWS = {37: "Amount Received", 38: "Outstanding Pledges", 39: "TOTAL"}

FILENAME_DATE_RE = re.compile(r"^(\d{1,2})\.(\d{1,2})\.(\d{2})")


def parse_report_date_from_filename(path):
    """'7.6.26 Comparison Report.xlsx' -> date(2026, 7, 6). Returns None if no match."""
    m = FILENAME_DATE_RE.match(Path(path).stem)
    if not m:
        return None
    month, day, yy = (int(x) for x in m.groups())
    try:
        return date(2000 + yy, month, day)
    except ValueError:
        return None


def extract_date(raw_text):
    """Pull a date out of strings like '(Figures as of June 30th, 2026)' or '(Figures as of 6/30/25)'."""
    if raw_text is None:
        return None
    cleaned = re.sub(r"(?i)figures as of|[()]", "", str(raw_text)).strip()
    cleaned = re.sub(r"(?<=\d)(st|nd|rd|th)", "", cleaned)
    try:
        return dateparser.parse(cleaned, fuzzy=True).date()
    except (ValueError, OverflowError):
        return None


def extract_comparison_report(ws, report_date):
    budgets, fund_totals, pct_budget, donor_counts = [], [], [], []

    year_info = []
    for group in YEAR_COL_GROUPS:
        hc = group["header_col"]
        year_info.append({
            "fiscal_year": ws[f"{hc}4"].value,
            "as_of_date": extract_date(ws[f"{hc}5"].value),
            "metric_cols": group["metric_cols"],
        })

    def pull_rows(row_range, category_lookup=None):
        for r in row_range:
            category = category_lookup[r] if category_lookup else ws[f"B{r}"].value
            if category is None:
                continue
            for yi in year_info:
                fy, as_of = yi["fiscal_year"], yi["as_of_date"]
                for metric, col in yi["metric_cols"].items():
                    val = ws[f"{col}{r}"].value
                    if val is None:
                        continue
                    if metric == "Budget":
                        budgets.append({"fiscal_year": fy, "category": category, "budget": float(val)})
                    elif metric == "Total":
                        fund_totals.append({"report_date": report_date, "fiscal_year": fy,
                                             "as_of_date": as_of, "category": category, "total": float(val)})
                    elif metric == "% of Budget":
                        pct_budget.append({"report_date": report_date, "fiscal_year": fy,
                                            "category": category, "pct": round(float(val) * 100, 4)})

    pull_rows(FUND_ROWS)
    pull_rows(SUMMARY_ROWS.keys(), SUMMARY_ROWS)

    for r, category in DONOR_ROWS.items():
        for yi, group in zip(year_info, YEAR_COL_GROUPS):
            col = DONOR_VALUE_COLS[group["header_col"]]
            val = ws[f"{col}{r}"].value
            if val is None:
                continue
            donor_counts.append({"report_date": report_date, "fiscal_year": yi["fiscal_year"],
                                  "category": category, "count": int(val)})

    return budgets, fund_totals, pct_budget, donor_counts


def extract_campaign_report(ws, report_date):
    rows = []

    def add(section, category, value):
        if value is None:
            return
        rows.append({"report_date": report_date, "section": section, "category": category, "value": float(value)})

    for section, cfg in CAMPAIGN_BLOCKS.items():
        for r in cfg["rows"]:
            label = ws[f"{cfg['label_col']}{r}"].value
            if label is None:
                continue
            add(section, label, ws[f"{cfg['value_col']}{r}"].value)
        add(section, "TOTAL", ws[f"{cfg['value_col']}{cfg['total_row']}"].value)

    for r, category in CAMPAIGN_RECAP_ROWS.items():
        add("Recap", category, ws[f"E{r}"].value)

    return rows


def ensure_tables(con):
    con.execute("""
        CREATE TABLE IF NOT EXISTS fy_budgets (
            fiscal_year VARCHAR, category VARCHAR, budget DOUBLE,
            first_seen_report_date DATE, last_updated_report_date DATE,
            UNIQUE(fiscal_year, category)
        )
    """)
    con.execute("""
        CREATE TABLE IF NOT EXISTS fund_totals (
            report_date DATE, fiscal_year VARCHAR, as_of_date DATE, category VARCHAR, total DOUBLE
        )
    """)
    con.execute("""
        CREATE TABLE IF NOT EXISTS pct_of_budget (
            report_date DATE, fiscal_year VARCHAR, category VARCHAR, pct DOUBLE
        )
    """)
    con.execute("""
        CREATE TABLE IF NOT EXISTS donor_counts (
            report_date DATE, fiscal_year VARCHAR, category VARCHAR, count INTEGER
        )
    """)
    con.execute("""
        CREATE TABLE IF NOT EXISTS campaign_report (
            report_date DATE, section VARCHAR, category VARCHAR, value DOUBLE
        )
    """)

def upsert_weekly(con, table, rows, all_cols):
    """Delete existing rows for the report_date(s) present, then insert fresh."""
    if not rows:
        return 0
    df_new = pd.DataFrame(rows)[all_cols]
    con.register("df_new", df_new)
    report_dates = df_new["report_date"].unique().tolist()
    placeholders = ",".join(["?"] * len(report_dates))
    con.execute(f"DELETE FROM {table} WHERE report_date IN ({placeholders})", report_dates)
    cols_sql = ", ".join(all_cols)
    con.execute(f"INSERT INTO {table} ({cols_sql}) SELECT {cols_sql} FROM df_new")
    con.unregister("df_new")
    return len(df_new)


def upsert_budgets(con, rows, report_date):
    """Insert new (fiscal_year, category) budgets; update in place (with a warning)
    only if a value for an existing key has actually changed."""
    if not rows:
        return 0, 0
    df_new = pd.DataFrame(rows).drop_duplicates(subset=["fiscal_year", "category"], keep="last")
    inserted, updated = 0, 0
    for _, row in df_new.iterrows():
        existing = con.execute(
            "SELECT budget FROM fy_budgets WHERE fiscal_year = ? AND category = ?",
            [row.fiscal_year, row.category]
        ).fetchone()
        if existing is None:
            con.execute(
                "INSERT INTO fy_budgets VALUES (?, ?, ?, ?, ?)",
                [row.fiscal_year, row.category, row.budget, report_date, report_date]
            )
            inserted += 1
        elif existing[0] != row.budget:
            print(f"NOTE: budget for {row.fiscal_year} / {row.category} changed "
                  f"from {existing[0]} to {row.budget} (as of {report_date}) -- updating.")
            con.execute(
                "UPDATE fy_budgets SET budget = ?, last_updated_report_date = ? "
                "WHERE fiscal_year = ? AND category = ?",
                [row.budget, report_date, row.fiscal_year, row.category]
            )
            updated += 1
    return inserted, updated


def main(paths):
    con = duckdb.connect(str(DB_PATH))
    ensure_tables(con)

    all_budgets, all_totals, all_pct, all_donors, all_campaign = [], [], [], [], []

    for p in paths:
        p = Path(p)
        report_date = parse_report_date_from_filename(p)
        if report_date is None:
            print(f"WARNING: could not parse a date from filename '{p.name}' "
                  f"(expected format like '7.6.26 Comparison Report.xlsx'). Skipping file.")
            continue
        wb = load_workbook(p, data_only=True)
        ws = wb["Sheet1"]
        budgets, totals, pct, donors = extract_comparison_report(ws, report_date)
        all_budgets += budgets
        all_totals += totals
        all_pct += pct
        all_donors += donors
        all_campaign += extract_campaign_report(ws, report_date)

    # Budgets: upsert per (fiscal_year, category), using the latest file's report_date as the "seen" marker
    latest_report_date = max((r["report_date"] for r in all_totals), default=None)
    n_budget_ins, n_budget_upd = upsert_budgets(con, all_budgets, latest_report_date)

    n_totals = upsert_weekly(con, "fund_totals", all_totals,
                              ["report_date", "fiscal_year", "as_of_date", "category", "total"])
    n_pct = upsert_weekly(con, "pct_of_budget", all_pct,
                           ["report_date", "fiscal_year", "category", "pct"])
    n_donors = upsert_weekly(con, "donor_counts", all_donors,
                              ["report_date", "fiscal_year", "category", "count"])
    n_campaign = upsert_weekly(con, "campaign_report", all_campaign,
                                ["report_date", "section", "category", "value"])

    print(f"fy_budgets: {n_budget_ins} new, {n_budget_upd} updated -> {DB_PATH}")
    print(f"fund_totals: {n_totals} rows written -> {DB_PATH}")
    print(f"pct_of_budget: {n_pct} rows written -> {DB_PATH}")
    print(f"donor_counts: {n_donors} rows written -> {DB_PATH}")
    print(f"campaign_report: {n_campaign} rows written -> {DB_PATH}")
    con.close()


if __name__ == "__main__":
    if len(sys.argv) < 2:
        print("Usage: python extract_report.py <path_to_xlsx> [<path_to_xlsx> ...]")
        sys.exit(1)
    main(sys.argv[1:])