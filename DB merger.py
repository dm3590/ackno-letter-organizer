"""
Merge a SECONDARY reports.duckdb file into the PRIMARY one.

Run:
    python merge_databases.py <primary_db_path> <secondary_db_path>

The PRIMARY file is the one that gets updated in place -- it should be the
one you intend to keep using going forward. The SECONDARY file is only read
from; it is never modified.

For each weekly table (fund_totals, pct_of_budget, donor_counts,
campaign_report), any report_date present in the secondary DB but NOT in the
primary DB gets copied over. If a report_date exists in BOTH files, that
week is left untouched in the primary and a warning is printed -- rather
than silently choosing one version, so you can manually compare them if it
ever happens.

For fy_budgets (keyed by fiscal_year + category, not report_date), any
(fiscal_year, category) present in secondary but not in primary gets copied
over. If a key exists in both with the SAME budget value, nothing happens.
If it exists in both with a DIFFERENT value, that's printed as a conflict
and skipped -- again, left for you to resolve manually rather than guessed at.
"""
import sys
from pathlib import Path
import duckdb

WEEKLY_TABLES = {
    "fund_totals": ["report_date", "fiscal_year", "as_of_date", "category", "total"],
    "pct_of_budget": ["report_date", "fiscal_year", "category", "pct"],
    "donor_counts": ["report_date", "fiscal_year", "category", "count"],
    "campaign_report": ["report_date", "section", "category", "value"],
}


def merge_weekly_table(con, table, cols):
    cols_sql = ", ".join(cols)

    primary_dates = {r[0] for r in con.execute(f"SELECT DISTINCT report_date FROM {table}").fetchall()}
    secondary_dates = {r[0] for r in con.execute(f"SELECT DISTINCT report_date FROM secondary.{table}").fetchall()}

    only_in_secondary = secondary_dates - primary_dates
    overlapping = primary_dates & secondary_dates

    if overlapping:
        print(f"  [{table}] {len(overlapping)} report_date(s) exist in BOTH files "
              f"-- left as-is in primary, not overwritten: {sorted(overlapping)}")

    if not only_in_secondary:
        print(f"  [{table}] nothing new to copy.")
        return 0

    placeholders = ",".join(["?"] * len(only_in_secondary))
    con.execute(
        f"INSERT INTO {table} ({cols_sql}) "
        f"SELECT {cols_sql} FROM secondary.{table} WHERE report_date IN ({placeholders})",
        list(only_in_secondary)
    )
    print(f"  [{table}] copied {len(only_in_secondary)} report_date(s) from secondary: {sorted(only_in_secondary)}")
    return len(only_in_secondary)


def merge_budgets(con):
    secondary_rows = con.execute(
        "SELECT fiscal_year, category, budget, first_seen_report_date, last_updated_report_date "
        "FROM secondary.fy_budgets"
    ).fetchall()

    inserted, conflicts, skipped = 0, 0, 0
    for fy, category, budget, first_seen, last_updated in secondary_rows:
        existing = con.execute(
            "SELECT budget FROM fy_budgets WHERE fiscal_year = ? AND category = ?", [fy, category]
        ).fetchone()
        if existing is None:
            con.execute(
                "INSERT INTO fy_budgets VALUES (?, ?, ?, ?, ?)",
                [fy, category, budget, first_seen, last_updated]
            )
            inserted += 1
        elif existing[0] != budget:
            print(f"  [fy_budgets] CONFLICT for {fy} / {category}: "
                  f"primary has {existing[0]}, secondary has {budget}. Skipped -- resolve manually.")
            conflicts += 1
        else:
            skipped += 1

    print(f"  [fy_budgets] {inserted} new, {conflicts} conflicts (skipped), {skipped} already matched.")
    return inserted, conflicts


def main(primary_path, secondary_path):
    primary_path, secondary_path = Path(primary_path), Path(secondary_path)
    if not primary_path.exists():
        print(f"ERROR: primary database not found at '{primary_path}'")
        sys.exit(1)
    if not secondary_path.exists():
        print(f"ERROR: secondary database not found at '{secondary_path}'")
        sys.exit(1)

    con = duckdb.connect(str(primary_path))
    con.execute(f"ATTACH '{secondary_path}' AS secondary (READ_ONLY)")

    print(f"Merging '{secondary_path.name}' into '{primary_path.name}'...\n")

    for table, cols in WEEKLY_TABLES.items():
        merge_weekly_table(con, table, cols)

    merge_budgets(con)

    con.execute("DETACH secondary")
    con.close()
    print(f"\nDone. '{primary_path}' now contains the merged data. "
          f"'{secondary_path}' was not modified -- safe to archive or delete once you've spot-checked the merge.")


if __name__ == "__main__":
    if len(sys.argv) != 3:
        print("Usage: python merge_databases.py <primary_db_path> <secondary_db_path>")
        sys.exit(1)
    main(sys.argv[1], sys.argv[2])