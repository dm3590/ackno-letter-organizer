import numpy as np
import pandas as pd

# Four step process: 
# -----
# Step One: Identify and remove exclusions:
#   People under management
#   Parents who are alums and have given at least once before      
#   People with pledges
#   Former parents with no gifts in FY 24 or 25
# -----
# Step Two: Identify Donor Type
#   Donor Types:
#       Current Parent, FY26 Gift
#       Current Parent, FY24 or 25 Gift
#       Current Parent, No Giving
#       Former Parent, FY26 Gift
#       Former Parent, FY24 or 25 Gift  
#       Is Exception, FY26 Gift
#       Is Exception, FY24 or 25 Gift
# -----
# Step Three: Set Last Gift Amount for calculations
#   last_gift_amount is calculated by donor_type
#   for is_exception, use the same calc as for former parents
# -----
# Step Four: Calculate ask amounts
#   Skip donors for whom is_exclusion == TRUE
#   last_gift_amount_calc will have already adjusted last_gift_amount; use this to calculate and populate "FY 27 Ask Amount"
#   for Current Parent, No Giving, there will have to be a hard exception, where $100 is automatically set as the ask amount
# -----
# Step Five: def main()
#   Run all four functions on the sheet
#   After populating "FY 27 Ask Amount, pd.to_excel("path.xlsx")

def identify_exclusions(df):
    primary_solicitor = df["Primary Solicitor"]
    pledge_balance = df["Pledge Balance 1"]
    alum = df["Alum"]
    last_gift_amt = df["Last Gift Amount"]
    parent = df["Parent"]
    fy_26_total = df["FY26 Total"]
    fy_25_total = df["FY25 Total"]
    fy_24_total = df["FY24 Total"]

    is_exclusion = (
        primary_solicitor.notna()
        | pledge_balance.notna()
        | (alum.notna() & last_gift_amt.notna())
        | (
            (parent == "Parent Former")
            & (fy_26_total == 0)
            & (fy_25_total == 0)
            & (fy_24_total == 0)
        )
    )

    df["Is Exclusion"] = is_exclusion
    return df


def identify_donor_type(df):
    parent = df["Parent"]
    exception = df["Exception"]
    fy_26_total = df["FY26 Total"]
    fy_25_total = df["FY25 Total"]
    fy_24_total = df["FY24 Total"]
    is_exclusion = df["Is Exclusion"]

    conditions = [
        is_exclusion,
        (exception == "Yes") & (fy_26_total > 0),
        (exception == "Yes") & (fy_26_total == 0) & ((fy_25_total > 0) | (fy_24_total > 0)),
        (parent == "Parent Current") & (fy_26_total > 0),
        (parent == "Parent Current") & (fy_26_total == 0) & ((fy_25_total > 0) | (fy_24_total > 0)),
        (parent == "Parent Current") & (fy_26_total == 0) & (fy_25_total == 0) & (fy_24_total == 0),
        (parent == "Parent Former") & (fy_26_total > 0),
        (parent == "Parent Former") & (fy_26_total == 0) & ((fy_25_total > 0) | (fy_24_total > 0)),
    ]
    choices = [
        "Is Exclusion",
        "Exception FY26 Gift",
        "Exception FY24 or 25 Gift",
        "Current Parent FY26 Gift",
        "Current Parent FY24 or 25 Gift",
        "Current Parent No Giving",
        "Former Parent FY26 Gift",
        "Former Parent FY24 or 25 Gift",
    ]

    df["Donor Type"] = np.select(conditions, choices, default="Could Not Identify")

    unidentified = df.loc[df["Donor Type"] == "Could Not Identify"]
    if not unidentified.empty:
        print(f"WARNING: {len(unidentified)} donor(s) could not be classified. "
              f"Check df['Donor Type'] == 'Could Not Identify' rows (e.g. IDs: "
              f"{unidentified['ID'].head(5).tolist()}).")

    return df

# edit this as per Debi's specifications: anyone who gave in FY24 or 25 
# should be asked for an ask amount relative to their total giving in the most recent fiscal year in which they gave,
# rather than for the exact amount that they last gave
def last_gift_amt_adjuster(df):
    donor_type = df["Donor Type"]
    last_gift_amt = df["Last Gift Amount"]
    fy_26_total = df["FY26 Total"]

    fy26_gift_types = ["Current Parent FY26 Gift", "Exception FY26 Gift", "Former Parent FY26 Gift"]
    fy24_25_gift_types = [
        "Current Parent FY24 or 25 Gift",
        "Former Parent FY24 or 25 Gift",
        "Exception FY24 or 25 Gift",
    ]

    conditions = [
        donor_type.isin(fy26_gift_types),
        donor_type.isin(fy24_25_gift_types),
    ]
    choices = [
        fy_26_total,
        last_gift_amt,  # unchanged, but explicitly so 
    ]

    # "Current Parent No Giving" and "Is Exclusion" fall through to NaN on purpose —
    # they don't use Adjusted Last Gift Amount downstream.
    df["Adjusted Last Gift Amount"] = np.select(conditions, choices, default=np.nan)
    return df


def ask_amount_calc(df):
    donor_type = df["Donor Type"]
    is_exclusion = df["Is Exclusion"]
    adj_last_gift_amt = df["Adjusted Last Gift Amount"]

    # Boundaries are contiguous (no gaps) — each tier's floor is the
    # previous tier's ceiling, so every value >0 lands somewhere.
    bins = [0, 20, 40, 60, 75, 100, 125, 150, 200, 250, 349, 499, 550,
            749, 999, 1249, 1499, 1999, 2499, 3499, 4999, 7499, 9999, np.inf]
    # pd.cut doesn't allow NaN as a label, so the last tier (gifts > 9999,
    # which the original code left blank) uses a -1 sentinel, swapped for
    # NaN right after.
    NO_ASK_SENTINEL = -1
    labels = [25, 50, 75, 100, 125, 150, 200, 250, 325, 400, 500, 625, 750,
          1000, 1250, 1500, 2000, 2500, 3500, 5000, 7500, 10000, NO_ASK_SENTINEL]
    # Asks above 10,000 are blank since Debi will evaluate them by hand

    tiered = pd.cut(adj_last_gift_amt, bins=bins, labels=labels, right=True,
                     include_lowest=False, ordered=False)
    tiered = tiered.astype(float)
    tiered = tiered.replace(NO_ASK_SENTINEL, np.nan)

    df["FY 27 Ask Amount"] = tiered
    # Hard exception: current parents with no giving history always get a flat $100 ask
    df.loc[donor_type == "Current Parent No Giving", "FY 27 Ask Amount"] = 100
    # Excluded donors get no ask amount at all
    df.loc[is_exclusion, "FY 27 Ask Amount"] = np.nan

    unassigned = df.loc[
        df["FY 27 Ask Amount"].isna() & ~is_exclusion & (adj_last_gift_amt.notna())
    ]
    if not unassigned.empty:
        print(f"WARNING: {len(unassigned)} donor(s) have a last gift amount outside all "
              f"defined tiers (e.g. > $10,000 or <= $0) and got no ask amount. "
              f"IDs: {unassigned['ID'].head(5).tolist()}")

    return df


def main():
    input_file = pd.read_excel(r"C:\Users\daniel.melia\Downloads\ParentFile for Ask amounts.xlsx")
    output_path = r"C:\Users\daniel.melia\Downloads\Debi Parents Ask Amounts Revised.xlsx"

    df = identify_exclusions(input_file)
    df = identify_donor_type(df)
    df = last_gift_amt_adjuster(df)
    df = ask_amount_calc(df)

    df.to_excel(output_path, index=False)
    print(f"Successfully saved to {output_path}.")


if __name__ == "__main__":
    main()