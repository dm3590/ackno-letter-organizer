import numpy as np
import pandas as pd

def identify_exclusions(df):
    primary_solicitor = df["Primary Solicitor"]
    pledge_balance = df["Pledge Balance 1"]
    last_gift_amt = df["Last Gift Amount"]
    last_gift_date = pd.to_datetime(df['Last Gift Date'], format='%m/%d/%Y', errors='coerce')

    is_exclusion = (
        primary_solicitor.notna()
        | pledge_balance.notna()
        | (last_gift_amt >= 10000)
        | (last_gift_date >= pd.Timestamp(2026,6,30))
    )

    df["Is Exclusion"] = is_exclusion
    return df


def identify_donor_type(df):
    is_exclusion = df["Is Exclusion"]
    last_gift_date = pd.to_datetime(df['Last Gift Date'], format='%m/%d/%Y', errors='coerce')
    mega_lapsed_date = pd.Timestamp(2017,6,30)
    super_lapsed_date = pd.Timestamp(2022,6,30)
    sybunt_date = pd.Timestamp(2025,6,30)
    lybunt_date = pd.Timestamp(2026,6,30)

    conditions = [
        is_exclusion,
        (last_gift_date < mega_lapsed_date) | pd.isna(last_gift_date),
        (last_gift_date >= mega_lapsed_date) & (last_gift_date < super_lapsed_date),
        (last_gift_date >= super_lapsed_date) & (last_gift_date < sybunt_date),
        (last_gift_date >= sybunt_date) & (last_gift_date < lybunt_date)
    ]
    choices = [
        "Is Exclusion",
        "Mega Lapsed/Non Donor",
        "Super Lapsed",
        "Sybunt",
        "Lybunt",
    ]

    df["Donor Type"] = np.select(conditions, choices, default="Could Not Identify")

    unidentified = df.loc[df["Donor Type"] == "Could Not Identify"]
    if not unidentified.empty:
        print(f"WARNING: {len(unidentified)} donor(s) could not be classified. "
              f"Check df['Donor Type'] == 'Could Not Identify' rows (e.g. IDs: "
              f"{unidentified['ID'].head(5).tolist()}).")

    return df

def identify_alumni_type(df):
    class_year = df["Class of"].str.lstrip("'").astype(int)
    class_year = np.where(class_year > 30, 1900 + class_year, 2000 + class_year)
    df["Reunion"] = (2027 - class_year) % 5 == 0
    df["Young Alumni"] = class_year > 2017
    df["Adj Class Year"] = class_year

    return df


def donor_subtype(df):
    donor_type = df["Donor Type"]
    is_exclusion = df["Is Exclusion"]
    young_alumni = df["Young Alumni"]
    reunion = df["Reunion"]
    class_year = df["Adj Class Year"]
    last_gift_amt = df["Last Gift Amount"]

    conditions = [
        is_exclusion,
        (class_year == 2027) & pd.isna(last_gift_amt),
        (class_year < 2027) & (class_year >= 2022) & ((last_gift_amt <= 25) | pd.isna(last_gift_amt)),
        (class_year >= 2017) & (class_year < 2022) & pd.isna(last_gift_amt), # Will this include people who have given, or will they be counted as super lapsed?
        (donor_type == "Mega Lapsed/Non Donor") & (reunion == False), # reunion[~reunion]
        (donor_type == "Mega Lapsed/Non Donor") & (reunion == True),
        (donor_type == "Super Lapsed") & (young_alumni == True) & (reunion == False),
        (donor_type == "Super Lapsed") & (young_alumni == False) & (reunion == False),
        (donor_type == "Super Lapsed") & (young_alumni == True) & (reunion == True),
        (donor_type == "Super Lapsed") & (young_alumni == False) & (reunion == True),
        (donor_type == "Sybunt") & (young_alumni == True) & (reunion == False),
        (donor_type == "Sybunt") & (young_alumni == False) & (reunion == False),
        (donor_type == "Sybunt") & (young_alumni == True) & (reunion == True),
        (donor_type == "Sybunt") & (young_alumni == False) & (reunion == True),
        (donor_type == "Lybunt") & (young_alumni == True) & (reunion == False),
        (donor_type == "Lybunt") & (young_alumni == False) & (reunion == False),
        (donor_type == "Lybunt") & (young_alumni == True) & (reunion == True),
        (donor_type == "Lybunt") & (young_alumni == False) & (reunion == True),
    ]

    choices = [
        "Is Exclusion",
        "Class of 2027",
        "Class of 2022-2026 Low/Non-Donor",
        "Class of 2017-2021 Non-Donor",
        "Mega Lapsed/Non Donor Alumni",
        "Mega Lapsed/Non Donor Alumni Reunion",
        "YA Super Lapsed",
        "Super Lapsed",
        "YA Super Lapsed Reunion",
        "Super Lapsed Reunion",
        "YA Sybunt",        
        "Sybunt",
        "YA Sybunt Reunion",
        "Sybunt Reunion",
        "YA Lybunt",
        "Lybunt",
        "YA Lybunt Reunion",
        "Lybunt Reunion",
    ]

    df["Donor Subtype"] = np.select(conditions, choices, default="Could Not Identify")
    unassigned = df.loc[df["Donor Subtype"] == "Could Not Identify"]
    if not unassigned.empty:
        print(f"WARNING: {len(unassigned)} donor(s) could not be assigned a subtype. "
          f"IDs: {unassigned['ID'].head(5).tolist()}")
    return df


def ask_amount_calc(df):
    donor_subtype = df["Donor Subtype"]
    is_exclusion = df["Is Exclusion"]
    last_gift_amt = df["Last Gift Amount"]
    fy_26_total = df["FY26 Total"]
    adj_last_gift_amt = last_gift_amt

    conditions = [
        donor_subtype == "YA Super Lapsed", #1
        donor_subtype == "Super Lapsed", #2 
        donor_subtype == "YA Super Lapsed Reunion", #3
        donor_subtype == "Super Lapsed Reunion", #4
        donor_subtype == "YA Sybunt", #5
        donor_subtype == "Sybunt", #6
        donor_subtype == "YA Sybunt Reunion", #7
        donor_subtype == "Sybunt Reunion", #8
        donor_subtype == "YA Lybunt", #9
        donor_subtype == "Lybunt", #10
        donor_subtype == "YA Lybunt Reunion", #11
        donor_subtype == "Lybunt Reunion", #12 
    ]

    choices = [
        np.where(last_gift_amt <= 150, last_gift_amt, 151), #1
        np.where(last_gift_amt <= 150, last_gift_amt, 151), #2
        np.where(last_gift_amt > 20, last_gift_amt, 21),    #3
        np.where(last_gift_amt > 75, last_gift_amt, 76),    #4
        last_gift_amt, #5
        last_gift_amt, #6
        np.where(last_gift_amt > 20, last_gift_amt, 21),    #7
        np.where(last_gift_amt > 75, last_gift_amt, 76),    #8
        fy_26_total, #9
        fy_26_total, #10
        np.where(fy_26_total > 20, fy_26_total, 21),        #11
        fy_26_total, #12
    ]

    adj_last_gift_amt = np.select(conditions, choices, default = last_gift_amt)
    adj_last_gift_amt = pd.Series(
    np.select(conditions, choices, default=last_gift_amt),
    index=df.index
    )
    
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

    fy_27_ask_amt = tiered

    # Setting all asks while incorporating hard exceptions
    hard_exception_conditions = [
        donor_subtype == "Is Exclusion",
        donor_subtype == "Class of 2027",
        donor_subtype == "Class of 2022-2026 Low/Non-Donor",
        donor_subtype == "Class of 2017-2021 Non-Donor",
        donor_subtype == "Mega Lapsed/Non Donor Alumni",
        donor_subtype == "Mega Lapsed/Non Donor Alumni Reunion",
    ]

    hard_exception_choices = [
        np.nan,
        20.27,
        25,
        50,
        50,
        100
    ]

    df["FY27 Ask Amount"] = np.select(hard_exception_conditions, hard_exception_choices, default = fy_27_ask_amt)

    unassigned = df.loc[
        df["FY27 Ask Amount"].isna() & ~is_exclusion & (last_gift_amt.notna())
    ]
    if not unassigned.empty:
        print(f"WARNING: {len(unassigned)} donor(s) have a last gift amount outside all "
              f"defined tiers (e.g. > $10,000 or <= $0) and got no ask amount. "
              f"IDs: {unassigned['ID'].head(5).tolist()}")

    return df


def main():
    input_file = pd.read_excel(r"C:\Users\daniel.melia\Downloads\Alumni Not Managed Ask Amounts Edited.xlsx")
    output_path = r"C:\Users\daniel.melia\Downloads\Debi Alumni Not Managed Ask Amounts Edited with asks.xlsx"

    df = identify_exclusions(input_file)
    df = identify_donor_type(df)
    df = identify_alumni_type(df)
    df = donor_subtype(df)
    df = ask_amount_calc(df)

    df.to_excel(output_path, index=False)
    print(f"Successfully saved to {output_path}.")


if __name__ == "__main__":
    main()