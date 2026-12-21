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

def identify_exclusions(df, primary_solicitor, pledge_balance, alum, last_gift_amt, parent, fy_26_total, fy_25_total, fy_24_total):
    for donor in df: 
        if pd.notna(primary_solicitor):
            is_exclusion = "TRUE"
        elif pd.notna(pledge_balance):
            is_exclusion = "TRUE"
        elif pd.notna(alum) and pd.notna(last_gift_amt):
            is_exclusion = "TRUE"
        elif parent == "Parent Former" and fy_26_total == 0 and fy_25_total == 0 and fy_24_total == 0:
            is_exclusion = "TRUE"
        else:
            is_exclusion = "FALSE"

    df["Is Exclusion"] = is_exclusion
    return df

def identify_donor_type(df, parent, is_exclusion, exception, fy_26_total, fy_25_total, fy_24_total):
    for donor in df:
        if parent == "Parent Current" and fy_26_total > 0:
            donor_type = "Current Parent FY26 Gift"
        elif is_exclusion == "TRUE":
            continue
        elif exception == "Yes" and fy_26_total > 0:
            donor_type = "Exception FY26 Gift"
        elif exception == "Yes" and fy_26_total == 0 and (fy_25_total > 0 or fy_24_total > 0):
            donor_type = "Exception FY24 or 25 Gift"    
        elif parent == "Parent Current" and fy_26_total == 0 and (fy_25_total > 0 or fy_24_total > 0):
            donor_type = "Current Parent FY24 or 25 Gift"
        elif parent == "Parent Current" and fy_26_total == 0 and fy_25_total == 0 and fy_24_total > 0:
            donor_type = "Current Parent No Giving"
        elif parent == "Former Parent" and fy_26_total > 0:
            donor_type = "Former Parent FY26 Gift"
        elif parent == "Former Parent" and fy_26_total == 0 and (fy_25_total > 0 or fy_24_total > 0):
            donor_type = "Former Parent FY24 or 25 Gift"
        else:
            return(f"Could not identify the following donor:{donor["ID"]}")
    df["Donor Type"] = donor_type
    return df

def last_gift_amt_adjuster(df, donor_type, last_gift_amt):
    for donor in df:
        if donor_type == "Current Parent FY26 Gift" or donor_type == "Exception FY26 Gift" or donor_type == "Former Parent FY26 Gift":
            last_gift_amt = last_gift_amt*1.25
        elif donor_type == "Current Parent FY24 or 25 Gift" or donor_type == "Former Parent FY24 or 25 Gift" or donor_type == "Exception FY24 or 25 Gift":
            last_gift_amt = last_gift_amt # keep the ask the same, but document 
        elif donor_type == "Current Parent No Giving" or donor_type == "Is Exclusion":
            continue
        else:
            return(f"Could not identify the following donor:{donor["ID"]}")

        df["Adjusted Last Gift Amount"] = last_gift_amt
        return

def ask_amount_calc(df, donor_type, is_exclusion, last_gift_amt):
    for donor in df:
        if is_exclusion == "TRUE":
            continue
        elif donor_type == "Current Parent No Giving":
            new_ask_amt = 100        
        elif 1 <= last_gift_amt <= 20:
            new_ask_amt = 25
        elif 20 < last_gift_amt <= 40:
            new_ask_amt = 50
        elif 40 < last_gift_amt <= 60:
            new_ask_amt = 75
        elif 60 < last_gift_amt <= 75:
            new_ask_amt = 100
        elif 76 < last_gift_amt <= 100:
            new_ask_amt = 125
        elif 101 < last_gift_amt <= 125:
            new_ask_amt = 150
        elif 126 < last_gift_amt <= 150:
            new_ask_amt = 200
        elif 150 < last_gift_amt <= 200:
            new_ask_amt = 250
        elif 200 < last_gift_amt <= 250:
            new_ask_amt = 325
        elif 250 < last_gift_amt <= 349:
            new_ask_amt = 400
        elif 349 < last_gift_amt <= 499:
            new_ask_amt = 500
        elif 499 < last_gift_amt <= 749:
            new_ask_amt = 750
        elif 749 < last_gift_amt <= 999:
            new_ask_amt = 1000
        elif 999 < last_gift_amt <= 1249:
            new_ask_amt = 1250
        elif 1249 < last_gift_amt <= 1499:
            new_ask_amt = 1500
        elif 1499 < last_gift_amt <= 1999:
            new_ask_amt = 2000
        elif 1999 < last_gift_amt <= 2499:
            new_ask_amt = 2500
        elif 2499 < last_gift_amt <= 3499:
            new_ask_amt = 3500
        elif 3500 < last_gift_amt <= 4999:
            new_ask_amt = 5000
        elif 4999 < last_gift_amt <= 7499:
            new_ask_amt = 7500
        elif 7499 < last_gift_amt <= 9999:
            new_ask_amt = 10000
        elif 9999 < last_gift_amt:
            continue
        else:
            return(f"Error: {donor["ID"]}'s last gift does not meet any of the specified criteria.")

    df["FY 27 Ask Amount"] = new_ask_amt
    return df
       
input_file = pd.read_excel(r"C:\Users\daniel.melia\Downloads\ParentFile for Ask amounts.xlsx") 
output_path = r"C:\Users\daniel.melia\Downloads\Debi Parents Ask Amounts.xlsx"

last_gift_amt = input_file["Last Gift Amount"]
parent = input_file["Parent"]
exception = input_file["Exception"]
pledge_balance = input_file["Pledge Balance 1"]
alum = input_file["Alum"]
fy_26_total = input_file["FY26 Total"]
fy_25_total = input_file["FY25 Total"]
fy_24_total = input_file["FY24 Total"]
primary_solicitor = input_file["Primary Solicitor"]

df = identify_exclusions(input_file, primary_solicitor, pledge_balance, alum, last_gift_amt, parent, fy_26_total, fy_25_total, fy_24_total)
is_exclusion = df["Is Exclusion"]

df = identify_donor_type(df, parent, is_exclusion, exception, fy_26_total, fy_25_total, fy_24_total)
donor_type = df["Donor Type"]

df = last_gift_amt_adjuster(df,donor_type,last_gift_amt)
adj_last_gift_amt = df["Adjusted Last Gift Amount"]

df = ask_amount_calc(df, donor_type, is_exclusion, adj_last_gift_amt)

df = pd.DataFrame(df)
df.to_excel(output_path, index=False)
print(f"Successfully saved to {output_path}.")