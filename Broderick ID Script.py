import pandas as pd

sheet_one = r"C:\Users\daniel.melia\Downloads\Broderick Mailing List 05.01.25.xlsx"
sheet_two = r"C:\Users\daniel.melia\Downloads\Broderick Mailing List 2026.xlsx"
output_file = r"C:\Users\daniel.melia\Downloads\Broderick Mailing List 2026 - Processed.xlsx"

df_one = pd.read_excel(sheet_one)
df_two = pd.read_excel(sheet_two)

addressee = ["Addressee"]
id_number = ["ID"]
org_name = ["OrgName"]

# Build a lookup dictionary from Sheet One for fast searching
# Maps both Addressee and OrgName values to their corresponding ID
lookup = {}
for _, row in df_one.iterrows():
    if pd.notna(row["Addressee"]):
        lookup[str(row["Addressee"]).strip()] = row["ID"]


for idx, row in df_two.iterrows():
    addressee_val = str(row["Addressee"]).strip() if pd.notna(row["Addressee"]) else None
    orgname_val = str(row["OrgName"]).strip() if pd.notna(row["OrgName"]) else None

    matched_id = None

    # Match on Addressee first
    if addressee_val and addressee_val in lookup:
        matched_id = lookup[addressee_val]
    elif orgname_val and orgname_val in lookup:
        matched_id = lookup[orgname_val]
    
    if matched_id is not None:
        df_two.at[idx, "ID"] = matched_id

df_two.to_excel(output_file, index=False)
print(f"Output saved to {output_file}.")