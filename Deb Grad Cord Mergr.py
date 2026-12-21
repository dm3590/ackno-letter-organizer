import pandas as pd

sheet_one = r"C:\Users\daniel.melia\Downloads\CLASS_OF 2026 Giving as of 4.28.26-Grad Fair-Rev.xlsx"
sheet_two = r"C:\Users\daniel.melia\Downloads\CLASS_OF 2026 Giving as of 4.28.26-Grad Fair.xlsx"
output_file = r"C:\Users\daniel.melia\Downloads\Class of 2026 Giving - DM - 5.5.26.xlsx"

df_one = pd.read_excel(sheet_one)
df_two = pd.read_excel(sheet_two)

cord_pickup = ["Cord pick-up"]
last_name = ["Last Name"]

# Build a lookup dictionary from Sheet One for fast searching
lookup = {}
for _, row in df_one.iterrows():
    if pd.notna(row["Last Name"]):
        lookup[str(row["Last Name"]).strip()] = row["Cord pick-up"]


for idx, row in df_two.iterrows():
    last_name_val = str(row["Last Name"]).strip() if pd.notna(row["Last Name"]) else None
    cord_pickup_val = str(row["Cord pick-up"]).strip() if pd.notna(row["Cord pick-up"]) else None

    matched_cord_pickup = None

    # Match on Addressee first
    if last_name_val in lookup:
        matched_cord_pickup = lookup[last_name_val]

    
    if matched_cord_pickup is not None:
        df_two.at[idx, "Cord pick-up"] = matched_cord_pickup

df_two.to_excel(output_file, index=False)
print(f"Output saved to {output_file}.")