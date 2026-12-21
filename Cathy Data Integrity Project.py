import pandas as pd

# Load files. df_list is the original mailing list, and df_new is the combined list Cathy had me make
df_list = pd.read_excel(r"C:\Users\daniel.melia\Downloads\FY26 DLSD save-the-date mailing list7.30.25 Final 4.14 (1).xlsx", sheet_name="Individuals")
df_new = pd.read_excel(r"C:\Users\daniel.melia\Downloads\DLSD Mailing List Nov 2025 Indivs and Orgs Combined Final.xlsx", sheet_name="Individuals")

# AI wanted me to normalize the index key fields, which is probably a good idea
df_list["Addressee"] = df_list["Addressee"].astype(str).str.strip().str.upper()
df_new["Addressee"] = df_new["Addressee"].astype(str).str.strip().str.upper()

# Filter df_new so it only contains addressees found in df_list
valid_addressees = set(df_list["Addressee"])
df_new_filtered = df_new[df_new["Addressee"].isin(valid_addressees)].copy()

# Sort both DataFrames alphabetically by addressee
df_list_sorted = df_list.sort_values("Addressee").reset_index(drop=True)
df_new_sorted = df_new_filtered.sort_values("Addressee").reset_index(drop=True)

# Compare columns and create df_final
cols_to_compare = [
    "Addrline1",
    "Addrline2",
    "City",
    "State",
    "ZIP",
    "Country",
    "Position",
    "OrgName"
]

# Merge the two dataframes on addressee so we can compare row-by-row
df_merged = df_list_sorted.merge(
    df_new_sorted,
    on="Addressee",
    how="inner",
    suffixes=("_old", "_new")
)

# Initialize df_final with the merged content
df_final = df_merged.copy()

# Add boolean comparison columns
for col in cols_to_compare:
    old_col = f"{col}_old"
    new_col = f"{col}_new"
    compare_col = f"is_{col.replace(' ', '_')}_same"

    # Compare values while treating NaNs safely
    df_final[compare_col] = df_final[old_col].fillna("") == df_final[new_col].fillna("")

# Export to Excel
output_path = r"C:\Users\daniel.melia\Downloads\FY26 DLSD Mailing List Checked 11.21.25.xlsx"
df_final.to_excel(output_path, index=False)

# Addressees in old list
old_names = set(df_list["Addressee"])

# Addressees that survived the merge
final_names = set(df_final["Addressee"])

# Which ones disappeared?
missing = old_names - final_names

print(f"Missing {len(missing)} names:")
for name in sorted(missing):
    print(repr(name))

print(f"Data integrity comparison complete. Output saved to: {output_path}")