import pandas as pd

df_1 = pd.read_excel(r"C:\Users\daniel.melia\Downloads\Math Alumni with CMPT.xlsx")
df_2 = pd.read_excel(r"C:\Users\daniel.melia\Downloads\PME Members List.xlsx")

df_1["Full Name"] = df_1["FIRST_NAME"].astype(str).str.strip().str.upper() + ' ' + df_1["LAST_NAME"].astype(str).str.strip().str.upper()
df_2["Name"] = df_2["Name"].astype(str).str.strip().str.upper()

# Boolean mask: for each name in df_2, is it found anywhere in df_1's Full Name column?
mask_found = df_2["Name"].isin(df_1["Full Name"])

# Names in df_2 that do NOT appear in df_1
df_missing = df_2[~mask_found]

df_missing.to_excel(r"C:\Users\daniel.melia\Downloads\test.xlsx", index=False)

print("Complete.")