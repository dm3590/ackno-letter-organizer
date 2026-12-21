import pandas as pd
from datetime import date

# --- File setup ---
today = date.today()
input_file = r"C:\Users\daniel.melia\Downloads\Weekly Gift Export 2.15 to 2.21.26.csv" # change before use
output_file = f"Weekly Gift Report 2.15 to 2.21.26.xlsx"

# --- Step 1: Read file (handles BOM automatically) ---
df = pd.read_csv(input_file, encoding="cp1252")

# --- Step 2: Define columns to merge ---
soft_credit_cols = [
    "Soft Credit Constituent Name",
    "Soft Credit Constituent Name_1",
    "Soft Credit Constituent Name_2",
]
solicitor_cols = [
    "Primary Solicitor",
    "Secondary Solicitor",
]

# --- Step 3: Combine soft credits and solicitors ---
def combine_fields(row, cols):
    """Combine multiple possible columns into one string, ignoring blanks."""
    values = [str(row[c]).strip() for c in cols if pd.notna(row.get(c)) and str(row[c]).strip()]
    return "; ".join(values)

df["Soft Credit(s)"] = df.apply(lambda row: combine_fields(row, soft_credit_cols), axis=1)
df["Primary Solicitor(s)"] = df.apply(lambda row: combine_fields(row, solicitor_cols), axis=1)

# --- Step 4: Optional - bring through one soft credit amount column (if it exists) ---
# Use first non-null value among the soft credit amount columns if needed
soft_credit_amount_cols = ["Soft Credit Amount", "Soft Credit Amount_1", "Soft Credit Amount_2"]
df["Soft Credit Amount"] = df[soft_credit_amount_cols].bfill(axis=1).iloc[:, 0]

# --- Step 5: Drop duplicates by Gift ID ---
df = df.drop_duplicates(subset=["Gift ID"], keep="first")

# --- Step 6: Select and reorder relevant columns ---
output_columns = [
    "Gift Date",
    "Gift Amount",
    "Gift Type",
    "Gift ID",
    "Gift Fund",
    "ID",
    "Name",
    "Class of",
    "Soft Credit(s)",
    "Soft Credit Amount",
    "Primary Solicitor(s)",
]

# Only keep columns that exist (avoids KeyErrors)
df = df[[c for c in output_columns if c in df.columns]]

# --- Step 7: Export to final file ---
df.to_excel(output_file, index=False)

print(f"\n Export completed successfully:\n{output_file}")