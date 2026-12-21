import re
import csv
from collections import Counter
import pandas as pd

# Use a raw string (r"...") so Windows backslashes aren't treated as escape characters
df = pd.read_csv(r"C:\Users\daniel.melia\OneDrive - manhattan.edu\Desktop\Bounced SEAP Emails\Email Dupe Checker.csv")

# Name your four email columns here
columns = ["col1", "col2", "col3", "col4"]  # replace with your actual column names

all_emails = []

for col in columns:
    for cell in df[col].dropna():  # skip empty cells
        addresses = re.split(r'\s*;\s*', str(cell).strip())
        all_emails.extend(addr for addr in addresses if addr)

# Count occurrences of each email
email_counts = Counter(all_emails)

# Write results to CSV
output_path = r"C:\Users\daniel.melia\OneDrive - manhattan.edu\Desktop\Bounced SEAP Emails\Email Dupe Results.csv"

with open(output_path, "w", newline="", encoding="utf-8") as f:
    writer = csv.writer(f)
    writer.writerow(["Email", "Count", "Is Duplicate"])
    for email, count in sorted(email_counts.items()):
        writer.writerow([email, count, "Yes" if count > 1 else "No"])

print(f"Total emails processed: {len(all_emails)}")
print(f"Unique emails: {len(email_counts)}")
print(f"Duplicates: {sum(1 for c in email_counts.values() if c > 1)}")
print(f"Results written to: {output_path}")