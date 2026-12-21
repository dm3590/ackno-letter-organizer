import duckdb
import pandas as pd
from openpyxl import load_workbook

tyler_list = pd.read_excel(r"C:\Users\daniel.melia\Downloads\Math Alumni Tyler List.xlsx", sheet_name="All Potential Contacts")
all_math_alums = pd.read_excel(r"C:\Users\daniel.melia\Downloads\Math Alumni Tyler List.xlsx", sheet_name="Original Sheet w Banner Codes")
tyler_list_re = pd.read_excel(r"C:\Users\daniel.melia\Downloads\TAB 1 Math RE update.xlsx")
all_math_re = pd.read_excel(r"C:\Users\daniel.melia\Downloads\TAB 2 Math RE update.xlsx")

# Combining Dr. Tyler's list with our giving data
query_1 = """
WITH df_1 AS (
    SELECT * FROM tyler_list
),
df_2 AS (
    SELECT * FROM tyler_list_re
)
SELECT * FROM df_1
INNER JOIN df_2 ON df_1."Banner ID" = df_2."ID"
"""

# Combining the entire Institutional Research list with our giving data
query_2 = """
WITH df_3 AS (
    SELECT * FROM all_math_alums
),
df_4 AS (
    SELECT * FROM all_math_re
)
SELECT * FROM df_3
INNER JOIN df_4 ON df_3."STUDENT_ID" = df_4."ID"
"""

# Exception reports
# Report 1: People on Dr. Tyler's list who are not in our database
unmatched_query_1 = """
SELECT tyler_list.*
FROM tyler_list
LEFT JOIN tyler_list_re
    ON tyler_list."Banner ID" = tyler_list_re."ID"
WHERE tyler_list_re."ID" IS NULL
"""

# Report 2: People who are in our database but not on Dr. Tyler's list. There shouldn't be any
unmatched_query_2 = """
SELECT tyler_list_re.*
FROM tyler_list_re
LEFT JOIN tyler_list
    ON tyler_list_re."ID" = tyler_list."Banner ID"
WHERE tyler_list."Banner ID" IS NULL
"""

# Report 3: People who are on the full IR list but not in our database
unmatched_query_3 = """
SELECT all_math_alums.*
FROM all_math_alums
LEFT JOIN all_math_re
    ON all_math_alums."STUDENT_ID" = all_math_re."ID"
WHERE all_math_re."ID" IS NULL
"""

# Report 4: People who in our database but not on the full IR list. Again, there should not be any
unmatched_query_4 = """
SELECT all_math_re.*
FROM all_math_re
LEFT JOIN all_math_alums
    ON all_math_re."ID" = all_math_alums."STUDENT_ID"
WHERE all_math_alums."STUDENT_ID" IS NULL
"""

final_df_1 = duckdb.query(query_1).to_df()
final_df_2 = duckdb.query(query_2).to_df()
unmatched_query_1 = duckdb.query(unmatched_query_1).to_df()
unmatched_query_2 = duckdb.query(unmatched_query_2).to_df()
unmatched_query_3 = duckdb.query(unmatched_query_3).to_df()
unmatched_query_4 = duckdb.query(unmatched_query_4).to_df()
final_df_1.to_excel(r"C:\Users\daniel.melia\Downloads\Tyler List With Giving.xlsx", index=False)
final_df_2.to_excel(r"C:\Users\daniel.melia\Downloads\Full List With Giving.xlsx", index=False)
unmatched_query_1.to_excel(r"C:\Users\daniel.melia\Downloads\Tyler List Not in DB.xlsx", index=False)
unmatched_query_2.to_excel(r"C:\Users\daniel.melia\Downloads\DB Not in Tyler List.xlsx", index=False)
unmatched_query_3.to_excel(r"C:\Users\daniel.melia\Downloads\Full IR List Not in DB.xlsx", index=False)
unmatched_query_4.to_excel(r"C:\Users\daniel.melia\Downloads\DB Not in Full Tyler List.xlsx", index=False)
print("Success.")