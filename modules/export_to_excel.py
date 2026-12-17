import pyodbc
import pandas as pd

# Use the same SQL Server connection details
# as your existing load_fetched.py script.
SERVER = r"YOUR_SERVER_NAME"
DATABASE = "logsheet_analysis"

connection_string = (
    "DRIVER={ODBC Driver 17 for SQL Server};"
    f"SERVER={SERVER};"
    f"DATABASE={DATABASE};"
    "Trusted_Connection=yes;"
)

conn = pyodbc.connect(connection_string)

query = """
SELECT *
FROM dbo.raw_fetched
ORDER BY source_row;
"""

df = pd.read_sql_query(query, conn)

output_file = "logsheet_analysis_backup.xlsx"
df.to_excel(output_file, index=False)

conn.close()

print(f"Export complete: {output_file}")
print(f"Rows exported: {len(df)}")
print(f"Columns exported: {len(df.columns)}")
print("Column headers:", list(df.columns))
