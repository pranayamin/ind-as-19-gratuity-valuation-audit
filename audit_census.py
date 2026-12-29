import pandas as pd
import sqlite3

df_census = pd.read_excel('actuarial_valuation_model.xlsx', sheet_name='Census',skiprows=3)
#collecting only active rows/columns
df = df_census.dropna(how='all').dropna(axis=1,how='all')

#loading into SQL
conn = sqlite3.connect('actuarial_audit.db')
df.to_sql('sql_census',conn, if_exists='replace',index=False)

print(list(df.columns))

#treatment for duplicates
dupes_df= """
SELECT *
FROM sql_census
GROUP BY 1
HAVING COUNT(*)>1;"""
print(pd.read_sql_query(dupes_df,conn))

#treatment for nulls
nulls_df = """
SELECT *
FROM sql_census
WHERE "DOB" IS NULL
OR "DOJ" IS NULL
OR "Monthly Salary" IS NULL;"""
print(pd.read_sql_query(nulls_df,conn))

#treatment for errors like DOB > DOJ
errors_df = """
SELECT * 
FROM sql_census
WHERE "DOJ"<="DOB";"""
print(pd.read_sql_query(errors_df,conn))

#summaries using pandas
summary_df = pd.DataFrame({
    'total_emp':[len(df)],
    'total_monthly_sal':[df['Monthly Basic Salary (₹)'].sum()],
    'avg_monthly_sal':[df['Monthly Basic Salary (₹)'].mean()]
})
with pd.ExcelWriter("Audit_Summary.xlsx", engine="openpyxl") as writer:
    summary_df.to_excel(writer, sheet_name="Summary", index=False)
    dupes_df.to_excel(writer, sheet_name="Duplicates", index=False)
    nulls_df.to_excel(writer, sheet_name="Missing_Values", index=False)
    errors_df.to_excel(writer, sheet_name="Date_Errors", index=False)

preview = """SELECT * 
FROM sql_census 
LIMIT 5;"""
print(pd.read_sql_query(preview,conn))

conn.close()