# ind-as-19-gratuity-valuation-audit
Ind AS 19 Gratuity Valuation Model (PUC) in Excel with an automated Python and SQLite census audit pipeline.
# Ind AS 19 Gratuity Valuation Model & Automated Census Audit Pipeline

An end-to-end actuarial modeling and data validation project built with **Excel**, **Python (`pandas`, `openpyxl`, `sqlite3`)**, and **SQLite**.

## What's Inside
- **`actuarial valuation model-edited.xlsx`** — A 5-tab Ind AS 19 / IAS 19 gratuity valuation model using the Projected Unit Credit (PUC) method for a 25-employee census, incorporating IALM mortality tables, age-graded attrition, salary escalation, `XLOOKUP`, data validation dropdowns, and sensitivity data tables.
- **`audit_excel_census.py`** — Automated pre-valuation audit script that reads the Excel `Census` tab, cleans blank margins, loads records into a local SQLite database, and runs checks for duplicate Employee IDs, missing values (`DOB`, `DOJ`, `Monthly Salary`), and date errors (`DOJ <= DOB`).
- **`Audit_Summary.xlsx`** — Generated audit report containing summary statistics (headcount, total monthly payroll, average salary) and dedicated exception tabs (`Duplicates`, `Missing_Values`, `Date_Errors`).

## How to Run the Audit Script
1. Ensure Python is installed with `pandas` and `openpyxl`:
   ```bash
   pip install pandas openpyxl
