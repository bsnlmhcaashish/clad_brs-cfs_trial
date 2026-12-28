# BRS & Cashflow Dashboard

Streamlit dashboard for the BSNL BRS / Cashflow workbook. Read-only.

## Run
```bash
pip install -r requirements.txt
streamlit run app.py
```
Upload the workbook from the sidebar, or place it beside `app.py` with the name set in `DEFAULT_FILE`.
Figures are the saved formula results, so recalculate and save the workbook before uploading.

## Workbook mapping
- Tables are located by heading text, not fixed row numbers.
- BA cashflow: heading at row 2, through the `Total` row above the ageing table.
- BA ageing: heading row has `ACCOUNT NUMBER` (column C) and `MORE THAN` (column D), through the next `TOTAL` row.
- Consolidated cashflow: BA columns D:V go to CASHFLOW columns E:W. Column D (number of accounts) comes from CASHFLOW.
- Consolidated ageing: BA columns D:U go to columns D:U.
- BA sheets are matched to CASHFLOW rows by BA code.

## Reconciliation checks
The app lists BA totals that differ from the CASHFLOW sheet, total rows that differ from the rows
above them, text or errors in amount cells, and missing sheets or tables.
A BA with no total row is left blank and the grand total is marked incomplete.
