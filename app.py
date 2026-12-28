import io
from datetime import date
from pathlib import Path

import openpyxl
import pandas as pd
import streamlit as st

st.set_page_config(page_title="BRS & Cashflow Dashboard", page_icon="🏦", layout="wide")

DEFAULT_FILE = Path(__file__).with_name(
    "GOOGLESHEET BRS _ CASHFLOW 2026-27 NOVEMBER2026 19-12-2026 430PM.xlsx")

# BA sheet -> BA code. The code (not the row position) links a sheet to its CASHFLOW rows.
BA_CODES = {
    "CIRCLE OFFICE": 2401, "AHMEDNAGAR": 2402, "AMRAVATI": 2404, "AURANAGABAD": 2405,
    "CHANDRAPUR": 2409, "JALGAON": 2412, "KALYAN": 2414, "KOLHAPUR": 2415,
    "NAGPUR": 2417, "NANDED": 2418, "NASHIK": 2419, "GOA": 2421, "PUNE": 2423,
    "SATARA": 2427, "SOLAPUR": 2429, "TELECOM FACTORY": 7001, "WZBCCS PUNE": 2433,
    "MTNL": 2450,
}
CASH_LAST_COL = 23  # W on BA sheets (remarks)
AGE_LAST_COL = 21   # U
# BA sheet column -> CASHFLOW column. CASHFLOW has an extra column D
# (number of collection accounts), so cash figures sit one column to the right.
CASH_MAP = {c: c + 1 for c in range(4, 23)}  # D..V -> E..W
AGE_MAP = {c: c for c in range(4, 22)}       # D..U -> D..U
TOLERANCE = 0.5


def text(v):
    return " ".join(str(v).split()) if v is not None else ""


def header(v):
    # The workbook shows its ageing month headers with the Excel format "mmm-d".
    return v.strftime("%b-") + str(v.day) if isinstance(v, date) else text(v)


def unique(headers):
    seen, out = {}, []
    for h in headers:
        h = h or "Column"
        seen[h] = seen.get(h, 0) + 1
        out.append(h if seen[h] == 1 else f"{h} ({seen[h]})")
    return out


def is_number(v):
    return isinstance(v, (int, float)) and not isinstance(v, bool)


def number(v):
    return round(v, 2) + 0.0 if is_number(v) else None


def as_label(v):
    if is_number(v) and float(v).is_integer():
        return str(int(v))
    return text(v)


def find_row(ws, first, last, test):
    return next((r for r in range(first, (last or 0) + 1) if test(r)), None)


def locate(ws):
    """Return (cash_total, age_header, age_total) row numbers; None if not found."""
    age_head = find_row(ws, 5, ws.max_row, lambda r:
                        "ACCOUNT" in text(ws.cell(r, 3).value).upper()
                        and "MORE THAN" in text(ws.cell(r, 4).value).upper())
    is_total = lambda r: text(ws.cell(r, 3).value).lower() == "total"
    cash_total = find_row(ws, 4, age_head - 1 if age_head else 0, is_total)
    age_total = find_row(ws, age_head + 1, ws.max_row, is_total) if age_head else None
    return cash_total, age_head, age_total


def detail_frame(ws, head_row, first_row, total_row, last_col):
    heads = unique([header(ws.cell(head_row, c).value) for c in range(1, last_col + 1)])
    if heads[0] == "Column":
        heads[0] = "Sl No."
    rows = []
    for r in range(first_row, total_row + 1):
        raw = [ws.cell(r, c).value for c in range(1, last_col + 1)]
        # Skip unused template rows: no bank, no account and no amount.
        used = r == total_row or text(raw[1]) or text(raw[2]) or any(
            is_number(v) and abs(v) > 0.005 for v in raw[3:])
        if not used:
            continue
        row = [as_label(v) for v in raw[:3]]
        row += [number(v) for v in raw[3:min(last_col, 22)]]
        row += [text(v) for v in raw[22:]]
        rows.append(row)
    return pd.DataFrame(rows, columns=heads)


def check_cells(ws, first_row, total_row, cols, section, issues):
    """Flag non-numeric amounts, and totals that differ from the rows above them."""
    for c in cols:
        total, added = ws.cell(total_row, c), 0.0
        for r in range(first_row, total_row + 1):
            cell = ws.cell(r, c)
            if isinstance(cell.value, str) and cell.value.strip():
                issues.append((ws.title, section, cell.coordinate, "Text or Excel error in amount cell",
                               cell.value, ""))
            elif r < total_row and is_number(cell.value):
                added += cell.value
        shown = total.value if is_number(total.value) else 0.0
        if abs(added - shown) > TOLERANCE:
            issues.append((ws.title, section, total.coordinate, "Total row differs from rows above",
                           f"{shown:,.2f}", f"{added:,.2f}"))


def consolidate(wb, sheets, title_row, first_row, mapping, total_key, totals, section, issues):
    cf = wb["CASHFLOW"]
    last_col = max(mapping.values())
    heads = unique([header(cf.cell(title_row, c).value) for c in range(1, last_col + 1)])
    by_code = {}
    for r in range(first_row, cf.max_row + 1):
        if text(cf.cell(r, 3).value).lower() == "total":
            break
        code = cf.cell(r, 2).value
        if is_number(code):
            by_code[int(code)] = r

    rows, complete = [], True
    for name in sorted(sheets, key=lambda n: by_code.get(BA_CODES[n], 10**6)):
        code, ref = BA_CODES[name], by_code.get(BA_CODES[name])
        ws, total_row = wb[name], totals[name][total_key]
        if ref is None:
            issues.append((name, section, "", f"BA code {code} not found on CASHFLOW", "", ""))
        row = {c: None for c in range(1, last_col + 1)}
        row[1] = as_label(cf.cell(ref, 1).value) if ref else ""
        row[2] = str(code)
        row[3] = text(cf.cell(ref, 3).value) if ref else name.title()
        if 4 not in mapping.values():  # number of collection accounts
            row[4] = number(cf.cell(ref, 4).value) if ref else None
        if total_row is None:
            complete = False
            issues.append((name, section, "", "Total row not found; BA left blank", "", ""))
        else:
            for src, dst in mapping.items():
                row[dst] = number(ws.cell(total_row, src).value)
                if ref:
                    compiled = cf.cell(ref, dst).value
                    a = row[dst] or 0.0
                    b = compiled if is_number(compiled) else 0.0
                    if abs(a - b) > TOLERANCE:
                        issues.append((name, section, cf.cell(ref, dst).coordinate,
                                       "CASHFLOW sheet differs from BA total",
                                       str(compiled), f"{a:,.2f}"))
        rows.append([row[c] for c in range(1, last_col + 1)])

    missing = [n for n in BA_CODES if n not in sheets]
    complete = complete and not missing
    df = pd.DataFrame(rows, columns=heads)
    total = ["", "", "TOTAL" if complete else "TOTAL (INCOMPLETE)"]
    total += [round(pd.to_numeric(df.iloc[:, j]).sum(), 2) for j in range(3, last_col)]
    return pd.concat([df, pd.DataFrame([total], columns=heads)], ignore_index=True)


@st.cache_data(show_spinner="Reading workbook…")
def build_reports(file_bytes):
    # data_only=True reads the saved formula results. Only plain data is cached.
    wb = openpyxl.load_workbook(io.BytesIO(file_bytes), data_only=True)
    sheets = [n for n in BA_CODES if n in wb.sheetnames]
    issues, totals, views = [], {}, {}
    for name in BA_CODES:
        if name not in sheets:
            issues.append((name, "Workbook", "", "BA sheet missing", "", ""))
    for name in sheets:
        ws = wb[name]
        cash_total, age_head, age_total = locate(ws)
        totals[name] = {"cash": cash_total, "age": age_total}
        cash_df = age_df = None
        if cash_total:
            cash_df = detail_frame(ws, 2, 4, cash_total, CASH_LAST_COL)
            check_cells(ws, 4, cash_total, range(4, 23), "Cashflow", issues)
        else:
            issues.append((name, "Cashflow", "", "Cashflow table not found", "", ""))
        if age_total:
            # +2 skips the column-number row (1C, 2C, ...).
            age_df = detail_frame(ws, age_head, age_head + 2, age_total, AGE_LAST_COL)
            check_cells(ws, age_head + 2, age_total, range(4, 22), "Ageing", issues)
        else:
            issues.append((name, "Ageing", "", "Ageing table not found", "", ""))
        views[name] = (cash_df, age_df)

    cons_cash = cons_age = None
    month = ""
    if "CASHFLOW" in wb.sheetnames:
        cf = wb["CASHFLOW"]
        if isinstance(cf["H3"].value, date):
            month = cf["H3"].value.strftime("%B %Y")
        cons_cash = consolidate(wb, sheets, 6, 8, CASH_MAP, "cash", totals, "Cashflow", issues)
        cons_age = consolidate(wb, sheets, 48, 50, AGE_MAP, "age", totals, "Ageing", issues)

    brs_df = None
    if "BRS" in wb.sheetnames:
        ws = wb["BRS"]
        brs_df = pd.DataFrame(
            [[header(v) if isinstance(v, date) else as_label(v) for v in row]
             for row in ws.iter_rows(max_row=min(ws.max_row, 40), values_only=True)])
        brs_df.columns = [openpyxl.utils.get_column_letter(i + 1) for i in range(brs_df.shape[1])]

    issue_df = pd.DataFrame(issues, columns=[
        "Sheet", "Report", "Cell", "Finding", "Value in workbook", "Expected / added"])
    return month, cons_cash, cons_age, views, brs_df, issue_df


def show(title, df, fit=False):
    st.subheader(title)
    if df is None:
        st.warning("This table was not found in the sheet.")
        return
    config = {col: st.column_config.NumberColumn(col, format="%.2f", help=col)
              for col in df.select_dtypes("number").columns}
    height = 38 + 35 * len(df)
    st.dataframe(df, width="stretch", hide_index=True, column_config=config,
                 height=height if fit else min(height, 600))


st.title("Bank Reconciliation & Cashflow Dashboard")

st.sidebar.header("Workbook")
uploaded = st.sidebar.file_uploader("Upload an updated Excel workbook", type=["xlsx"])
if uploaded is not None:
    file_bytes, source_name = uploaded.getvalue(), uploaded.name
elif DEFAULT_FILE.exists():
    file_bytes, source_name = DEFAULT_FILE.read_bytes(), DEFAULT_FILE.name
else:
    st.info("Upload the Excel workbook to continue.")
    st.stop()

try:
    month, cons_cash, cons_age, views, brs_df, issues = build_reports(file_bytes)
except Exception as exc:
    st.error(f"Could not read workbook: {exc}")
    st.stop()

st.sidebar.success(f"Loaded: {source_name}")
st.sidebar.caption("Figures are the workbook's last saved calculation results.")
st.caption("BA-wise cashflow and age-wise uncleared cheques" + (f" | {month}" if month else ""))

if issues.empty:
    st.success("Reconciliation checks passed.")
else:
    st.warning(f"{len(issues)} reconciliation finding(s). Please check them before relying on the totals.")
    with st.expander("Show reconciliation findings"):
        st.dataframe(issues, width="stretch", hide_index=True)

st.header("Circle-level Consolidation")
if cons_cash is None:
    st.warning("CASHFLOW sheet not found.")
else:
    show("Consolidated Cashflow", cons_cash, fit=True)
    show("Consolidated Ageing of Uncleared Cheques", cons_age, fit=True)

st.divider()
st.header("Business Area / Unit-wise Views")
if views:
    for tab, (name, (cash_df, age_df)) in zip(st.tabs(list(views)), views.items()):
        with tab:
            show(f"{name.title()} — Cash Flow Statement", cash_df)
            show(f"{name.title()} — Age-wise Uncleared Cheques", age_df)
else:
    st.warning("No expected BA sheets were found in this workbook.")

if brs_df is not None:
    with st.expander("BRS — reference worksheet (first 40 rows)"):
        st.dataframe(brs_df, width="stretch", hide_index=True)

st.sidebar.download_button(
    "Download source workbook", data=file_bytes, file_name=source_name,
    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
