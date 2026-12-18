"""
Monthly sales MIS report builder.

Takes a raw CRM booking export (CSV or Excel), cleans it, and writes a
formatted, management-ready Excel workbook with:
  1. Summary          - headline KPIs + Direct vs Channel Partner split
  2. RM Performance   - bookings and value by Relationship Manager, ranked
  3. TL Performance   - team-level roll-up
  4. Project Mix      - bookings by project
  5. Top Partners     - top 10 channel partners by value
  6. Clean Data       - the cleaned rows the numbers are built from

Replaces a manual routine of copy-paste, pivots and formatting.

Usage:
    python build_mis_report.py data/raw_crm_export.csv
    python build_mis_report.py data/raw_crm_export.csv --out output/
"""
import argparse
from pathlib import Path

import pandas as pd
from openpyxl import load_workbook
from openpyxl.formatting.rule import DataBarRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

HEADER_FILL = PatternFill("solid", fgColor="1F3864")
HEADER_FONT = Font(bold=True, color="FFFFFF")
TITLE_FONT = Font(bold=True, size=14, color="1F3864")
TOTAL_FILL = PatternFill("solid", fgColor="D9E1F2")
THIN = Side(style="thin", color="BFBFBF")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
INR = '"₹"#,##0'


# --------------------------------------------------------------------- #
# 1. Load and clean
# --------------------------------------------------------------------- #
def load_and_clean(path: Path) -> pd.DataFrame:
    df = pd.read_csv(path) if path.suffix.lower() == ".csv" else pd.read_excel(path)
    df.columns = [c.strip() for c in df.columns]
    df = df.dropna(how="all")                                   # blank rows

    for col in ["Project", "Source", "RM", "TL", "Status", "Channel Partner"]:
        df[col] = df[col].fillna("").astype(str).str.strip()
    df["Project"] = df["Project"].str.title()
    df["Source"] = df["Source"].str.title()
    df["Booking Date"] = pd.to_datetime(df["Booking Date"], dayfirst=True)
    df["Booking Value"] = pd.to_numeric(df["Booking Value"], errors="coerce")

    df = df[df["Status"].str.lower() != "cancelled"]             # net bookings only
    return df.sort_values("Booking Date").reset_index(drop=True)


# --------------------------------------------------------------------- #
# 2. Build the tables
# --------------------------------------------------------------------- #
def with_total(table: pd.DataFrame, label_col: str) -> pd.DataFrame:
    total = pd.Series({c: "" for c in table.columns}, dtype=object)
    total["Bookings"] = table["Bookings"].sum()
    total["Booking Value"] = table["Booking Value"].sum()
    total[label_col] = "Total"
    if "Avg Ticket" in table:
        total["Avg Ticket"] = total["Booking Value"] / total["Bookings"]
    if "Share %" in table:
        total["Share %"] = 1.0
    return pd.concat([table, total.to_frame().T], ignore_index=True)


def group_summary(df: pd.DataFrame, by: str) -> pd.DataFrame:
    t = (df.groupby(by)
           .agg(Bookings=("Booking ID", "count"), **{"Booking Value": ("Booking Value", "sum")})
           .sort_values("Booking Value", ascending=False)
           .reset_index())
    t["Avg Ticket"] = t["Booking Value"] / t["Bookings"]
    t["Share %"] = t["Booking Value"] / t["Booking Value"].sum()
    return t


def build_tables(df: pd.DataFrame) -> dict:
    rm = group_summary(df, ["TL", "RM"])
    rm.insert(0, "Rank", range(1, len(rm) + 1))
    partners = group_summary(df[df["Source"] == "Channel Partner"], "Channel Partner").head(10)
    return {
        "Summary": with_total(group_summary(df, "Source"), "Source"),
        "RM Performance": with_total(rm, "RM"),
        "TL Performance": with_total(group_summary(df, "TL"), "TL"),
        "Project Mix": with_total(group_summary(df, "Project"), "Project"),
        "Top Partners": partners,
        "Clean Data": df,
    }


# --------------------------------------------------------------------- #
# 3. Write and format
# --------------------------------------------------------------------- #
def write_report(tables: dict, df: pd.DataFrame, out_dir: Path) -> Path:
    month = df["Booking Date"].dt.strftime("%b-%Y").mode()[0]
    out_dir.mkdir(parents=True, exist_ok=True)
    out = out_dir / f"Sales_MIS_{month}.xlsx"

    with pd.ExcelWriter(out, engine="openpyxl") as xw:
        for name, table in tables.items():
            table.to_excel(xw, sheet_name=name, index=False, startrow=2)

    wb = load_workbook(out)
    for ws in wb.worksheets:
        format_sheet(ws, f"{ws.title} – {month}")

    add_kpis(wb["Summary"], df)
    wb.save(out)
    return out


def format_sheet(ws, title: str):
    ws["A1"] = title
    ws["A1"].font = TITLE_FONT
    header_row = 3
    headers = [c.value for c in ws[header_row]]

    for cell in ws[header_row]:
        cell.fill, cell.font, cell.border = HEADER_FILL, HEADER_FONT, BORDER
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    for row in ws.iter_rows(min_row=header_row + 1, max_row=ws.max_row):
        is_total = any(c.value == "Total" for c in row)
        for cell, header in zip(row, headers):
            cell.border = BORDER
            if header in ("Booking Value", "Avg Ticket"):
                cell.number_format = INR
            elif header == "Share %":
                cell.number_format = "0.0%"
            elif header == "Booking Date":
                cell.number_format = "DD-MMM-YYYY"
            if is_total:
                cell.fill, cell.font = TOTAL_FILL, Font(bold=True)

    # data bars on booking value (excluding the total row)
    if "Booking Value" in headers and ws.title != "Clean Data":
        col = get_column_letter(headers.index("Booking Value") + 1)
        last = ws.max_row - (1 if ws.cell(ws.max_row, 1).value == "Total"
                             or ws.cell(ws.max_row, 2).value == "Total" else 0)
        ws.conditional_formatting.add(
            f"{col}{header_row + 1}:{col}{last}",
            DataBarRule(start_type="min", end_type="max", color="5B9BD5"))

    for i, header in enumerate(headers, start=1):
        values = [str(c.value) for c in ws[get_column_letter(i)][header_row - 1:] if c.value]
        ws.column_dimensions[get_column_letter(i)].width = min(max(map(len, values)) + 4, 40)

    ws.freeze_panes = ws.cell(header_row + 1, 1)
    ws.sheet_view.showGridLines = False

    # print-ready: landscape, one page wide
    ws.page_setup.orientation = "landscape"
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, 0


def add_kpis(ws, df: pd.DataFrame):
    kpis = [
        ("Net Bookings", len(df), "0"),
        ("Booking Value", df["Booking Value"].sum(), INR),
        ("Avg Ticket Size", df["Booking Value"].mean(), INR),
        ("CP Share (by count)", (df["Source"] == "Channel Partner").mean(), "0.0%"),
        ("Active Partners", df.loc[df["Source"] == "Channel Partner", "Channel Partner"].nunique(), "0"),
    ]
    start_col = 8
    ws.cell(3, start_col, "KPI").fill = HEADER_FILL
    ws.cell(3, start_col + 1, "Value").fill = HEADER_FILL
    for c in (ws.cell(3, start_col), ws.cell(3, start_col + 1)):
        c.font, c.border = HEADER_FONT, BORDER
    for r, (label, value, fmt) in enumerate(kpis, start=4):
        ws.cell(r, start_col, label).border = BORDER
        v = ws.cell(r, start_col + 1, value)
        v.number_format, v.border, v.font = fmt, BORDER, Font(bold=True)
    ws.column_dimensions[get_column_letter(start_col)].width = 24
    ws.column_dimensions[get_column_letter(start_col + 1)].width = 16


def main():
    ap = argparse.ArgumentParser(description="Build the monthly sales MIS workbook.")
    ap.add_argument("input", type=Path, help="raw CRM export (.csv or .xlsx)")
    ap.add_argument("--out", type=Path, default=Path("output"), help="output folder")
    args = ap.parse_args()

    df = load_and_clean(args.input)
    out = write_report(build_tables(df), df, args.out)
    print(f"Report written: {out}  ({len(df)} net bookings)")


if __name__ == "__main__":
    main()
