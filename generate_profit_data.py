"""Generate and verify the 365-day 2025 Excel profit dataset (profit_data.xlsx)."""

from __future__ import annotations

import calendar
import datetime
from pathlib import Path
import random
import zipfile
import xml.etree.ElementTree as ET

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.worksheet.table import Table, TableStyleInfo
import pandas as pd

WORKBOOK_PATH = Path(__file__).resolve().parent / "profit_data.xlsx"
SHEET_NAME = "Profit Records"
TABLE_NAME = "ProfitTable"

START_DATE = datetime.date(2025, 1, 1)
END_DATE = datetime.date(2025, 12, 31)
PROFIT_MIN = 0
PROFIT_MAX = 100
RANDOM_SEED = 2025

HEADERS = [
    "Record ID",
    "Date",
    "Day",
    "Month",
    "Month Number",
    "Profit",
    "Currency",
    "Category",
]

COLUMN_WIDTHS = {
    1: 16,  # Record ID
    2: 15,  # Date
    3: 15,  # Day
    4: 15,  # Month
    5: 18,  # Month Number
    6: 13,  # Profit
    7: 14,  # Currency
    8: 14,  # Category
}

CENTER_ALIGNED_COLS = {"Record ID", "Date", "Day", "Month Number", "Currency", "Category"}
RIGHT_ALIGNED_COLS = {"Profit"}


def generate_records(seed: int = RANDOM_SEED) -> list[dict[str, object]]:
    """Build one profit record per calendar day for all 365 days of 2025."""
    rng = random.Random(seed)
    records: list[dict[str, object]] = []
    current_date = START_DATE
    day_index = 1

    while current_date <= END_DATE:
        records.append(
            {
                "Record ID": f"PROFIT-{day_index:03d}",
                "Date": current_date,
                "Day": current_date.strftime("%A"),
                "Month": current_date.strftime("%B"),
                "Month Number": current_date.month,
                "Profit": rng.randint(PROFIT_MIN, PROFIT_MAX),
                "Currency": "INR",
                "Category": "Sales",
            }
        )
        current_date += datetime.timedelta(days=1)
        day_index += 1

    return records


def validate_records(records: list[dict[str, object]]) -> None:
    """Validate all dataset invariants before writing the Excel workbook."""
    assert len(records) == 365, f"Expected 365 records, got {len(records)}"

    expected_dates = [
        START_DATE + datetime.timedelta(days=offset) for offset in range(365)
    ]
    assert expected_dates[0] == datetime.date(2025, 1, 1)
    assert expected_dates[-1] == datetime.date(2025, 12, 31)

    seen_ids: set[str] = set()
    seen_dates: set[datetime.date] = set()

    for idx, rec in enumerate(records, start=1):
        assert list(rec.keys()) == HEADERS, f"Unexpected columns at row {idx}: {list(rec.keys())}"
        for col_name, value in rec.items():
            assert value is not None and value != "", f"Empty field {col_name} at row {idx}"

        expected_id = f"PROFIT-{idx:03d}"
        record_id = rec["Record ID"]
        assert record_id == expected_id, f"Expected {expected_id}, got {record_id}"
        assert record_id not in seen_ids, f"Duplicate Record ID: {record_id}"
        seen_ids.add(record_id)

        rec_date = rec["Date"]
        expected_date = expected_dates[idx - 1]
        assert rec_date == expected_date, f"Expected date {expected_date}, got {rec_date}"
        assert rec_date not in seen_dates, f"Duplicate date: {rec_date}"
        seen_dates.add(rec_date)

        expected_day = calendar.day_name[rec_date.weekday()]
        assert rec["Day"] == expected_day, f"Wrong weekday for {rec_date}: {rec['Day']}"

        expected_month = calendar.month_name[rec_date.month]
        assert rec["Month"] == expected_month, f"Wrong month for {rec_date}: {rec['Month']}"
        assert rec["Month Number"] == rec_date.month, f"Wrong month number for {rec_date}"

        profit = rec["Profit"]
        assert isinstance(profit, int) and not isinstance(profit, bool), "Profit must be int"
        assert PROFIT_MIN <= profit <= PROFIT_MAX, (
            f"Profit out of range [{PROFIT_MIN}, {PROFIT_MAX}] at row {idx}: {profit}"
        )

        assert rec["Currency"] == "INR", f"Unexpected Currency: {rec['Currency']}"
        assert rec["Category"] == "Sales", f"Unexpected Category: {rec['Category']}"

    profits = [rec["Profit"] for rec in records]
    assert len(set(profits)) > 1, "Profits should vary randomly"
    assert len(seen_ids) == 365
    assert len(seen_dates) == 365


def build_workbook(records: list[dict[str, object]], output_path: Path) -> None:
    """Create, populate, style, and save the Excel workbook."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = SHEET_NAME

    ws.append(HEADERS)
    for rec in records:
        ws.append([rec[col] for col in HEADERS])

    header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    header_fill = PatternFill(fill_type="solid", start_color="1F4E78", end_color="1F4E78")
    header_alignment = Alignment(horizontal="center", vertical="center")

    data_font = Font(name="Calibri", size=11, color="111827")
    thin_border_side = Side(style="thin", color="D0D7DE")
    header_bottom_side = Side(style="thin", color="0F2C47")

    header_border = Border(
        left=thin_border_side,
        right=thin_border_side,
        top=thin_border_side,
        bottom=header_bottom_side,
    )
    data_border = Border(
        left=thin_border_side,
        right=thin_border_side,
        top=thin_border_side,
        bottom=thin_border_side,
    )

    ws.row_dimensions[1].height = 28
    for col_idx in range(1, len(HEADERS) + 1):
        cell = ws.cell(row=1, column=col_idx)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = header_alignment
        cell.border = header_border
        ws.column_dimensions[openpyxl.utils.get_column_letter(col_idx)].width = COLUMN_WIDTHS[col_idx]

    align_center = Alignment(horizontal="center", vertical="center")
    align_right = Alignment(horizontal="right", vertical="center")
    align_left = Alignment(horizontal="left", vertical="center")

    col_alignments = {}
    for col_idx, col_name in enumerate(HEADERS, start=1):
        if col_name in CENTER_ALIGNED_COLS:
            col_alignments[col_idx] = align_center
        elif col_name in RIGHT_ALIGNED_COLS:
            col_alignments[col_idx] = align_right
        else:
            col_alignments[col_idx] = align_left

    max_row = len(records) + 1
    for row_idx in range(2, max_row + 1):
        ws.row_dimensions[row_idx].height = 20
        for col_idx in range(1, len(HEADERS) + 1):
            cell = ws.cell(row=row_idx, column=col_idx)
            cell.font = data_font
            cell.alignment = col_alignments[col_idx]
            cell.border = data_border

            col_name = HEADERS[col_idx - 1]
            if col_name == "Date":
                cell.number_format = "yyyy-mm-dd"
            elif col_name in {"Month Number", "Profit"}:
                cell.number_format = "0"

    ws.freeze_panes = "A2"
    ws.views.sheetView[0].showGridLines = True

    table = Table(displayName=TABLE_NAME, ref=f"A1:H{max_row}")
    table.tableStyleInfo = TableStyleInfo(
        name="TableStyleMedium2",
        showFirstColumn=False,
        showLastColumn=False,
        showRowStripes=True,
        showColumnStripes=False,
    )
    ws.add_table(table)

    output_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(output_path)


def verify_saved_workbook(output_path: Path) -> None:
    """Reopen the saved Excel file with openpyxl and pandas and run all checks."""
    wb = openpyxl.load_workbook(output_path, data_only=False)
    assert wb.sheetnames == [SHEET_NAME], f"Unexpected sheets: {wb.sheetnames}"
    ws = wb[SHEET_NAME]

    assert ws.max_row == 366, f"Expected max_row 366, got {ws.max_row}"
    assert ws.max_column == 8, f"Expected max_column 8, got {ws.max_column}"
    assert len(ws.merged_cells.ranges) == 0, "Merged cells must not exist"
    assert ws.freeze_panes == "A2", f"Expected freeze_panes A2, got {ws.freeze_panes}"

    assert TABLE_NAME in ws.tables, f"Missing Excel table {TABLE_NAME}"
    tbl = ws.tables[TABLE_NAME]
    assert tbl.ref == "A1:H366", f"Unexpected table ref: {tbl.ref}"
    assert tbl.autoFilter is not None and tbl.autoFilter.ref == "A1:H366", (
        f"Expected table AutoFilter on A1:H366, got {tbl.autoFilter}"
    )

    actual_headers = [ws.cell(row=1, column=c).value for c in range(1, 9)]
    assert actual_headers == HEADERS, f"Header mismatch: {actual_headers}"

    for c in range(1, 9):
        h_cell = ws.cell(row=1, column=c)
        assert h_cell.font.bold is True
        assert h_cell.font.color.rgb in {"00FFFFFF", "FFFFFFFF"}
        assert h_cell.fill.fill_type == "solid"
        assert h_cell.fill.start_color.rgb in {"001F4E78", "FF1F4E78"}

    reopened_records: list[dict[str, object]] = []
    for r in range(2, 367):
        date_cell = ws.cell(row=r, column=2)
        profit_cell = ws.cell(row=r, column=6)

        assert date_cell.number_format == "yyyy-mm-dd"
        assert profit_cell.number_format == "0"
        assert profit_cell.alignment.horizontal == "right"

        for col_idx in (1, 3, 5, 7, 8):
            assert ws.cell(row=r, column=col_idx).alignment.horizontal == "center"

        date_val = date_cell.value
        if isinstance(date_val, datetime.datetime):
            date_val = date_val.date()

        reopened_records.append(
            {
                "Record ID": ws.cell(row=r, column=1).value,
                "Date": date_val,
                "Day": ws.cell(row=r, column=3).value,
                "Month": ws.cell(row=r, column=4).value,
                "Month Number": ws.cell(row=r, column=5).value,
                "Profit": profit_cell.value,
                "Currency": ws.cell(row=r, column=7).value,
                "Category": ws.cell(row=r, column=8).value,
            }
        )

    validate_records(reopened_records)

    with zipfile.ZipFile(output_path, "r") as zf:
        table_xml = zf.read("xl/tables/table1.xml")
        root = ET.fromstring(table_xml)
        assert root.attrib["displayName"] == TABLE_NAME
        assert root.attrib["name"] == TABLE_NAME
        assert root.attrib["ref"] == "A1:H366"
        assert root.attrib.get("totalsRowCount") is None
        col_names = [elem.attrib["name"] for elem in root.iter() if elem.tag.endswith("tableColumn")]
        assert col_names == HEADERS, f"XML table columns mismatch: {col_names}"

    df = pd.read_excel(output_path, sheet_name=SHEET_NAME)
    assert list(df.columns) == HEADERS
    assert len(df) == 365
    assert df["Record ID"].is_unique
    assert df["Date"].is_unique
    assert df.isna().sum().sum() == 0
    assert (df["Currency"] == "INR").all()
    assert (df["Category"] == "Sales").all()

    first_7_days = int(df.iloc[:7]["Profit"].sum())
    january_total = int(df.loc[df["Month"] == "January", "Profit"].sum())
    first_10_days = int(df.iloc[:10]["Profit"].sum())
    first_15_days = int(df.iloc[:15]["Profit"].sum())
    full_year_total = int(df["Profit"].sum())
    total_records = int(len(df))
    min_profit = int(df["Profit"].min())
    max_profit = int(df["Profit"].max())
    mean_profit = float(df["Profit"].mean())

    assert total_records == 365
    assert PROFIT_MIN <= min_profit <= max_profit <= PROFIT_MAX
    assert first_7_days == sum(r["Profit"] for r in reopened_records[:7])
    assert january_total == sum(r["Profit"] for r in reopened_records if r["Month"] == "January")
    assert first_10_days == sum(r["Profit"] for r in reopened_records[:10])
    assert first_15_days == sum(r["Profit"] for r in reopened_records[:15])
    assert full_year_total == sum(r["Profit"] for r in reopened_records)
    assert min_profit == min(r["Profit"] for r in reopened_records)
    assert max_profit == max(r["Profit"] for r in reopened_records)

    print("WORKBOOK VERIFICATION PASSED")
    print(f"File: {output_path}")
    print(f"Sheet: {wb.sheetnames[0]} | Table: {TABLE_NAME} ({tbl.ref})")
    print(f"Rows: {ws.max_row} (header + {len(df)} data rows) | Columns: {ws.max_column}")
    print("\nFirst 5 rows:")
    print(df.head(5).to_string(index=False))
    print("\nLast 2 rows:")
    print(df.tail(2).to_string(index=False))
    print("\nSummary Statistics (cross-verified via openpyxl and pandas):")
    print(f"  - Total records: {total_records}")
    print(f"  - Minimum profit: INR {min_profit}")
    print(f"  - Maximum profit: INR {max_profit}")
    print(f"  - Average daily profit: INR {mean_profit:.2f}")
    print(f"  - First 7 days: INR {first_7_days:,}")
    print(f"  - First 10 days: INR {first_10_days:,}")
    print(f"  - First 15 days: INR {first_15_days:,}")
    print(f"  - January total: INR {january_total:,}")
    print(f"  - Full-year total: INR {full_year_total:,}")


def main() -> None:
    records = generate_records()
    validate_records(records)
    build_workbook(records, WORKBOOK_PATH)
    verify_saved_workbook(WORKBOOK_PATH)


if __name__ == "__main__":
    main()
