#!/usr/bin/env python3
"""Generate a formatted multi-sheet financial KPI workbook.

The workbook contains three sheets:
  - Dashboard: headline KPIs driven by Excel formulas
  - Transactions: sample ledger rows
  - Monthly Summary: SUMIFS / margin formulas by month

Usage:
  python3 generate_kpi_report.py
  python3 generate_kpi_report.py --output reports/kpi_report.xlsx
"""

from __future__ import annotations

import argparse
from datetime import date
from pathlib import Path

from openpyxl import Workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Border, Font, NamedStyle, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation


NAVY = "121820"
FOREST = "1D6A58"
GOLD = "C45C26"
CREAM = "F6F1E8"
WHITE = "FFFFFF"
MUTED = "5D6270"
LINE = "E3D9CB"
RED = "9B2C2C"

THIN = Border(
    left=Side(style="thin", color=LINE),
    right=Side(style="thin", color=LINE),
    top=Side(style="thin", color=LINE),
    bottom=Side(style="thin", color=LINE),
)

SAMPLE_TRANSACTIONS = [
    (date(2026, 1, 8), "Marketplace payout", "Sales", "Revenue", 18400),
    (date(2026, 1, 12), "Retainer client", "Services", "Revenue", 9200),
    (date(2026, 1, 15), "Meta ads", "Ads", "Expense", 3100),
    (date(2026, 1, 28), "Contractor payroll", "Payroll", "Expense", 6400),
    (date(2026, 2, 6), "Marketplace payout", "Sales", "Revenue", 20150),
    (date(2026, 2, 11), "Landing page project", "Services", "Revenue", 7800),
    (date(2026, 2, 18), "SaaS tools", "Software", "Expense", 890),
    (date(2026, 2, 25), "Fulfillment", "Operations", "Expense", 2450),
    (date(2026, 3, 4), "Marketplace payout", "Sales", "Revenue", 22600),
    (date(2026, 3, 9), "Dashboard project", "Services", "Revenue", 11000),
    (date(2026, 3, 14), "Google ads", "Ads", "Expense", 3600),
    (date(2026, 3, 27), "Contractor payroll", "Payroll", "Expense", 6400),
    (date(2026, 4, 7), "Marketplace payout", "Sales", "Revenue", 19880),
    (date(2026, 4, 16), "Localization batch", "Services", "Revenue", 5400),
    (date(2026, 4, 21), "Office and ops", "Operations", "Expense", 1720),
    (date(2026, 5, 5), "Marketplace payout", "Sales", "Revenue", 24100),
    (date(2026, 5, 13), "Video editing pack", "Services", "Revenue", 4300),
    (date(2026, 5, 19), "Meta ads", "Ads", "Expense", 3900),
    (date(2026, 6, 3), "Marketplace payout", "Sales", "Revenue", 25540),
    (date(2026, 6, 10), "Retainer client", "Services", "Revenue", 9200),
    (date(2026, 6, 18), "SaaS tools", "Software", "Expense", 940),
    (date(2026, 6, 26), "Contractor payroll", "Payroll", "Expense", 6800),
]


def fill(hex_color: str) -> PatternFill:
    return PatternFill("solid", fgColor=hex_color)


def font(bold: bool = False, color: str = NAVY, size: int = 11, name: str = "Calibri") -> Font:
    return Font(name=name, bold=bold, color=color, size=size)


def apply_header_bar(ws, last_col: str, title: str, subtitle: str) -> None:
    ws.merge_cells(f"A1:{last_col}1")
    ws.merge_cells(f"A2:{last_col}2")
    ws["A1"] = title
    ws["A2"] = subtitle
    ws["A1"].font = font(bold=True, color=WHITE, size=20)
    ws["A2"].font = font(color=CREAM, size=11)
    ws["A1"].fill = fill(NAVY)
    ws["A2"].fill = fill(NAVY)
    ws["A1"].alignment = Alignment(vertical="center")
    ws["A2"].alignment = Alignment(vertical="center")
    ws.row_dimensions[1].height = 28
    ws.row_dimensions[2].height = 20
    for col in range(1, ws[last_col + "1"].column + 1):
        ws.cell(1, col).fill = fill(NAVY)
        ws.cell(2, col).fill = fill(NAVY)


def style_table_header(ws, row: int, columns: int) -> None:
    for col in range(1, columns + 1):
        cell = ws.cell(row, col)
        cell.font = font(bold=True, color=WHITE)
        cell.fill = fill(FOREST)
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = THIN
    ws.row_dimensions[row].height = 22
    ws.freeze_panes = f"A{row + 1}"


def set_widths(ws, widths: dict[str, float]) -> None:
    for col, width in widths.items():
        ws.column_dimensions[col].width = width


def build_transactions(ws) -> int:
    apply_header_bar(
        ws,
        "F",
        "Transactions",
        "Sample 2026 ledger. Amounts are stored in BRL. Type must be Revenue or Expense.",
    )
    headers = ["Date", "Month", "Description", "Category", "Type", "Amount (BRL)"]
    for col, header in enumerate(headers, start=1):
        ws.cell(4, col, header)
    style_table_header(ws, 4, 6)

    for index, (when, description, category, kind, amount) in enumerate(SAMPLE_TRANSACTIONS, start=5):
        ws.cell(index, 1, when).number_format = "YYYY-MM-DD"
        ws.cell(index, 2, f'=TEXT(A{index},"MMM")')
        ws.cell(index, 3, description)
        ws.cell(index, 4, category)
        ws.cell(index, 5, kind)
        ws.cell(index, 6, amount).number_format = '"R$"#,##0.00'
        for col in range(1, 7):
            cell = ws.cell(index, col)
            cell.border = THIN
            cell.font = font()
            if index % 2 == 0:
                cell.fill = fill(CREAM)
        ws.cell(index, 6).alignment = Alignment(horizontal="right")

    last_row = 4 + len(SAMPLE_TRANSACTIONS)
    ws.auto_filter.ref = f"A4:F{last_row}"
    ws.freeze_panes = "A5"

    type_validation = DataValidation(type="list", formula1='"Revenue,Expense"', allow_blank=False)
    type_validation.error = "Choose Revenue or Expense"
    type_validation.errorTitle = "Invalid type"
    ws.add_data_validation(type_validation)
    type_validation.add(f"E5:E{last_row + 50}")

    ws.conditional_formatting.add(
        f"E5:E{last_row}",
        FormulaRule(formula=['$E5="Revenue"'], fill=fill("E5F3EE"), font=font(bold=True, color=FOREST)),
    )
    ws.conditional_formatting.add(
        f"E5:E{last_row}",
        FormulaRule(formula=['$E5="Expense"'], fill=fill("F8E8E6"), font=font(bold=True, color=RED)),
    )

    set_widths(ws, {"A": 14, "B": 12, "C": 28, "D": 16, "E": 14, "F": 18})
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 1
    ws.sheet_properties.tabColor = FOREST
    ws.oddHeader.left.text = "Natan Peres de Oliveira · KPI workbook"
    return last_row


def build_monthly_summary(ws, last_tx_row: int) -> None:
    apply_header_bar(
        ws,
        "F",
        "Monthly Summary",
        "Every total is an Excel formula. Edit Transactions and this sheet recalculates.",
    )
    headers = ["Month", "Month #", "Revenue", "Expenses", "Net Profit", "Margin"]
    for col, header in enumerate(headers, start=1):
        ws.cell(4, col, header)
    style_table_header(ws, 4, 6)

    months = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"]
    tx = "Transactions"
    for offset, month_name in enumerate(months):
        row = 5 + offset
        month_number = offset + 1
        ws.cell(row, 1, month_name)
        ws.cell(row, 2, month_number)
        ws.cell(
            row,
            3,
            f'=SUMIFS({tx}!$F$5:$F${last_tx_row},{tx}!$E$5:$E${last_tx_row},"Revenue",'
            f'{tx}!$A$5:$A${last_tx_row},">="&DATE(2026,B{row},1),'
            f'{tx}!$A$5:$A${last_tx_row},"<"&DATE(2026,B{row}+1,1))',
        )
        ws.cell(
            row,
            4,
            f'=SUMIFS({tx}!$F$5:$F${last_tx_row},{tx}!$E$5:$E${last_tx_row},"Expense",'
            f'{tx}!$A$5:$A${last_tx_row},">="&DATE(2026,B{row},1),'
            f'{tx}!$A$5:$A${last_tx_row},"<"&DATE(2026,B{row}+1,1))',
        )
        ws.cell(row, 5, f"=C{row}-D{row}")
        ws.cell(row, 6, f'=IF(C{row}=0,0,E{row}/C{row})')
        for col in range(1, 7):
            cell = ws.cell(row, col)
            cell.border = THIN
            cell.font = font()
            if offset % 2 == 1:
                cell.fill = fill(CREAM)
        for col in (3, 4, 5):
            ws.cell(row, col).number_format = '"R$"#,##0.00'
        ws.cell(row, 6).number_format = "0.0%"

    total_row = 17
    ws.cell(total_row, 1, "Total").font = font(bold=True, color=WHITE)
    ws.cell(total_row, 2, "")
    ws.cell(total_row, 3, "=SUM(C5:C16)")
    ws.cell(total_row, 4, "=SUM(D5:D16)")
    ws.cell(total_row, 5, "=C17-D17")
    ws.cell(total_row, 6, "=IF(C17=0,0,E17/C17)")
    for col in range(1, 7):
        cell = ws.cell(total_row, col)
        cell.fill = fill(NAVY)
        cell.font = font(bold=True, color=WHITE)
        cell.border = THIN
    for col in (3, 4, 5):
        ws.cell(total_row, col).number_format = '"R$"#,##0.00'
        ws.cell(total_row, col).font = font(bold=True, color=WHITE)
    ws.cell(total_row, 6).number_format = "0.0%"
    ws.cell(total_row, 6).font = font(bold=True, color=WHITE)

    ws.cell(19, 1, "Average monthly revenue")
    ws.cell(19, 3, "=AVERAGE(C5:C16)")
    ws.cell(20, 1, "Average monthly expenses")
    ws.cell(20, 3, "=AVERAGE(D5:D16)")
    ws.cell(19, 3).number_format = '"R$"#,##0.00'
    ws.cell(20, 3).number_format = '"R$"#,##0.00'
    ws.cell(19, 1).font = font(bold=True, color=MUTED)
    ws.cell(20, 1).font = font(bold=True, color=MUTED)

    chart = BarChart()
    chart.type = "col"
    chart.grouping = "clustered"
    chart.title = "Revenue vs expenses by month"
    chart.y_axis.title = "BRL"
    chart.x_axis.title = None
    data = Reference(ws, min_col=3, max_col=4, min_row=4, max_row=16)
    cats = Reference(ws, min_col=1, min_row=5, max_row=16)
    chart.add_data(data, titles_from_data=True)
    chart.set_categories(cats)
    chart.shape = 4
    chart.style = 10
    chart.y_axis.numFmt = '"R$"#,##0'
    chart.legend.position = "b"
    chart.width = 18
    chart.height = 8
    ws.add_chart(chart, "A22")

    set_widths(ws, {"A": 26, "B": 12, "C": 18, "D": 18, "E": 18, "F": 12})
    ws.freeze_panes = "A5"
    ws.sheet_properties.tabColor = GOLD
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 1


def kpi_box(ws, cell: str, label: str, formula: str, number_format: str, accent: str) -> None:
    label_cell = ws[cell]
    value_cell = ws.cell(label_cell.row + 1, label_cell.column)
    label_cell.value = label
    value_cell.value = formula
    label_cell.font = font(bold=True, color=WHITE, size=10)
    value_cell.font = font(bold=True, color=NAVY, size=18)
    label_cell.fill = fill(accent)
    value_cell.fill = fill(CREAM)
    label_cell.alignment = Alignment(horizontal="center")
    value_cell.alignment = Alignment(horizontal="center")
    value_cell.number_format = number_format
    label_cell.border = THIN
    value_cell.border = THIN
    ws.merge_cells(start_row=label_cell.row, start_column=label_cell.column, end_row=label_cell.row, end_column=label_cell.column + 1)
    ws.merge_cells(start_row=value_cell.row, start_column=value_cell.column, end_row=value_cell.row, end_column=value_cell.column + 1)
    ws.cell(label_cell.row, label_cell.column + 1).fill = fill(accent)
    ws.cell(label_cell.row, label_cell.column + 1).border = THIN
    ws.cell(value_cell.row, value_cell.column + 1).fill = fill(CREAM)
    ws.cell(value_cell.row, value_cell.column + 1).border = THIN
    ws.row_dimensions[value_cell.row].height = 28


def build_dashboard(ws, last_tx_row: int) -> None:
    apply_header_bar(
        ws,
        "H",
        "Financial KPI Dashboard",
        "Headline metrics pull from Monthly Summary. Change a transaction and these cards update.",
    )

    kpi_box(ws, "A4", "REVENUE", "='Monthly Summary'!C17", '"R$"#,##0.00', FOREST)
    kpi_box(ws, "C4", "EXPENSES", "='Monthly Summary'!D17", '"R$"#,##0.00', GOLD)
    kpi_box(ws, "E4", "NET PROFIT", "='Monthly Summary'!E17", '"R$"#,##0.00', NAVY)
    kpi_box(ws, "G4", "MARGIN", "='Monthly Summary'!F17", "0.0%", "3B6EA5")

    ws["A8"] = "How to read this workbook"
    ws["A8"].font = font(bold=True, size=14)
    notes = [
        "1. Transactions holds the ledger. Add rows below the sample data and keep Type as Revenue or Expense.",
        "2. Monthly Summary uses SUMIFS to total each month, then calculates Net Profit and Margin.",
        "3. Dashboard cards reference the Total row on Monthly Summary, so the workbook stays formula-driven.",
        "4. Average monthly revenue and expenses use AVERAGE, which ignores the visual layout and reads the monthly values.",
        "5. Amounts are stored in BRL. Duplicate the file and replace the sample rows with a live export when you reuse it.",
    ]
    for index, note in enumerate(notes, start=9):
        ws.merge_cells(start_row=index, start_column=1, end_row=index, end_column=8)
        ws.cell(index, 1, note).font = font(color=MUTED)

    ws["A15"] = "Category snapshot"
    ws["A15"].font = font(bold=True, size=14)
    headers = ["Category", "Revenue", "Expenses", "Net"]
    for col, header in enumerate(headers, start=1):
        cell = ws.cell(16, col, header)
        cell.font = font(bold=True, color=WHITE)
        cell.fill = fill(FOREST)
        cell.border = THIN

    categories = ["Sales", "Services", "Ads", "Payroll", "Software", "Operations"]
    for offset, category in enumerate(categories):
        row = 17 + offset
        ws.cell(row, 1, category)
        ws.cell(
            row,
            2,
            f'=SUMIFS(Transactions!$F$5:$F${last_tx_row},Transactions!$D$5:$D${last_tx_row},A{row},Transactions!$E$5:$E${last_tx_row},"Revenue")',
        )
        ws.cell(
            row,
            3,
            f'=SUMIFS(Transactions!$F$5:$F${last_tx_row},Transactions!$D$5:$D${last_tx_row},A{row},Transactions!$E$5:$E${last_tx_row},"Expense")',
        )
        ws.cell(row, 4, f"=B{row}-C{row}")
        for col in range(1, 5):
            ws.cell(row, col).border = THIN
            ws.cell(row, col).font = font()
        for col in (2, 3, 4):
            ws.cell(row, col).number_format = '"R$"#,##0.00'

    ws["A24"] = "Prepared for portfolio demonstration · Natan Peres de Oliveira"
    ws["A24"].font = font(color=MUTED, size=10)
    set_widths(ws, {"A": 22, "B": 16, "C": 16, "D": 16, "E": 16, "F": 16, "G": 16, "H": 16})
    ws.freeze_panes = "A4"
    ws.sheet_properties.tabColor = NAVY
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 1
    ws.print_title_rows = "1:2"
    ws.sheet_view.showGridLines = False
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.sheet_properties.pageSetUpPr.fitToPage = True


def generate(output_path: Path) -> Path:
    wb = Workbook()
    dashboard = wb.active
    dashboard.title = "Dashboard"
    transactions = wb.create_sheet("Transactions")
    monthly = wb.create_sheet("Monthly Summary")

    last_tx_row = build_transactions(transactions)
    build_monthly_summary(monthly, last_tx_row)
    build_dashboard(dashboard, last_tx_row)

    # Keep a named style available for anyone extending the workbook.
    if "kpi_currency" not in wb.named_styles:
        currency_style = NamedStyle(name="kpi_currency")
        currency_style.number_format = '"R$"#,##0.00'
        wb.add_named_style(currency_style)

    output_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(output_path)
    return output_path


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="Generate a formatted financial KPI Excel workbook.")
    parser.add_argument(
        "--output",
        "-o",
        default=str(Path(__file__).with_name("kpi_report.xlsx")),
        help="Destination .xlsx path (default: kpi_report.xlsx next to this script)",
    )
    return parser.parse_args()


def main() -> None:
    args = parse_args()
    path = generate(Path(args.output).expanduser().resolve())
    print(f"Wrote {path}")


if __name__ == "__main__":
    main()
