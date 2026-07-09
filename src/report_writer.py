from __future__ import annotations

import logging
from pathlib import Path

import pandas as pd
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.table import Table, TableStyleInfo


SHEET_ORDER = [
    "raw_data",
    "monthly_summary",
    "property_summary",
    "staff_summary",
    "category_summary",
    "error_log",
]

AMOUNT_COLUMNS = {"売上金額", "入金金額", "経費", "粗利益", "入金差額"}
PERCENT_COLUMNS = {"入金率", "粗利益率"}
DATE_COLUMNS = {"日付"}


def _safe_sheet_name(name: str) -> str:
    return name[:31]


def _format_worksheet(ws, freeze_panes: str = "A2") -> None:
    ws.freeze_panes = freeze_panes
    ws.sheet_view.showGridLines = False

    header_fill = PatternFill("solid", fgColor="1F4E78")
    header_font = Font(color="FFFFFF", bold=True)
    for cell in ws[1]:
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center")

    max_row = ws.max_row
    max_col = ws.max_column
    if max_row >= 2 and max_col >= 1:
        table_ref = f"A1:{get_column_letter(max_col)}{max_row}"
        table_name = f"tbl_{ws.title.replace('-', '_')[:20]}"
        tab = Table(displayName=table_name, ref=table_ref)
        tab.tableStyleInfo = TableStyleInfo(name="TableStyleMedium2", showRowStripes=True, showColumnStripes=False)
        ws.add_table(tab)
        ws.auto_filter.ref = table_ref

    for col_idx in range(1, max_col + 1):
        col_letter = get_column_letter(col_idx)
        header = ws.cell(row=1, column=col_idx).value
        max_length = len(str(header or ""))
        for row_idx in range(2, min(max_row, 300) + 1):
            value = ws.cell(row=row_idx, column=col_idx).value
            max_length = max(max_length, len(str(value or "")))
        ws.column_dimensions[col_letter].width = min(max(max_length + 2, 12), 34)

        if header in AMOUNT_COLUMNS:
            for cell in ws[col_letter][1:]:
                cell.number_format = '#,##0;[Red]-#,##0;"-"'
        elif header in PERCENT_COLUMNS:
            for cell in ws[col_letter][1:]:
                cell.number_format = "0.0%"
        elif header in DATE_COLUMNS:
            for cell in ws[col_letter][1:]:
                cell.number_format = "yyyy-mm-dd"


def _add_monthly_chart(ws) -> None:
    if ws.max_row < 2:
        return

    headers = [ws.cell(1, col).value for col in range(1, ws.max_column + 1)]
    try:
        month_col = headers.index("年月") + 1
        sales_col = headers.index("売上金額") + 1
        profit_col = headers.index("粗利益") + 1
    except ValueError:
        return

    chart = BarChart()
    chart.type = "col"
    chart.style = 10
    chart.title = "月別 売上・粗利益"
    chart.y_axis.title = "金額"
    chart.x_axis.title = "年月"
    data = Reference(ws, min_col=sales_col, max_col=profit_col, min_row=1, max_row=ws.max_row)
    cats = Reference(ws, min_col=month_col, min_row=2, max_row=ws.max_row)
    chart.add_data(data, titles_from_data=True)
    chart.set_categories(cats)
    chart.height = 8
    chart.width = 18
    ws.add_chart(chart, "J2")


def _add_staff_chart(ws) -> None:
    if ws.max_row < 2:
        return
    headers = [ws.cell(1, col).value for col in range(1, ws.max_column + 1)]
    try:
        staff_col = headers.index("担当者") + 1
        profit_col = headers.index("粗利益") + 1
    except ValueError:
        return

    max_data_row = min(ws.max_row, 8)
    chart = BarChart()
    chart.type = "bar"
    chart.style = 11
    chart.title = "担当者別 粗利益（上位）"
    chart.y_axis.title = "担当者"
    chart.x_axis.title = "粗利益"
    data = Reference(ws, min_col=profit_col, min_row=1, max_row=max_data_row)
    cats = Reference(ws, min_col=staff_col, min_row=2, max_row=max_data_row)
    chart.add_data(data, titles_from_data=True)
    chart.set_categories(cats)
    chart.height = 8
    chart.width = 18
    ws.add_chart(chart, "J2")


def write_report(
    *,
    output_path: Path,
    raw_data: pd.DataFrame,
    summaries: dict[str, pd.DataFrame],
    error_log: pd.DataFrame,
    logger: logging.Logger,
) -> Path:
    """Write formatted multi-sheet Excel report."""
    output_path.parent.mkdir(parents=True, exist_ok=True)
    logger.info("Writing report: %s", output_path)

    sheets: dict[str, pd.DataFrame] = {
        "raw_data": raw_data,
        **summaries,
        "error_log": error_log,
    }

    with pd.ExcelWriter(output_path, engine="openpyxl", datetime_format="yyyy-mm-dd") as writer:
        for sheet_name in SHEET_ORDER:
            df = sheets.get(sheet_name, pd.DataFrame())
            df.to_excel(writer, sheet_name=_safe_sheet_name(sheet_name), index=False)

        wb = writer.book
        for sheet_name in SHEET_ORDER:
            ws = wb[_safe_sheet_name(sheet_name)]
            _format_worksheet(ws)
            if sheet_name == "monthly_summary":
                _add_monthly_chart(ws)
            elif sheet_name == "staff_summary":
                _add_staff_chart(ws)

        wb.properties.title = "Excel Report Automation"
        wb.properties.subject = "Back-office summary report"
        wb.properties.creator = "excel-report-automation"

    logger.info("Report written successfully: %s", output_path)
    return output_path
