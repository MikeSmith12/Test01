"""Build the formatted Excel report."""
import os
import tempfile
from pathlib import Path

import pandas as pd
from openpyxl import Workbook
from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE
from openpyxl.chart import BarChart, Reference
from openpyxl.chart.shapes import GraphicalProperties
from openpyxl.drawing.line import LineProperties
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

HEAD_FILL = PatternFill("solid", start_color="1F4E5F")
TOTAL_FILL = PatternFill("solid", start_color="E3EEF1")
BAD_FILL = PatternFill("solid", start_color="FBE1DE")
MONEY, DATE = "#,##0.00;[Red]-#,##0.00", "yyyy-mm-dd"
NO_DATE = "No date"


def pivot(frame, cfg):
    """Rows by month with totals. Undated rows get their own column so the grand
    total always equals the master data."""
    if frame.empty:
        return pd.DataFrame()
    work = pd.DataFrame({
        "row": frame[cfg.summary_rows].astype(str),
        "month": frame[cfg.summary_date].map(
            lambda d: NO_DATE if d is None else d.strftime("%Y-%m")),
        "value": frame[cfg.summary_value].astype(float)})
    table = work.pivot_table(index="row", columns="month", values="value",
                             aggfunc="sum", fill_value=0.0)
    table = table[sorted(table.columns, key=lambda m: (m == NO_DATE, m))]
    table["Total"] = table.sum(axis=1)
    table = table.sort_values("Total", ascending=False, kind="stable")
    table.loc["Grand Total"] = table.sum()
    return table.round(2)


def put(sheet, row, col, value, number_format=None):
    if isinstance(value, str):
        value = ILLEGAL_CHARACTERS_RE.sub("", value)[:32767]
    elif value is not None and not hasattr(value, "strftime") and pd.isna(value):
        value = None
    cell = sheet.cell(row, col, value)
    if isinstance(value, str):
        cell.data_type = "s"  # text starting with "=" must never run as a formula
    if number_format:
        cell.number_format = number_format
    return cell


def header(sheet, row, labels):
    for col, label in enumerate(labels, 1):
        cell = put(sheet, row, col, label)
        cell.font, cell.fill = Font(bold=True, color="FFFFFF"), HEAD_FILL
        cell.alignment = Alignment(vertical="center", wrap_text=True)


def fit(sheet, first_row, limit=60):
    for column in sheet.iter_cols(min_row=first_row):
        longest = max((len(f"{c.value:,.2f}" if isinstance(c.value, float) else str(c.value))
                       for c in column if c.value is not None), default=0)
        sheet.column_dimensions[get_column_letter(column[0].column)].width = \
            min(max(longest + 4, 11), limit)


def finish_table(sheet, columns, last_row):
    sheet.freeze_panes = "A2"
    sheet.auto_filter.ref = f"A1:{get_column_letter(columns)}{max(last_row, 1)}"
    sheet.sheet_view.showGridLines = False
    fit(sheet, 1)


def summary_sheet(sheet, frame, cfg, failed):
    table = pivot(frame, cfg)
    sheet.sheet_view.showGridLines = False
    put(sheet, 1, 1, f"{cfg.summary_value} by {cfg.summary_rows} and month").font = \
        Font(bold=True, size=16)
    top = 3
    if failed:
        cell = put(sheet, 2, 1, "INCOMPLETE: could not read " + ", ".join(failed))
        cell.font, cell.fill = Font(bold=True, color="A32A22"), BAD_FILL
    if table.empty:
        put(sheet, top, 1, "No usable rows. See Needs Review.")
        return
    header(sheet, top, [cfg.summary_rows, *table.columns])
    for c in range(2, len(table.columns) + 2):
        sheet.cell(top, c).alignment = Alignment(horizontal="right")
    for r, (name, values) in enumerate(table.iterrows(), top + 1):
        put(sheet, r, 1, name)
        for c, value in enumerate(values, 2):
            put(sheet, r, c, float(value), MONEY)
        if r == top + len(table):
            for c in range(1, len(table.columns) + 2):
                sheet.cell(r, c).font, sheet.cell(r, c).fill = Font(bold=True), TOTAL_FILL
    last, total_col = top + len(table), len(table.columns) + 1
    fit(sheet, top)
    sheet.freeze_panes = sheet.cell(top + 1, 2)

    chart = BarChart()
    chart.type, chart.style = "bar", 10
    chart.title = f"Total {cfg.summary_value} by {cfg.summary_rows}"
    chart.add_data(Reference(sheet, min_col=total_col, min_row=top + 1, max_row=last - 1))
    chart.set_categories(Reference(sheet, min_col=1, min_row=top + 1, max_row=last - 1))
    chart.title.overlay = False
    chart.legend = None
    chart.roundedCorners = False
    chart.y_axis.majorGridlines.spPr = GraphicalProperties(
        ln=LineProperties(solidFill="DDDDDD"))
    chart.series[0].graphicalProperties.solidFill = "2E7D8C"
    chart.x_axis.scaling.orientation = "maxMin"  # largest at the top
    chart.x_axis.delete = chart.y_axis.delete = False
    chart.y_axis.crosses = "max"
    chart.y_axis.number_format = "#,##0"
    chart.gapWidth = 60
    chart.width, chart.height = 20, max(7, 1.2 * len(table) + 3)
    sheet.add_chart(chart, f"A{last + 3}")


def master_sheet(sheet, frame, cfg):
    formats = {c.name: {"money": MONEY, "date": DATE}.get(c.type) for c in cfg.columns}
    header(sheet, 1, frame.columns)
    for r, values in enumerate(frame.itertuples(index=False), 2):
        for c, (name, value) in enumerate(zip(frame.columns, values), 1):
            put(sheet, r, c, value, formats.get(name))
    finish_table(sheet, len(frame.columns), len(frame) + 1)


def review_sheet(sheet, problems):
    labels = ["File", "Row", "What happened", "Original values"]
    header(sheet, 1, labels)
    for r, problem in enumerate(problems, 2):
        for c, value in enumerate(problem, 1):
            put(sheet, r, c, value)
        if "left out" in problem[2].lower():
            for c in range(1, 5):
                sheet.cell(r, c).fill = BAD_FILL
    finish_table(sheet, len(labels), len(problems) + 1)


def info_sheet(sheet, facts):
    header(sheet, 1, ["Check", "Result"])
    for r, (label, value) in enumerate(facts, 2):
        put(sheet, r, 1, label)
        put(sheet, r, 2, value, MONEY if isinstance(value, float) else None).alignment = \
            Alignment(horizontal="left")
    sheet.sheet_view.showGridLines = False
    fit(sheet, 1)


def write(path, cfg, frame, problems, facts, failed):
    book = Workbook()
    book.active.title = "Summary"  # named first: the chart refers to it by name
    summary_sheet(book.active, frame, cfg, failed)
    master_sheet(book.create_sheet("Master Data"), frame, cfg)
    review_sheet(book.create_sheet("Needs Review"), problems)
    info_sheet(book.create_sheet("Run Info"), facts)
    for sheet in book:
        sheet.page_setup.orientation, sheet.page_setup.fitToHeight = "landscape", 0
        sheet.sheet_properties.pageSetUpPr.fitToPage = True
    # Save beside the target then swap, so a crash never leaves half a report.
    path = Path(path)
    path.parent.mkdir(parents=True, exist_ok=True)
    handle, temp = tempfile.mkstemp(suffix=".tmp", dir=path.parent)
    os.close(handle)
    try:
        book.save(temp)
        os.replace(temp, path)
    finally:
        Path(temp).unlink(missing_ok=True)
