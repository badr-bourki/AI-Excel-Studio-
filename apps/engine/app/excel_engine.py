"""Validated WorkbookPlan -> real .xlsx bytes (openpyxl).

Layout per sheet: merged title row, coloured header row, data rows, optional
totals row with live SUM formulas. RTL for Arabic, frozen headers, autofilter.
Page setup comes from plan.print_settings when present (paper size,
orientation, fit, margins, repeating headers, page numbers, header
date/title); otherwise the legacy automatic setup applies (A4, orientation
by column count, fit to width, repeating rows, page numbers). An optional
plan.chart becomes a real openpyxl chart fed by the sheet's own cells.
openpyxl writes formulas; Excel/LibreOffice calculates them on open.
"""
import io
import re
from datetime import date

from openpyxl import Workbook
from openpyxl.chart import AreaChart, BarChart, LineChart, PieChart, Reference
from openpyxl.chart.label import DataLabelList
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

from .schemas import WorkbookPlan
from .security import sanitize_cell_text, validate_formula

EMERALD = "0F766E"
EMERALD_DARK = "115E59"
BLUE = "1D4ED8"
LIGHT = "ECFDF5"
GREY_BORDER = "D1D5DB"

TITLE_FONT = Font(name="Calibri", size=15, bold=True, color="FFFFFF")
HEADER_FONT = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
BODY_FONT = Font(name="Calibri", size=11, color="1F2937")
BODY_BOLD_FONT = Font(name="Calibri", size=11, bold=True, color="1F2937")
TOTAL_FONT = Font(name="Calibri", size=11, bold=True, color=EMERALD_DARK)
THIN = Side(style="thin", color=GREY_BORDER)
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
FORMATS = {"number": "#,##0.##", "currency": '#,##0.00" د.م."',
           "percent": "0.0%", "date": "yyyy-mm-dd"}
# margin name -> (left/right, top/bottom) in inches
MARGINS = {"narrow": (0.25, 0.35), "normal": (0.4, 0.6), "wide": (0.8, 1.0)}
CHART_CLASSES = {"bar": BarChart, "line": LineChart,
                 "pie": PieChart, "area": AreaChart}


def _write_cell(cell, value, kind: str) -> None:
    if isinstance(value, str) and value.startswith("="):
        cell.value = validate_formula(value)  # raises on dangerous formulas
    elif isinstance(value, str):
        cell.value = sanitize_cell_text(value)
    else:
        cell.value = value
    if kind in FORMATS:
        cell.number_format = FORMATS[kind]


def _header_footer_text(text: str) -> str:
    """Excel header/footer codes start with &; literal & must be doubled."""
    return sanitize_cell_text(text).replace("&", "&&")


def _apply_page_setup(ws, plan: WorkbookPlan, ncols: int) -> None:
    ps = plan.print_settings
    if ps is None:
        # Legacy automatic setup, unchanged from the first version.
        ws.sheet_properties.pageSetUpPr.fitToPage = True
        ws.page_setup.paperSize = ws.PAPERSIZE_A4
        ws.page_setup.orientation = "landscape" if ncols > 6 else "portrait"
        ws.page_setup.fitToWidth = 1
        ws.page_setup.fitToHeight = 0  # as many pages tall as needed
        ws.page_margins.left = ws.page_margins.right = 0.4
        ws.page_margins.top = ws.page_margins.bottom = 0.6
        ws.print_title_rows = "1:2"
        ws.oddHeader.center.text = _header_footer_text(plan.title)
        ws.oddFooter.center.text = "صفحة &P من &N"
        ws.oddFooter.left.text = date.today().isoformat()
        return

    ws.page_setup.paperSize = {
        "A4": ws.PAPERSIZE_A4,
        "A3": ws.PAPERSIZE_A3,
        "Letter": ws.PAPERSIZE_LETTER,
    }[ps.paper_size]
    ws.page_setup.orientation = ps.orientation
    ws.sheet_properties.pageSetUpPr.fitToPage = \
        ps.fit_to_width or ps.fit_to_height
    ws.page_setup.fitToWidth = 1 if ps.fit_to_width else 0
    ws.page_setup.fitToHeight = 1 if ps.fit_to_height else 0
    side, top_bottom = MARGINS[ps.margin]
    ws.page_margins.left = ws.page_margins.right = side
    ws.page_margins.top = ws.page_margins.bottom = top_bottom
    ws.page_margins.header = ws.page_margins.footer = 0.3
    ws.print_title_rows = "1:2" if ps.repeat_headers else None
    if ps.header_title:
        ws.oddHeader.center.text = _header_footer_text(plan.title)
    if ps.header_date:
        ws.oddHeader.left.text = date.today().isoformat()
    if ps.page_numbers:
        ws.oddFooter.center.text = "صفحة &P من &N"
    if ps.institution_footer.strip():
        ws.oddFooter.right.text = _header_footer_text(
            ps.institution_footer.strip())
    if ps.print_area.strip():
        area = ps.print_area.strip().upper().replace(" ", "")
        if re.fullmatch(r"[A-Z]{1,3}\d+(:[A-Z]{1,3}\d+)?", area):
            ws.print_area = area


def _add_chart(wb: Workbook, plan: WorkbookPlan,
               last_rows: list[int]) -> None:
    spec = plan.chart
    if spec is None:
        return
    sheet = plan.sheets[spec.sheet_index]
    if not sheet.rows:
        return  # nothing to plot; an empty chart would only mislead
    ws = wb[sheet.name]
    chart = CHART_CLASSES[spec.type]()
    if spec.type == "bar":
        chart.type = "col"
    chart.title = spec.title or sheet.columns[spec.value_column].header
    chart.style = 10
    chart.height = 7.5
    chart.width = 14
    first_data, last_data = 3, 2 + len(sheet.rows)
    data = Reference(ws, min_col=spec.value_column + 1,
                     min_row=2, max_row=last_data)  # row 2 = series title
    cats = Reference(ws, min_col=spec.category_column + 1,
                     min_row=first_data, max_row=last_data)
    chart.add_data(data, titles_from_data=True)
    chart.set_categories(cats)
    if spec.type == "pie":
        chart.dataLabels = DataLabelList()
        chart.dataLabels.showPercent = True
    anchor_row = last_rows[spec.sheet_index] + 2
    ws.add_chart(chart, f"A{anchor_row}")


def build_workbook(plan: WorkbookPlan) -> bytes:
    wb = Workbook()
    wb.remove(wb.active)
    wb.properties.title = plan.title
    wb.properties.creator = "AI Excel Studio"
    last_rows: list[int] = []

    for sheet in plan.sheets:
        ws = wb.create_sheet(sheet.name)
        ws.sheet_view.rightToLeft = sheet.rtl
        ncols = len(sheet.columns)
        last_col = get_column_letter(ncols)
        header_color = sheet.header_color or EMERALD

        # Title row
        ws.merge_cells(f"A1:{last_col}1")
        title_cell = ws["A1"]
        title_cell.value = sanitize_cell_text(plan.title)
        title_cell.font = TITLE_FONT
        title_cell.fill = PatternFill("solid", fgColor=EMERALD_DARK)
        title_cell.alignment = Alignment(horizontal="center", vertical="center")
        ws.row_dimensions[1].height = 30

        # Header row
        for idx, column in enumerate(sheet.columns, start=1):
            cell = ws.cell(row=2, column=idx, value=column.header)
            cell.font = HEADER_FONT
            cell.fill = PatternFill("solid", fgColor=header_color)
            cell.alignment = Alignment(horizontal="center", vertical="center",
                                       wrap_text=True)
            cell.border = BORDER
            ws.column_dimensions[get_column_letter(idx)].width = column.width
        ws.row_dimensions[2].height = 24

        # Data rows (computed columns override cell content with formulas)
        first_data = 3
        bold = set(sheet.bold_columns)
        for r_offset, row in enumerate(sheet.rows):
            r = first_data + r_offset
            for c_idx, column in enumerate(sheet.columns):
                cell = ws.cell(row=r, column=c_idx + 1)
                template = sheet.computed_columns.get(str(c_idx))
                if template:
                    cell.value = validate_formula(template.format(row=r))
                    if column.kind in FORMATS:
                        cell.number_format = FORMATS[column.kind]
                else:
                    value = row[c_idx] if c_idx < len(row) else None
                    _write_cell(cell, value, column.kind)
                cell.font = BODY_BOLD_FONT if c_idx in bold else BODY_FONT
                cell.border = BORDER
                cell.alignment = Alignment(
                    vertical="center",
                    horizontal="right" if sheet.rtl and column.kind == "text"
                    else "center" if column.kind != "text" else "left",
                )
                fill = sheet.row_fills[r_offset] \
                    if r_offset < len(sheet.row_fills) else None
                if fill:
                    cell.fill = PatternFill(
                        "solid", fgColor=fill.lstrip("#").upper())
                elif r_offset % 2 == 1:
                    cell.fill = PatternFill("solid", fgColor=LIGHT)
        last_data = first_data + max(len(sheet.rows), 1) - 1

        # Dropdown validation for columns with options
        for c_idx, column in enumerate(sheet.columns):
            if column.options:
                dv = DataValidation(
                    type="list",
                    formula1='"' + ",".join(column.options) + '"',
                    allow_blank=True, showDropDown=False,
                )
                ws.add_data_validation(dv)
                letter = get_column_letter(c_idx + 1)
                dv.add(f"{letter}{first_data}:{letter}{last_data}")

        # Totals row with live formulas
        last_row = last_data
        if sheet.totals_columns:
            r = last_data + 1
            last_row = r
            label = ws.cell(row=r, column=1, value=sheet.totals_label)
            label.font = TOTAL_FONT
            for c_idx in range(ncols):
                cell = ws.cell(row=r, column=c_idx + 1)
                cell.border = BORDER
                cell.fill = PatternFill("solid", fgColor="CCFBF1")
                cell.font = TOTAL_FONT
                if c_idx in sheet.totals_columns and c_idx < ncols:
                    letter = get_column_letter(c_idx + 1)
                    cell.value = validate_formula(
                        f"=SUM({letter}{first_data}:{letter}{last_data})")
                    kind = sheet.columns[c_idx].kind
                    if kind in FORMATS:
                        cell.number_format = FORMATS[kind]
        last_rows.append(last_row)

        if sheet.protected:
            # Ordinary Excel protection without a password: prevents
            # accidental edits, not a security boundary.
            ws.protection.sheet = True
            ws.protection.enable()
            ws.protection.formatCells = False
            ws.protection.insertRows = False
        ws.freeze_panes = "A3"
        ws.auto_filter.ref = f"A2:{last_col}{last_data}"
        _apply_page_setup(ws, plan, ncols)

    _add_chart(wb, plan, last_rows)

    buffer = io.BytesIO()
    wb.save(buffer)
    return buffer.getvalue()
