from __future__ import annotations

import math
import os
import subprocess
from copy import copy
from decimal import Decimal
from typing import List, Optional, Tuple

import openpyxl
from openpyxl.styles import Alignment, Border, Font, Side

from .models import HeaderConfig, TripRow
from .utils import rmb_uppercase, round2

TEMPLATE_PATH = os.path.join(os.path.dirname(os.path.dirname(__file__)), "assets", "template.xlsx")


def _copy_cell_style(src_cell, dst_cell):
    if src_cell.has_style:
        dst_cell.font = copy(src_cell.font)
        dst_cell.fill = copy(src_cell.fill)
        dst_cell.border = copy(src_cell.border)
        dst_cell.alignment = copy(src_cell.alignment)
        dst_cell.number_format = src_cell.number_format


def compute_grand_total(trip_rows: List[TripRow]) -> float:
    total = Decimal("0")
    for r in trip_rows:
        for v in (r.transit_amount, r.taxi_amount, r.bus_amount, r.other_transit_amount, r.hotel_amount, r.meal_amount, r.other_amount):
            if v is not None:
                total += Decimal(str(round2(v)))
    return round2(float(total))


def build_reimbursement_excel(
    trip_rows: List[TripRow],
    header: HeaderConfig,
    attachment_count: int,
    out_xlsx_path: str,
    template_path: str = TEMPLATE_PATH,
    orientation: str = "portrait",
) -> Tuple[float, str]:
    """Generate reimbursement Excel strictly preserving the reference template's formatting,
    dynamic row count, formulas, and automatic Chinese uppercase grand total."""
    os.makedirs(os.path.dirname(out_xlsx_path), exist_ok=True)
    wb = openpyxl.load_workbook(template_path)
    ws = wb.active

    # Locate total row dynamically ("合计大写") so sanitized templates of any row count work cleanly
    tpl_total_row = 30
    for rr in range(6, ws.max_row + 1):
        val_a = str(ws.cell(rr, 1).value or "")
        if "合计" in val_a:
            tpl_total_row = rr
            break

    # Capture prototype styles from template before clearing rows 6..max_row
    data_styles = {}
    total_styles = {}
    footer_rows = []
    for col in range(1, 27):
        c_data = ws.cell(6, col)
        data_styles[col] = (copy(c_data.font), copy(c_data.fill), copy(c_data.border), copy(c_data.alignment), c_data.number_format)
        c_tot = ws.cell(tpl_total_row, col)
        total_styles[col] = (copy(c_tot.font), copy(c_tot.fill), copy(c_tot.border), copy(c_tot.alignment), c_tot.number_format)

    for fr in (tpl_total_row + 1, tpl_total_row + 2, tpl_total_row + 3):
        c0 = ws.cell(fr, 1)
        footer_rows.append((c0.value, copy(c0.font), copy(c0.alignment)))

    # Clear template rows 6..max_row
    if ws.max_row >= 6:
        ws.delete_rows(6, ws.max_row - 5)

    # Fill header lines (Rows 1..3)
    ws["A1"] = header.title
    date_part = header.report_date.strip()
    ws["A2"] = f"部门：         {header.department}               日期：   {date_part:<18}   附件（{attachment_count}）张"
    ws["A3"] = f"姓名：        {header.person_name}              出差事由：{header.reason}"

    # Write trip data rows starting at row 6
    rows_to_write = trip_rows if trip_rows else [TripRow(id="empty")]
    start_row = 6
    for idx, tr in enumerate(rows_to_write):
        r = start_row + idx
        for col in range(1, 27):
            cell = ws.cell(r, col)
            font, fill, border, align, num_fmt = data_styles[col]
            cell.font = copy(font)
            cell.fill = copy(fill)
            cell.border = copy(border)
            cell.alignment = copy(align)
            cell.number_format = num_fmt

        ws.cell(r, 1, tr.dep_month)
        ws.cell(r, 2, tr.dep_day)
        ws.cell(r, 3, tr.dep_time or None)
        ws.cell(r, 4, tr.dep_place or None)
        ws.cell(r, 5, tr.arr_month)
        ws.cell(r, 6, tr.arr_day)
        ws.cell(r, 7, tr.arr_time or None)
        ws.cell(r, 8, tr.arr_place or None)

        ws.cell(r, 9, tr.transit_type or None)
        ws.cell(r, 10, round2(tr.transit_amount) if tr.transit_amount else None)
        ws.cell(r, 11, tr.taxi_label or ("出租车" if tr.taxi_amount else None))
        ws.cell(r, 12, round2(tr.taxi_amount) if tr.taxi_amount else None)
        ws.cell(r, 13, tr.bus_label or None)
        ws.cell(r, 14, round2(tr.bus_amount) if tr.bus_amount else None)
        ws.cell(r, 15, tr.other_transit_label or None)
        ws.cell(r, 16, round2(tr.other_transit_amount) if tr.other_transit_amount else None)

        ws.cell(r, 17, tr.hotel_type or None)
        ws.cell(r, 18, round2(tr.hotel_amount) if tr.hotel_amount else None)
        ws.cell(r, 19, tr.meal_days if tr.meal_amount else None)
        ws.cell(r, 20, round2(tr.meal_amount) if tr.meal_amount else None)
        ws.cell(r, 21, tr.other_item or None)
        ws.cell(r, 22, round2(tr.other_amount) if tr.other_amount else None)
        # Column 23 (W) is blank in template, Column 24 (X) has row sum formula
        ws.cell(r, 24, f"=J{r}+L{r}+N{r}+P{r}+R{r}+T{r}+V{r}")
        ws.cell(r, 25, tr.project_name or None)
        ws.cell(r, 26, tr.remark or None)

        # Auto-fit row height for long remarks so nothing gets cut off when printing
        if tr.remark:
            est_lines = max(1, math.ceil(len(tr.remark) / 18.0))
            if est_lines >= 2:
                ws.row_dimensions[r].height = max(18.0, est_lines * 14.0 + 4.0)

    last_data_row = start_row + len(rows_to_write) - 1
    total_row = last_data_row + 1

    # Write Total Row
    for col in range(1, 27):
        cell = ws.cell(total_row, col)
        font, fill, border, align, num_fmt = total_styles[col]
        cell.font = copy(font)
        cell.fill = copy(fill)
        cell.border = copy(border)
        cell.alignment = copy(align)
        cell.number_format = num_fmt

    grand_total = compute_grand_total(trip_rows)
    grand_total_cn = rmb_uppercase(grand_total)

    # Merge A..I cleanly for "合计大写：人民币 ..."
    ws.merge_cells(start_row=total_row, start_column=1, end_row=total_row, end_column=9)
    cn_cell = ws.cell(total_row, 1, f" 合计大写：人民币 {grand_total_cn}")
    cn_cell.font = Font(name="Arial", size=9, bold=True)
    cn_cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)

    # Ensure crisp thin box borders across A..I on total_row
    thin = Side(style="thin")
    for c_idx in range(1, 10):
        ws.cell(total_row, c_idx).border = Border(
            left=thin if c_idx == 1 else None,
            right=thin if c_idx == 9 else None,
            top=thin,
            bottom=thin,
        )

    for col_idx, col_letter in ((10, "J"), (12, "L"), (14, "N"), (16, "P"), (18, "R"), (20, "T"), (22, "V"), (24, "X")):
        ws.cell(total_row, col_idx, f"=SUM({col_letter}{start_row}:{col_letter}{last_data_row})")
    ws.row_dimensions[total_row].height = 20

    # Write signature footer rows (matching template rows 31..33)
    for offset, (val, font, align) in enumerate(footer_rows, start=1):
        fr = total_row + offset
        if offset == 1:
            val = f"前期借款金额：              报销金额：{grand_total:.2f} 元              差额："
        c = ws.cell(fr, 1, val)
        c.font = copy(font)
        c.alignment = copy(align)

    # Ensure numeric columns have enough width so 2-decimal totals (e.g. 220.15 / 16091.85) never truncate visually
    for col_letter, min_w in (("J", 9.5), ("L", 9.5), ("R", 9.5), ("T", 9.5), ("X", 11.5), ("Z", 36.0)):
        cur_w = ws.column_dimensions[col_letter].width or 8.0
        if cur_w < min_w:
            ws.column_dimensions[col_letter].width = min_w

    # Clean A4 print setup (default portrait; fit all columns onto 1 page wide)
    is_landscape = (orientation or "portrait").lower() == "landscape"
    ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE if is_landscape else ws.ORIENTATION_PORTRAIT
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 1 if len(rows_to_write) <= (30 if is_landscape else 45) else 0
    if is_landscape:
        ws.page_margins.left = 0.35
        ws.page_margins.right = 0.35
        ws.page_margins.top = 0.45
        ws.page_margins.bottom = 0.45
    else:
        ws.page_margins.left = 0.25
        ws.page_margins.right = 0.25
        ws.page_margins.top = 0.35
        ws.page_margins.bottom = 0.35
        ws.page_margins.header = 0.2
        ws.page_margins.footer = 0.2
    ws.print_options.horizontalCentered = True

    wb.save(out_xlsx_path)
    return grand_total, grand_total_cn


def export_excel_to_pdf(xlsx_path: str, pdf_path: str, orientation: str = "portrait") -> Tuple[bool, str]:
    """Export an Excel workbook to PDF via local Microsoft Excel COM automation."""
    abs_xlsx = os.path.abspath(xlsx_path).replace("'", "''")
    abs_pdf = os.path.abspath(pdf_path).replace("'", "''")
    is_landscape = (orientation or "portrait").lower() == "landscape"
    xl_orientation = 2 if is_landscape else 1  # xlLandscape=2, xlPortrait=1
    max_single_page_rows = 38 if is_landscape else 55

    ps_script = f"""
$ErrorActionPreference = 'Stop'
$excel = $null
$wb = $null
try {{
    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = $false
    $excel.DisplayAlerts = $false
    $wb = $excel.Workbooks.Open('{abs_xlsx}')
    foreach ($ws in $wb.Worksheets) {{
        $ws.PageSetup.Orientation = {xl_orientation}
        $ws.PageSetup.PaperSize = 9
        $ws.PageSetup.Zoom = $false
        $ws.PageSetup.FitToPagesWide = 1
        if ($ws.UsedRange.Rows.Count -le {max_single_page_rows}) {{
            $ws.PageSetup.FitToPagesTall = 1
        }} else {{
            $ws.PageSetup.FitToPagesTall = $false
        }}
        $ws.PageSetup.CenterHorizontally = $true
    }}
    $wb.ExportAsFixedFormat(0, '{abs_pdf}')
    Write-Output 'PDF_EXPORT_OK'
}} finally {{
    if ($wb) {{ $wb.Close($false); [void][System.Runtime.Interopservices.Marshal]::ReleaseComObject($wb) }}
    if ($excel) {{ $excel.Quit(); [void][System.Runtime.Interopservices.Marshal]::ReleaseComObject($excel) }}
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
}}
"""
    try:
        proc = subprocess.run(
            ["powershell", "-NoProfile", "-Command", ps_script],
            capture_output=True,
            text=True,
            timeout=45,
        )
        if proc.returncode == 0 and os.path.isfile(pdf_path):
            return True, ""
        return False, (proc.stderr or proc.stdout or "Excel PDF 导出失败").strip()
    except Exception as e:
        return False, str(e)
