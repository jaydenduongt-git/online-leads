"""Query converted Online Leads sales and export a canonical PMK_THEME Excel workbook."""

from __future__ import annotations

import argparse
from datetime import datetime
from email.mime.application import MIMEApplication
from email.mime.image import MIMEImage
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText
import html
import math
import os
from pathlib import Path
import smtplib
from typing import Any

from openpyxl import Workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.drawing.image import Image as XLImage
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
import pandas as pd
import psycopg2
from psycopg2 import sql

from src.config import (
    REPO_ROOT,
    ReportDbContext,
    connect_report_db_with_fallback,
    load_env,
    setup_logger,
)

SQL_REPORT_PATH = REPO_ROOT / "sql" / "reports" / "online_leads_converted_sales.sql"
LOGO_PATH = REPO_ROOT / "assets" / "pmk_logo.png"

# Canonical PMK_THEME Editorial Palette
HEADER_FILL = PatternFill("solid", fgColor="1B4332")
GOLD_FILL = PatternFill("solid", fgColor="D4A338")
WHITE_FILL = PatternFill("solid", fgColor="FFFFFF")
ZEBRA_FILL = PatternFill("solid", fgColor="F5F8F6")
TOTAL_FILL = PatternFill("solid", fgColor="FFFFFF")

TITLE_FONT = Font(name="Arial", size=14, bold=True, color="1B4332")
SUBTITLE_FONT = Font(name="Arial", size=9, italic=True, color="4A5550")
HERO_FONT = Font(name="Arial", size=15, bold=True, color="FFFFFF")
HERO_SUB_FONT = Font(name="Arial", size=9, italic=True, color="FFFFFF")
KPI_LABEL_FONT = Font(name="Arial", size=8, bold=True, color="4A5550")
KPI_VAL_FONT = Font(name="Arial", size=18, bold=True, color="1B4332")
HEADER_FONT = Font(name="Arial", size=10, bold=True, color="FFFFFF")
BODY_FONT = Font(name="Arial", size=10, color="000000")
BOLD_FONT = Font(name="Arial", size=10, bold=True, color="000000")
ROLLUP_FONT = Font(name="Arial", size=10, bold=True, color="1B4332")

H_LIGHT = Side(border_style="thin", color="D1DFD8")
V_DOTTED = Side(border_style="dotted", color="D1DFD8")
MED_GREEN = Side(border_style="medium", color="1B4332")
THIN_GREEN = Side(border_style="thin", color="1B4332")
DOUBLE_GREEN = Side(border_style="double", color="1B4332")
GOLD_MED = Side(border_style="medium", color="D4A338")
GOLD_THIN = Side(border_style="thin", color="D4A338")

HEADER_BORDER = Border(top=MED_GREEN, bottom=GOLD_MED, left=V_DOTTED, right=V_DOTTED)
DATA_BORDER = Border(bottom=H_LIGHT, left=V_DOTTED, right=V_DOTTED)
ROLLUP_BORDER = Border(top=THIN_GREEN, bottom=H_LIGHT, left=V_DOTTED, right=V_DOTTED)
TOTAL_BORDER = Border(top=THIN_GREEN, bottom=DOUBLE_GREEN, left=V_DOTTED, right=V_DOTTED)

CURRENCY_FMT = '#,##0;(#,##0);"-"'
INT_FMT = '#,##0;(#,##0);"-"'


def build_report_query(mv_schema: str = "preProd", leads_schema: str = "staging", sql_path: Path = SQL_REPORT_PATH) -> sql.SQL:
    """Load the exact SQL report query from sql_path."""
    _ = (mv_schema, leads_schema)
    return sql.SQL(sql_path.read_text(encoding="utf-8"))


def _attach_logo(ws, *, size_px: int = 76) -> None:
    """Attach the 76x76 px PMK logo in top-left A1 if the asset file exists."""
    if not LOGO_PATH.is_file():
        return
    img = XLImage(str(LOGO_PATH))
    img.width = size_px
    img.height = size_px
    ws.add_image(img, "A1")


def _add_masthead(ws, title: str, env_line: str, sync_line: str) -> int:
    """Add canonical PMK_THEME masthead with environment & sync provenance; return header row."""
    ws.views.sheetView[0].showGridLines = False
    ws.row_dimensions[1].height = 30
    ws.row_dimensions[2].height = 18
    ws.row_dimensions[3].height = 18
    ws.row_dimensions[4].height = 10
    ws.column_dimensions["A"].width = max(ws.column_dimensions["A"].width or 0, 14)

    _attach_logo(ws, size_px=76)
    ws["B1"] = title
    ws["B1"].font = TITLE_FONT
    ws["B1"].alignment = Alignment(horizontal="left", vertical="bottom")
    ws["B2"] = env_line
    ws["B2"].font = SUBTITLE_FONT
    ws["B2"].alignment = Alignment(horizontal="left", vertical="center")
    ws["B3"] = sync_line
    ws["B3"].font = SUBTITLE_FONT
    ws["B3"].alignment = Alignment(horizontal="left", vertical="top")
    return 5


def _style_header_row(ws, row_idx: int, headers: list[str]) -> None:
    ws.row_dimensions[row_idx].height = 28
    for col_idx, name in enumerate(headers, start=1):
        cell = ws.cell(row=row_idx, column=col_idx, value=name)
        cell.font = HEADER_FONT
        cell.fill = HEADER_FILL
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = HEADER_BORDER


def _display_len(val, num_format: str | None) -> int:
    """Estimate rendered character width of a cell value."""
    if val is None:
        return 0
    if isinstance(val, (int, float)) and not isinstance(val, bool):
        if str(val).startswith("="):
            return 14
        if num_format and "#,##0" in num_format:
            return len(f"{val:,.0f}")
        return len(str(val))
    text = str(val)
    if text.startswith("="):
        return 14
    return max((len(line) for line in text.splitlines()), default=0)


def _autofit_sheet(
    ws,
    *,
    header_row: int,
    min_w: int = 12,
    max_w: int = 56,
    min_row_h: float = 24.0,
) -> None:
    """Auto-resize all table columns and rows (excluding masthead) to fit content."""
    col_widths: dict[int, int] = {}
    for c_idx in range(1, ws.max_column + 1):
        best = min_w
        for r_idx in range(header_row, ws.max_row + 1):
            cell = ws.cell(row=r_idx, column=c_idx)
            best = max(best, _display_len(cell.value, cell.number_format) + 5)
        width = min(max(best, min_w), max_w)
        col_widths[c_idx] = width
        ws.column_dimensions[get_column_letter(c_idx)].width = width
    ws.column_dimensions["A"].width = max(col_widths.get(1, min_w), 14)

    for r_idx in range(header_row, ws.max_row + 1):
        max_lines = 1
        for c_idx in range(1, ws.max_column + 1):
            cell = ws.cell(row=r_idx, column=c_idx)
            val = cell.value
            if val is None or (isinstance(val, str) and val.startswith("=")):
                continue
            avail = max(col_widths[c_idx] - 3, 1)
            lines = sum(max(1, math.ceil(len(line) / avail)) for line in (str(val).splitlines() or [""]))
            max_lines = max(max_lines, lines)
        base_h = 28.0 if r_idx == header_row else min_row_h
        ws.row_dimensions[r_idx].height = max(base_h, max_lines * 16.0 + 8.0)


def build_summary_df(detail_df: pd.DataFrame) -> pd.DataFrame:
    """Aggregate converted leads sales by immutable Mã KH (one row per customer)."""
    if detail_df.empty:
        return pd.DataFrame(
            columns=[
                "Mã KH",
                "Tên KH",
                "Số Tháng Có Đơn",
                "Ngày Tạo Mã",
                "Ngày Giao Dịch Cuối",
                "Tổng Doanh Số",
                "Tổng Số Đơn Hàng",
            ]
        )

    work = detail_df.copy()
    work["Mã KH"] = work["Mã KH"].astype(str).str.strip()
    work["Tổng Doanh Số"] = pd.to_numeric(work["Tổng Doanh Số"], errors="coerce").fillna(0.0)
    work["Tổng Số Đơn Hàng"] = pd.to_numeric(work["Tổng Số Đơn Hàng"], errors="coerce").fillna(0).astype(int)
    work["_last_dt"] = pd.to_datetime(work["Ngày giao dịch cuối"], format="%d/%m/%Y", errors="coerce")

    grouped = (
        work.sort_values(["Mã KH", "_last_dt"], ascending=[True, False])
        .groupby("Mã KH", as_index=False, sort=False)
        .agg(
            **{
                "Tên KH": ("Tên KH", "first"),
                "Số Tháng Có Đơn": ("Tháng", "nunique"),
                "Ngày Tạo Mã": ("Ngày Tạo Mã", "first"),
                "Ngày Giao Dịch Cuối": ("Ngày giao dịch cuối", "first"),
                "Tổng Doanh Số": ("Tổng Doanh Số", "sum"),
                "Tổng Số Đơn Hàng": ("Tổng Số Đơn Hàng", "sum"),
            }
        )
        .sort_values("Tổng Doanh Số", ascending=False)
        .reset_index(drop=True)
    )
    return grouped


def _write_summary_sheet(
    wb: Workbook,
    summary_df: pd.DataFrame,
    period_label: str,
    env_line: str,
    sync_line: str,
) -> int:
    ws = wb.active
    ws.title = "Summary by Customer"
    header_row = _add_masthead(
        ws,
        f"PHÚ MINH KHANG — ONLINE LEADS SALES SUMMARY ({period_label})",
        env_line,
        sync_line,
    )
    headers = list(summary_df.columns)
    _style_header_row(ws, header_row, headers)

    rows = list(summary_df.itertuples(index=False, name=None))
    first_data = header_row + 1
    for offset, row_vals in enumerate(rows):
        r_idx = first_data + offset
        ws.row_dimensions[r_idx].height = 24
        fill = ZEBRA_FILL if offset % 2 == 1 else WHITE_FILL
        for c_idx, val in enumerate(row_vals, start=1):
            col_name = headers[c_idx - 1]
            cell = ws.cell(row=r_idx, column=c_idx, value=val)
            cell.font = BODY_FONT
            cell.fill = fill
            cell.border = DATA_BORDER
            if col_name in ("Tổng Doanh Số", "Tổng Số Đơn Hàng", "Số Tháng Có Đơn"):
                cell.number_format = CURRENCY_FMT if col_name == "Tổng Doanh Số" else INT_FMT
                cell.alignment = Alignment(horizontal="right", vertical="center", indent=1)
            else:
                cell.alignment = Alignment(horizontal="left", vertical="center", indent=1, wrap_text=True)

    last_data = first_data + len(rows) - 1
    total_row = last_data + 1 if rows else first_data
    ws.row_dimensions[total_row].height = 26
    for c_idx, col_name in enumerate(headers, start=1):
        col_ltr = get_column_letter(c_idx)
        cell = ws.cell(row=total_row, column=c_idx)
        cell.font = ROLLUP_FONT
        cell.fill = TOTAL_FILL
        cell.border = TOTAL_BORDER
        if c_idx == 1:
            cell.value = "TOTAL"
            cell.alignment = Alignment(horizontal="left", vertical="center", indent=1)
        elif col_name == "Tên KH" and rows:
            cell.value = f'=COUNTA(A{first_data}:A{last_data})'
            cell.number_format = INT_FMT
            cell.alignment = Alignment(horizontal="right", vertical="center", indent=1)
        elif col_name in ("Tổng Doanh Số", "Tổng Số Đơn Hàng", "Số Tháng Có Đơn") and rows:
            cell.value = f"=SUM({col_ltr}{first_data}:{col_ltr}{last_data})"
            cell.number_format = CURRENCY_FMT if col_name == "Tổng Doanh Số" else INT_FMT
            cell.alignment = Alignment(horizontal="right", vertical="center", indent=1)

    _autofit_sheet(ws, header_row=header_row)
    ws.freeze_panes = f"A{first_data}"
    if rows:
        ws.auto_filter.ref = f"A{header_row}:{get_column_letter(len(headers))}{last_data}"
    return total_row


def _write_monthly_rollup_sheet(
    wb: Workbook,
    detail_df: pd.DataFrame,
    period_label: str,
    env_line: str,
    sync_line: str,
) -> None:
    ws = wb.create_sheet("Monthly Detail")
    header_row = _add_masthead(
        ws,
        f"PHÚ MINH KHANG — ONLINE LEADS MONTHLY ROLLUP ({period_label})",
        env_line,
        sync_line,
    )
    headers = ["Mã KH", "Tên KH", "Tháng", "Ngày Tạo Mã", "Ngày giao dịch cuối", "Tổng Doanh Số", "Tổng Số Đơn Hàng"]
    _style_header_row(ws, header_row, headers)

    cur_row = header_row + 1
    rollup_rows: list[int] = []
    if not detail_df.empty:
        work = detail_df.copy()
        work["Mã KH"] = work["Mã KH"].astype(str).str.strip()
        work["Tổng Doanh Số"] = pd.to_numeric(work["Tổng Doanh Số"], errors="coerce").fillna(0.0)
        work["Tổng Số Đơn Hàng"] = pd.to_numeric(work["Tổng Số Đơn Hàng"], errors="coerce").fillna(0).astype(int)

        cust_order = (
            work.groupby("Mã KH", as_index=False)["Tổng Doanh Số"]
            .sum()
            .sort_values("Tổng Doanh Số", ascending=False)["Mã KH"]
            .tolist()
        )
        for cust_code in cust_order:
            sub = work[work["Mã KH"] == cust_code].sort_values("Tháng", ascending=False)
            rollup_row = cur_row
            rollup_rows.append(rollup_row)
            first_child = rollup_row + 1
            last_child = rollup_row + len(sub)

            ws.row_dimensions[rollup_row].height = 24
            cust_name = str(sub.iloc[0]["Tên KH"] or "")
            created = sub.iloc[0]["Ngày Tạo Mã"]
            last_tx = sub.iloc[0]["Ngày giao dịch cuối"]
            rollup_vals = [
                cust_code,
                cust_name,
                f"{len(sub)} tháng",
                created,
                last_tx,
                f"=SUBTOTAL(9,F{first_child}:F{last_child})",
                f"=SUBTOTAL(9,G{first_child}:G{last_child})",
            ]
            for c_idx, val in enumerate(rollup_vals, start=1):
                cell = ws.cell(row=rollup_row, column=c_idx, value=val)
                cell.font = ROLLUP_FONT
                cell.fill = ZEBRA_FILL
                cell.border = ROLLUP_BORDER
                if c_idx in (6, 7):
                    cell.number_format = CURRENCY_FMT if c_idx == 6 else INT_FMT
                    cell.alignment = Alignment(horizontal="right", vertical="center", indent=1)
                else:
                    cell.alignment = Alignment(horizontal="left", vertical="center", indent=1)

            cur_row += 1
            for row_vals in sub[headers].itertuples(index=False, name=None):
                ws.row_dimensions[cur_row].height = 22
                ws.row_dimensions[cur_row].outlineLevel = 1
                ws.row_dimensions[cur_row].hidden = True
                for c_idx, val in enumerate(row_vals, start=1):
                    cell = ws.cell(row=cur_row, column=c_idx, value=val)
                    cell.font = BODY_FONT
                    cell.fill = WHITE_FILL
                    cell.border = DATA_BORDER
                    if c_idx in (6, 7):
                        cell.number_format = CURRENCY_FMT if c_idx == 6 else INT_FMT
                        cell.alignment = Alignment(horizontal="right", vertical="center", indent=1)
                    else:
                        cell.alignment = Alignment(horizontal="left", vertical="center", indent=1)
                cur_row += 1

    grand_row = cur_row
    ws.row_dimensions[grand_row].height = 26
    first_data = header_row + 1
    last_data = max(grand_row - 1, first_data)
    for c_idx in range(1, len(headers) + 1):
        col_ltr = get_column_letter(c_idx)
        cell = ws.cell(row=grand_row, column=c_idx)
        cell.font = ROLLUP_FONT
        cell.fill = TOTAL_FILL
        cell.border = TOTAL_BORDER
        if c_idx == 1:
            cell.value = "GRAND TOTAL"
            cell.alignment = Alignment(horizontal="left", vertical="center", indent=1)
        elif c_idx in (6, 7) and rollup_rows:
            cell.value = f"=SUBTOTAL(9,{col_ltr}{first_data}:{col_ltr}{last_data})"
            cell.number_format = CURRENCY_FMT if c_idx == 6 else INT_FMT
            cell.alignment = Alignment(horizontal="right", vertical="center", indent=1)

    ws.sheet_properties.outlinePr.summaryBelow = False
    _autofit_sheet(ws, header_row=header_row)
    ws.freeze_panes = f"A{header_row + 1}"


def _write_raw_detail_sheet(
    wb: Workbook,
    detail_df: pd.DataFrame,
    period_label: str,
    env_line: str,
    sync_line: str,
) -> None:
    ws = wb.create_sheet("Raw Detail")
    header_row = _add_masthead(
        ws,
        f"PHÚ MINH KHANG — ONLINE LEADS RAW DETAIL ({period_label})",
        env_line,
        sync_line,
    )
    headers = list(detail_df.columns)
    _style_header_row(ws, header_row, headers)

    sorted_df = detail_df
    if not detail_df.empty and "Tháng" in detail_df.columns:
        sort_cols = ["Tháng", "Tổng Doanh Số"] if "Tổng Doanh Số" in detail_df.columns else ["Tháng"]
        sorted_df = detail_df.sort_values(sort_cols, ascending=[False] * len(sort_cols), kind="mergesort")

    rows = list(sorted_df.itertuples(index=False, name=None))
    first_data = header_row + 1
    for offset, row_vals in enumerate(rows):
        r_idx = first_data + offset
        ws.row_dimensions[r_idx].height = 24
        fill = ZEBRA_FILL if offset % 2 == 1 else WHITE_FILL
        for c_idx, val in enumerate(row_vals, start=1):
            col_name = headers[c_idx - 1]
            cell = ws.cell(row=r_idx, column=c_idx, value=val)
            cell.font = BODY_FONT
            cell.fill = fill
            cell.border = DATA_BORDER
            if col_name in ("Tổng Doanh Số", "Tổng Số Đơn Hàng"):
                cell.number_format = CURRENCY_FMT if col_name == "Tổng Doanh Số" else INT_FMT
                cell.alignment = Alignment(horizontal="right", vertical="center", indent=1)
            else:
                cell.alignment = Alignment(horizontal="left", vertical="center", indent=1, wrap_text=True)

    _autofit_sheet(ws, header_row=header_row)
    ws.freeze_panes = f"A{first_data}"
    if rows:
        ws.auto_filter.ref = f"A{header_row}:{get_column_letter(len(headers))}{first_data + len(rows) - 1}"


def _write_dashboard_sheet(wb: Workbook, summary_df: pd.DataFrame, summary_total_row: int, period_label: str) -> None:
    ws = wb.create_sheet("Dashboard")
    ws.views.sheetView[0].showGridLines = False
    ws.row_dimensions[1].height = 36
    ws.row_dimensions[2].height = 22
    ws.row_dimensions[3].height = 10
    ws.column_dimensions["A"].width = 14
    _attach_logo(ws, size_px=76)

    for col_idx in range(2, 9):
        for r_idx in (1, 2):
            c = ws.cell(row=r_idx, column=col_idx)
            c.fill = HEADER_FILL
    ws.merge_cells("B1:H1")
    ws["B1"] = f"PHÚ MINH KHANG — ONLINE LEADS EXECUTIVE DASHBOARD ({period_label})"
    ws["B1"].font = HERO_FONT
    ws["B1"].alignment = Alignment(horizontal="left", vertical="bottom", indent=1)
    ws.merge_cells("B2:H2")
    ws["B2"] = "Live KPIs linked to Summary by Customer | Converted Leads (07%)"
    ws["B2"].font = HERO_SUB_FONT
    ws["B2"].alignment = Alignment(horizontal="left", vertical="top", indent=1)

    # KPI Strip
    ws.row_dimensions[4].height = 18
    ws.row_dimensions[5].height = 34
    kpis = [
        ("B", "CONVERTED LEADS", f"='Summary by Customer'!B{summary_total_row}", INT_FMT),
        ("D", "TOTAL REVENUE (VND)", f"='Summary by Customer'!F{summary_total_row}", CURRENCY_FMT),
        ("F", "TOTAL ORDERS", f"='Summary by Customer'!G{summary_total_row}", INT_FMT),
        (
            "H",
            "AVG REVENUE / LEAD",
            f"=IFERROR('Summary by Customer'!F{summary_total_row}/'Summary by Customer'!B{summary_total_row},0)",
            CURRENCY_FMT,
        ),
    ]
    for col_ltr, label, formula, num_fmt in kpis:
        lbl = ws[f"{col_ltr}4"]
        lbl.value = label
        lbl.font = KPI_LABEL_FONT
        lbl.alignment = Alignment(horizontal="left", vertical="bottom")
        val = ws[f"{col_ltr}5"]
        val.value = formula
        val.font = KPI_VAL_FONT
        val.number_format = num_fmt
        val.border = Border(bottom=GOLD_MED)
        val.alignment = Alignment(horizontal="left", vertical="center")
        ws.column_dimensions[col_ltr].width = 24

    if not summary_df.empty:
        top_n = min(10, len(summary_df))
        chart = BarChart()
        chart.type = "col"
        chart.style = 10
        chart.title = "Top 10 Converted Leads by Revenue"
        chart.y_axis.title = "Revenue (VND)"
        chart.legend = None
        data_ref = Reference(wb["Summary by Customer"], min_col=6, min_row=5, max_row=5 + top_n)
        cats_ref = Reference(wb["Summary by Customer"], min_col=1, min_row=6, max_row=5 + top_n)
        chart.add_data(data_ref, titles_from_data=True)
        chart.set_categories(cats_ref)
        chart.width = 22
        chart.height = 12
        ws.add_chart(chart, "B7")


def _fetch_report_provenance(cur, db_ctx: ReportDbContext) -> tuple[str, str]:
    """Query live source sync timestamps from the active preProd database."""
    schema_id = sql.Identifier(db_ctx.schema)
    sales_max = "N/A"
    leads_max = "N/A"
    master_max = "N/A"

    try:
        cur.execute(sql.SQL('SELECT MAX("purchaseDate")::date FROM {}."mvSalesReturnsDetail";').format(schema_id))
        val = cur.fetchone()[0]
        if val is not None:
            sales_max = str(val)
    except psycopg2.Error:
        cur.connection.rollback()

    try:
        cur.execute(sql.SQL('SELECT MAX("updateddate") FROM {}."customerLeadsImport";').format(schema_id))
        val = cur.fetchone()[0]
        if val is not None:
            leads_max = val.strftime("%Y-%m-%d %H:%M")
    except psycopg2.Error:
        cur.connection.rollback()

    try:
        cur.execute(
            sql.SQL('SELECT MAX("endExtractTime") FROM {}."masterRun" WHERE status = %s;').format(schema_id),
            ("SUCCESS",),
        )
        val = cur.fetchone()[0]
        if val is not None:
            master_max = val.strftime("%Y-%m-%d %H:%M")
    except psycopg2.Error:
        cur.connection.rollback()

    env_line = (
        f"Env: {db_ctx.env_label} ({db_ctx.host}:{db_ctx.port}/{db_ctx.database}, schema={db_ctx.schema}) | "
        f'Sources: "{db_ctx.schema}"."mvSalesReturnsDetail", "{db_ctx.schema}"."customerLeadsImport", "{db_ctx.schema}".dim_date'
    )
    sync_line = (
        f"Latest Sync — Sales: {sales_max} | Leads: {leads_max} | MasterRun: {master_max} | "
        f"Exported: {datetime.now().strftime('%Y-%m-%d %H:%M')}"
    )
    return env_line, sync_line


def _write_business_rules_sheet(wb: Workbook, *, period_label: str, env_line: str, sync_line: str) -> None:
    """Append the Vietnamese 'Quy Tắc Nghiệp Vụ' tab at the end of the online-leads workbook."""
    ws = wb.create_sheet("Quy Tắc Nghiệp Vụ")
    ws.views.sheetView[0].showGridLines = False
    row = _add_masthead(
        ws,
        f"QUY TẮC NGHIỆP VỤ — BÁO CÁO KHÁCH HÀNG ONLINE ({period_label})",
        env_line,
        sync_line,
    )

    widths = [7.0, 24.0, 24.0, 44.0, 56.0, 24.0]
    for idx, w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(idx)].width = w

    hdr_fill = HEADER_FILL
    hdr_font = Font(name="Arial", size=10, bold=True, color="FFFFFF")
    sec_fill = PatternFill("solid", fgColor="2D6A4F")
    sec_font = Font(name="Arial", size=10, bold=True, color="FFFFFF")
    body_font = Font(name="Arial", size=9.5, color="111827")
    code_font = Font(name="Consolas", size=9, color="1E293B")
    thin_side = Side(style="thin", color="D1D5DB")
    cell_border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)

    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=6)
    sec_cell = ws.cell(row=row, column=1, value="MA TRẬN QUY TẮC NGHIỆP VỤ & ĐIỀU KIỆN TRUY VẤN (ONLINE LEADS)")
    sec_cell.fill = sec_fill
    sec_cell.font = sec_font
    sec_cell.alignment = Alignment(vertical="center", horizontal="left")
    ws.row_dimensions[row].height = 22
    row += 1

    headers = ["STT", "Nhóm Quy Tắc", "Trường / Chỉ Tiêu", "Ý Nghĩa Nghiệp Vụ", "Điều Kiện / Công Thức SQL", "Nguồn Dữ Liệu"]
    ws.row_dimensions[row].height = 24
    for col_idx, hdr in enumerate(headers, start=1):
        c = ws.cell(row=row, column=col_idx, value=hdr)
        c.fill = hdr_fill
        c.font = hdr_font
        c.alignment = Alignment(vertical="center", horizontal="center", wrap_text=True)
        c.border = cell_border
    row += 1

    rules = [
        ("Phạm Vi & Lọc Dữ Liệu", "Hóa đơn bán hàng", "Chỉ tính hóa đơn hoàn thành hợp lệ, có ngày mua và mã hóa đơn.", 'm.status = 1 AND m."purchaseDate" IS NOT NULL AND m."invoiceId" IS NOT NULL', "mvSalesReturnsDetail"),
        ("Phạm Vi & Lọc Dữ Liệu", "Khách hàng Online", "Chỉ lấy khách hàng phát sinh đơn từ nguồn Lead có trạng thái '07%'.", 'cs."customerCode" IN (SELECT DISTINCT TRIM("mã_kh_ra_đơn") FROM customerLeadsImport WHERE trạng_thái_hiện_tại LIKE \'07%\')', "customerLeadsImport"),
        ("Tính Toán Chỉ Số", "Tổng Số Đơn Hàng", "Đếm số buổi mua hàng duy nhất (gộp các đơn cùng ngày trong cùng buổi AM hoặc PM).", "COUNT(DISTINCT m.\"purchaseDate\"::date::text || '-' || CASE WHEN EXTRACT(HOUR FROM m.\"purchaseDate\") < 12 THEN 'AM' ELSE 'PM' END)", "mvSalesReturnsDetail"),
        ("Tính Toán Chỉ Số", "Tổng Doanh Số", "Doanh số thuần theo tháng = Tổng tiền hóa đơn trừ tổng tiền hàng trả lại.", 'COALESCE(s."invoiceTotal", 0) - COALESCE(r."returnTotal", 0)', "mvSalesReturnsDetail"),
        ("Tính Toán Chỉ Số", "Tổng Số Lượng Thuần", "Số lượng thuần = Số lượng bán trừ số lượng trả lại (status = 1 / returnStatus = 1).", 'COALESCE(s."invoiceQuanity", 0) - COALESCE(r."returnQuantity", 0)', "mvSalesReturnsDetail"),
        ("Sắp Xếp & Khử Trùng", "Thứ tự hiển thị", "Truy vấn SQL sắp theo Tổng Doanh Số giảm dần; tab Raw Detail hiển thị theo Tháng giảm dần.", 'ORDER BY cs."Tổng Doanh Số" DESC (Raw Detail: sort Tháng DESC)', "exportOnlineLeadsReport.py"),
    ]
    for idx, (rtype, field_name, meaning, cond, src) in enumerate(rules, start=1):
        fill = ZEBRA_FILL if idx % 2 == 0 else WHITE_FILL
        ws.row_dimensions[row].height = 30
        vals = [idx, rtype, field_name, meaning, cond, src]
        for col_idx, val in enumerate(vals, start=1):
            c = ws.cell(row=row, column=col_idx, value=val)
            c.fill = fill
            c.font = code_font if col_idx == 5 else body_font
            c.border = cell_border
            c.alignment = Alignment(vertical="top", horizontal="center" if col_idx == 1 else "left", wrap_text=True)
        row += 1


def write_styled_excel(
    df: pd.DataFrame,
    out_path: Path,
    title: str = "All Months",
    *,
    env_line: str = 'Env: Local preProd | Sources: "preProd"."mvSalesReturnsDetail", "preProd"."customerLeadsImport", "preProd".dim_date',
    sync_line: str = "Latest Sync — Sales: N/A | Leads: N/A | MasterRun: N/A",
    include_business_rules: bool = True,
) -> Path:
    """Write a canonical PMK_THEME workbook (with optional hidden 'Quy Tắc Nghiệp Vụ' tab)."""
    out_path.parent.mkdir(parents=True, exist_ok=True)
    wb = Workbook()
    summary_df = build_summary_df(df)
    summary_total_row = _write_summary_sheet(wb, summary_df, period_label=title, env_line=env_line, sync_line=sync_line)
    _write_monthly_rollup_sheet(wb, df, period_label=title, env_line=env_line, sync_line=sync_line)
    _write_raw_detail_sheet(wb, df, period_label=title, env_line=env_line, sync_line=sync_line)
    _write_dashboard_sheet(wb, summary_df, summary_total_row=summary_total_row, period_label=title)
    hidden_tabs = ["Summary by Customer", "Monthly Detail", "Dashboard"]
    if include_business_rules:
        _write_business_rules_sheet(wb, period_label=title, env_line=env_line, sync_line=sync_line)
        hidden_tabs.append("Quy Tắc Nghiệp Vụ")
    for name in hidden_tabs:
        wb[name].sheet_state = "hidden"
    wb["Raw Detail"].sheet_state = "visible"
    wb.active = wb["Raw Detail"]
    wb.save(out_path)
    return out_path


def _parse_emails(raw: str) -> list[str]:
    return [e.strip() for e in raw.split(",") if e.strip()]


def deliver_report_email(
    df: pd.DataFrame,
    xlsx_path: Path,
    *,
    period_label: str,
    env_line: str,
    sync_line: str,
    schema: str,
    logger: Any,
) -> int:
    """Send branded PMK_THEME HTML email + Excel attachment via Gmail SMTP."""
    if os.getenv("SKIP_EMAIL", "false").strip().lower() in ("1", "true", "yes"):
        logger.info("SKIP_EMAIL=true — skipping online-leads email delivery.")
        return 0
    sender = os.getenv("SENDER_EMAIL", "").strip()
    password = os.getenv("SENDER_PASSWORD", "").strip()
    if not sender or not password:
        raise RuntimeError("SENDER_EMAIL and SENDER_PASSWORD must be configured to send online-leads email.")

    is_prod = schema in ("staging", "prod")
    if is_prod:
        rcpts = _parse_emails(os.getenv("RECIPIENT_EMAIL", ""))
    else:
        rcpts = _parse_emails(os.getenv("NON_PROD_RECIPIENT_EMAIL", "")) or _parse_emails(os.getenv("ADMIN_ALERT_EMAIL", ""))
    if not rcpts:
        raise RuntimeError("No recipients configured (NON_PROD_RECIPIENT_EMAIL / RECIPIENT_EMAIL).")

    owners = {
        e.lower()
        for env_k in ("BUSINESS_RULES_RECIPIENT_EMAILS", "ADMIN_ALERT_EMAIL")
        for e in _parse_emails(os.getenv(env_k, ""))
    }
    if not is_prod:
        owners |= {e.lower() for e in _parse_emails(os.getenv("NON_PROD_RECIPIENT_EMAIL", ""))}
    owner_rcpts = [r for r in rcpts if r.lower() in owners]
    other_rcpts = [r for r in rcpts if r.lower() not in owners]

    rev = float(pd.to_numeric(df["Tổng Doanh Số"], errors="coerce").fillna(0).sum()) if not df.empty and "Tổng Doanh Số" in df.columns else 0.0
    orders = int(pd.to_numeric(df["Tổng Số Đơn Hàng"], errors="coerce").fillna(0).sum()) if not df.empty and "Tổng Số Đơn Hàng" in df.columns else 0
    customers = int(df["Mã KH"].nunique()) if not df.empty and "Mã KH" in df.columns else 0
    date_lbl = datetime.now().strftime("%Y-%m-%d")
    subject = f"[{schema}] Báo Cáo Doanh Số Online Leads ({period_label}) — {date_lbl}"

    logo_cid = "pmk_logo"
    has_logo = LOGO_PATH.is_file()
    logo_html = f'<img src="cid:{logo_cid}" width="48" height="48" alt="PMK Logo" style="display:block;border-radius:6px;margin-right:14px;" />' if has_logo else ""
    html_body = f"""<!doctype html>
<html><body style="margin:0;padding:20px;background:#F7F8F7;font-family:Arial,sans-serif;color:#111827;">
  <table role="presentation" width="100%" cellspacing="0" cellpadding="0" style="max-width:680px;margin:0 auto;background:#FFFFFF;border:1px solid #D1DFD8;border-radius:8px;overflow:hidden;">
    <tr><td style="background:#1B4332;padding:18px 22px;color:#FFFFFF;">
      <table role="presentation" cellspacing="0" cellpadding="0"><tr>
        <td style="vertical-align:middle;">{logo_html}</td>
        <td style="vertical-align:middle;">
          <div style="font-size:16px;font-weight:700;">Báo Cáo Doanh Số Khách Hàng Online Leads</div>
          <div style="font-size:12px;color:#D1DFD8;margin-top:4px;">Kỳ báo cáo: {html.escape(period_label)} | Schema: {html.escape(schema)}</div>
        </td>
      </tr></table>
    </td></tr>
    <tr><td style="padding:18px 22px;font-size:13px;line-height:1.5;">
      <p style="margin:0 0 12px 0;">Đính kèm là báo cáo chi tiết doanh số khách hàng Online Leads (trạng thái <code>07%</code>).</p>
      <table role="presentation" width="100%" cellspacing="0" cellpadding="8" style="background:#F5F8F6;border:1px solid #D1DFD8;border-radius:6px;margin-bottom:14px;">
        <tr>
          <td><strong>Khách hàng:</strong> {customers:,}</td>
          <td><strong>Tổng đơn:</strong> {orders:,}</td>
          <td><strong>Tổng doanh số:</strong> {rev:,.0f} VND</td>
        </tr>
      </table>
      <div style="font-size:11px;color:#4A5550;">{html.escape(env_line)}<br/>{html.escape(sync_line)}</div>
    </td></tr>
  </table>
</body></html>"""

    def _send_one(target_rcpts: list[str], attachment: Path) -> None:
        msg = MIMEMultipart("related")
        msg["From"] = sender
        msg["To"] = ", ".join(target_rcpts)
        msg["Subject"] = subject

        alt = MIMEMultipart("alternative")
        alt.attach(MIMEText(f"Báo cáo Online Leads ({period_label}) — {len(df)} dòng, {rev:,.0f} VND.\n{env_line}", "plain", "utf-8"))
        alt.attach(MIMEText(html_body, "html", "utf-8"))
        msg.attach(alt)

        if has_logo:
            with open(LOGO_PATH, "rb") as f:
                img = MIMEImage(f.read(), _subtype="png")
                img.add_header("Content-ID", f"<{logo_cid}>")
                img.add_header("Content-Disposition", "inline", filename="pmk_logo.png")
                msg.attach(img)

        with open(attachment, "rb") as f:
            att = MIMEApplication(f.read(), Name=attachment.name)
            att["Content-Disposition"] = f'attachment; filename="{attachment.name}"'
            msg.attach(att)

        with smtplib.SMTP("smtp.gmail.com", 587, timeout=60) as srv:
            srv.starttls()
            srv.login(sender, password)
            srv.sendmail(sender, target_rcpts, msg.as_string())

    if other_rcpts:
        no_rules_path = xlsx_path.with_name(f"{xlsx_path.stem}_std{xlsx_path.suffix}")
        write_styled_excel(df, no_rules_path, title=period_label, env_line=env_line, sync_line=sync_line, include_business_rules=False)
        _send_one(other_rcpts, no_rules_path)
    if owner_rcpts:
        _send_one(owner_rcpts, xlsx_path)
    logger.info("Sent %s (%d rows) to %s", xlsx_path.name, len(df), ", ".join(rcpts))
    return len(rcpts)


def run_report(
    mv_schema: str,
    leads_schema: str,
    year_month: str | None,
    snapshot_month: str | None,
    out_path: Path,
    log_dir: Path,
    *,
    send_email: bool = False,
) -> Path:
    """Fetch converted online-lead sales from Cloud preProd (fallback Local preProd) and export to Excel."""
    logger = setup_logger("online_leads_report", log_dir, "online_leads_report.log")
    query = build_report_query(mv_schema=mv_schema, leads_schema=leads_schema)

    conn, db_ctx = connect_report_db_with_fallback(logger)
    try:
        with conn, conn.cursor() as cur:
            env_line, sync_line = _fetch_report_provenance(cur, db_ctx)
            cur.execute(query)
            rows = cur.fetchall()
            columns = [desc[0] for desc in cur.description]
    finally:
        conn.close()

    df = pd.DataFrame(rows, columns=columns)
    period_label = year_month or "All Months"
    write_styled_excel(
        df,
        out_path,
        title=period_label,
        env_line=env_line,
        sync_line=sync_line,
        include_business_rules=True,
    )
    logger.info("Exported %d rows to %s (%s)", len(df), out_path, db_ctx.env_label)
    if send_email:
        deliver_report_email(
            df,
            out_path,
            period_label=period_label,
            env_line=env_line,
            sync_line=sync_line,
            schema=db_ctx.schema,
            logger=logger,
        )
    return out_path


def main() -> None:
    load_env()
    parser = argparse.ArgumentParser(description="Export converted Online Leads sales report to Excel.")
    parser.add_argument("--mv-schema", default=os.getenv("REPORT_MV_SCHEMA", "preProd"))
    parser.add_argument("--leads-schema", default=os.getenv("DB_SCHEMA", "staging"))
    parser.add_argument("--year-month", default=None, help="Optional YYYY-MM filter (e.g. 2026-11)")
    parser.add_argument("--snapshot-month", default=None, help="Optional YYYY-MM-01 snapshot filter")
    parser.add_argument(
        "-o",
        "--output",
        default=f"online_leads_sales_{datetime.now().strftime('%Y-%m-%d')}.xlsx",
    )
    parser.add_argument("--log-dir", default=os.getenv("LOG_DIR", "logs"))
    parser.add_argument("--send-email", action="store_true", help="Send the exported Excel report via Gmail SMTP")
    args = parser.parse_args()

    run_report(
        mv_schema=args.mv_schema,
        leads_schema=args.leads_schema,
        year_month=args.year_month,
        snapshot_month=args.snapshot_month,
        out_path=Path(args.output),
        log_dir=Path(args.log_dir),
        send_email=args.send_email,
    )


if __name__ == "__main__":
    main()
