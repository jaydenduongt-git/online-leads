"""Query converted Online Leads sales and export a PMK-themed Excel report."""

from __future__ import annotations

import argparse
from datetime import datetime
import os
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
import pandas as pd
import psycopg2
from psycopg2 import sql

from src.config import REPO_ROOT, get_db_config, load_env, setup_logger

SQL_REPORT_PATH = REPO_ROOT / "sql" / "reports" / "online_leads_converted_sales.sql"

PMK_DARK_GREEN = "1B4332"
PMK_ACCENT_GOLD = "D4A338"
PMK_ZEBRA = "F5F8F6"
PMK_BORDER = "D1DFD8"
PMK_TEXT = "1F2937"


def build_report_query(mv_schema: str, leads_schema: str, sql_path: Path = SQL_REPORT_PATH) -> sql.Composed:
    """Load the SQL report template and safely inject schema identifiers."""
    template = sql_path.read_text(encoding="utf-8")
    parts = template.split("{mv_schema}")
    composed_parts: list[sql.Composable] = []
    for idx, part in enumerate(parts):
        subparts = part.split("{leads_schema}")
        for sub_idx, sub in enumerate(subparts):
            composed_parts.append(sql.SQL(sub))
            if sub_idx < len(subparts) - 1:
                composed_parts.append(sql.Identifier(leads_schema))
        if idx < len(parts) - 1:
            composed_parts.append(sql.Identifier(mv_schema))
    return sql.Composed(composed_parts)


def write_styled_excel(df: pd.DataFrame, out_path: Path, title: str) -> Path:
    """Write report DataFrame to a PMK-themed Excel workbook."""
    out_path.parent.mkdir(parents=True, exist_ok=True)
    wb = Workbook()
    ws = wb.active
    ws.title = "Online Leads Sales"
    ws.views.sheetView[0].showGridLines = False

    thin = Side(border_style="thin", color=PMK_BORDER)
    dotted = Side(border_style="dotted", color=PMK_BORDER)
    gold_bottom = Side(border_style="medium", color=PMK_ACCENT_GOLD)

    ws["A1"] = title
    ws["A1"].font = Font(name="Arial", size=14, bold=True, color=PMK_DARK_GREEN)
    ws.row_dimensions[1].height = 24

    headers = list(df.columns)
    header_row = 3
    ws.row_dimensions[header_row].height = 26
    for col_idx, col_name in enumerate(headers, start=1):
        cell = ws.cell(row=header_row, column=col_idx, value=col_name)
        cell.font = Font(name="Arial", size=10, bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor=PMK_DARK_GREEN)
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = Border(bottom=gold_bottom, left=dotted, right=dotted)

    for row_offset, row_vals in enumerate(df.itertuples(index=False, name=None), start=1):
        r_idx = header_row + row_offset
        ws.row_dimensions[r_idx].height = 20
        fill = PatternFill("solid", fgColor=PMK_ZEBRA if row_offset % 2 == 0 else "FFFFFF")
        for col_idx, val in enumerate(row_vals, start=1):
            col_name = headers[col_idx - 1]
            cell = ws.cell(row=r_idx, column=col_idx, value=val)
            cell.font = Font(name="Arial", size=10, color=PMK_TEXT)
            cell.fill = fill
            cell.border = Border(bottom=thin, left=dotted, right=dotted)
            if col_name in ("Tổng Doanh Số", "Tổng Số Đơn Hàng"):
                cell.number_format = "#,##0;(#,##0);\"-\""
                cell.alignment = Alignment(horizontal="right", vertical="center")
            else:
                cell.alignment = Alignment(horizontal="left", vertical="center")

    for col_idx, col_name in enumerate(headers, start=1):
        max_len = max([len(str(col_name))] + [len(str(v)) for v in df[col_name].dropna().head(200)])
        ws.column_dimensions[get_column_letter(col_idx)].width = min(max(max_len + 4, 12), 40)

    ws.freeze_panes = f"A{header_row + 1}"
    wb.save(out_path)
    return out_path


def run_report(
    mv_schema: str,
    leads_schema: str,
    year_month: str | None,
    snapshot_month: str | None,
    out_path: Path,
    log_dir: Path,
) -> Path:
    """Fetch converted online-lead sales from PostgreSQL and export to Excel."""
    logger = setup_logger("online_leads_report", log_dir, "online_leads_report.log")
    db_cfg = get_db_config()
    query = build_report_query(mv_schema=mv_schema, leads_schema=leads_schema)

    with psycopg2.connect(**db_cfg) as conn, conn.cursor() as cur:
        cur.execute(query, {"year_month": year_month, "snapshot_month": snapshot_month})
        rows = cur.fetchall()
        columns = [desc[0] for desc in cur.description]

    df = pd.DataFrame(rows, columns=columns)
    title = f"PMK Online Leads Sales ({year_month or 'All Months'})"
    write_styled_excel(df, out_path, title=title)
    logger.info("Exported %d rows to %s", len(df), out_path)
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
    args = parser.parse_args()

    run_report(
        mv_schema=args.mv_schema,
        leads_schema=args.leads_schema,
        year_month=args.year_month,
        snapshot_month=args.snapshot_month,
        out_path=Path(args.output),
        log_dir=Path(args.log_dir),
    )


if __name__ == "__main__":
    main()
