"""Unit tests for PMK Online Leads ETL and reporting."""

from __future__ import annotations

from datetime import datetime
import logging
import os
from pathlib import Path
import tempfile
import unittest
from unittest.mock import patch

from openpyxl import load_workbook
import pandas as pd
import psycopg2

from src.config import connect_report_db_with_fallback
from src.exportOnlineLeadsReport import build_report_query, build_summary_df, write_styled_excel
from src.ingestOnlineLeadsGsheet import (
    clean_leads_dataframe,
    resolve_snapshot_windows,
    sanitize_df_for_postgres,
)


class OnlineLeadsTests(unittest.TestCase):
    def test_resolve_snapshot_windows_january_wrap(self) -> None:
        now_ts = datetime(2026, 1, 15, 10, 30, 0)
        both = resolve_snapshot_windows("both", now_ts)
        self.assertEqual(len(both), 2)
        self.assertEqual(both[0][0], "previous")
        self.assertEqual(both[0][1], datetime(2025, 12, 1, 0, 0, 0))
        self.assertEqual(both[0][2], datetime(2025, 12, 31, 23, 59, 59))
        self.assertEqual(both[1][0], "current")
        self.assertEqual(both[1][1], datetime(2026, 1, 1, 0, 0, 0))
        self.assertEqual(both[1][2], datetime(2026, 1, 31, 23, 59, 59))

    def test_clean_leads_dataframe_drops_junk_and_normalizes(self) -> None:
        raw = pd.DataFrame(
            {
                "Mã KH/Ra Đơn": ["KH001", None],
                "Tên\nLead": ["Alice\r\nTest", None],
                "Cột 1": ["junk", None],
                "Unnamed: 3": ["junk2", None],
                "NV Tư Vấn Online": ["staff", None],
            }
        )
        cleaned = clean_leads_dataframe(raw)
        self.assertEqual(list(cleaned.columns), ["mã_kh_ra_đơn", "tên_lead"])
        self.assertEqual(len(cleaned), 1)
        self.assertEqual(cleaned.iloc[0]["tên_lead"], "Alice Test")

    def test_clean_leads_dataframe_rejects_duplicates(self) -> None:
        raw = pd.DataFrame({"Mã KH": ["KH1"], "mã_kh": ["KH2"]})
        with self.assertRaises(ValueError):
            clean_leads_dataframe(raw)

    def test_sanitize_df_for_postgres_coerces_non_numeric(self) -> None:
        df = pd.DataFrame({"số_điện_thoại": ["0901234567", "N/A - call back"], "tên_lead": ["A", "B"]})
        logger = logging.getLogger("test_sanitize")
        out = sanitize_df_for_postgres(df, {"số_điện_thoại": "double precision", "tên_lead": "text"}, logger)
        self.assertTrue(pd.notna(out.loc[0, "số_điện_thoại"]))
        self.assertTrue(pd.isna(out.loc[1, "số_điện_thoại"]))
        self.assertEqual(out.loc[1, "tên_lead"], "B")

    def test_build_report_query_matches_exact_sql(self) -> None:
        query_obj = build_report_query()
        sql_text = query_obj.string
        self.assertIn('FROM "preProd"."mvSalesReturnsDetail" m', sql_text)
        self.assertIn('FROM "preProd"."customerLeadsImport"', sql_text)
        self.assertIn('FROM "preProd".dim_date', sql_text)
        self.assertIn("WHERE trạng_thái_hiện_tại LIKE '07%'", sql_text)
        self.assertIn("CROSS JOIN report_period rp", sql_text)

    def test_connect_report_db_with_fallback_uses_local_when_cloud_down(self) -> None:
        fake_conn = object()
        env = {
            "CLOUD_PREPROD_HOST": "127.0.0.1",
            "CLOUD_PREPROD_PORT": "5434",
            "CLOUD_PREPROD_NAME": "operations-kiot",
            "CLOUD_PREPROD_USER": "pmk_etl_preprod",
            "CLOUD_PREPROD_PASSWORD": "pw1",
            "LOCAL_PREPROD_HOST": "127.0.0.1",
            "LOCAL_PREPROD_PORT": "5433",
            "LOCAL_PREPROD_NAME": "operations-kiot",
            "LOCAL_PREPROD_USER": "postgres",
            "LOCAL_PREPROD_PASSWORD": "pw2",
        }

        def _fake_connect(**kwargs):
            if int(kwargs["port"]) == 5434:
                raise psycopg2.OperationalError("cloud proxy down")
            return fake_conn

        with patch.dict(os.environ, env, clear=False), patch("src.config.psycopg2.connect", side_effect=_fake_connect):
            conn, ctx = connect_report_db_with_fallback(logging.getLogger("test_fallback"))
        self.assertIs(conn, fake_conn)
        self.assertTrue(ctx.is_fallback)
        self.assertEqual(ctx.port, 5433)
        self.assertIn("FALLBACK", ctx.env_label)

    def test_write_styled_excel_creates_canonical_pmk_workbook(self) -> None:
        df = pd.DataFrame(
            {
                "Mã KH": ["KH001", "KH001", "KH002"],
                "Tên KH": ["Khách Test", "Khách Test (A)", "Công Ty TNHH Thương Mại Dịch Vụ Thực Phẩm Phú Minh Khang Chi Nhánh Miền Nam Rất Dài"],
                "Tháng": ["2026-12", "2026-11", "2026-12"],
                "Ngày Tạo Mã": ["01/11/2026", "01/11/2026", "05/12/2026"],
                "Ngày giao dịch cuối": ["08/12/2026", "30/11/2026", "07/12/2026"],
                "Tổng Doanh Số": [1500000, 500000, 2000000],
                "Tổng Số Đơn Hàng": [3, 1, 2],
            }
        )
        summary = build_summary_df(df)
        self.assertEqual(len(summary), 2)
        self.assertEqual(float(summary["Tổng Doanh Số"].sum()), 4000000.0)
        with tempfile.TemporaryDirectory() as tmpdir:
            out_path = Path(tmpdir) / "report.xlsx"
            write_styled_excel(
                df,
                out_path,
                title="All Months",
                env_line='Env: Cloud preProd | Sources: "preProd"."mvSalesReturnsDetail"',
                sync_line="Latest Sync — Sales: 2026-12-08 | Leads: 2026-12-08 14:30",
            )
            self.assertTrue(out_path.exists())
            wb = load_workbook(out_path)
            self.assertEqual(
                wb.sheetnames,
                ["Summary by Customer", "Monthly Detail", "Raw Detail", "Dashboard", "Quy Tắc Nghiệp Vụ"],
            )
            ws_sum = wb["Summary by Customer"]
            self.assertFalse(ws_sum.views.sheetView[0].showGridLines)
            self.assertEqual(ws_sum["A8"].value, "TOTAL")
            self.assertIn("=SUM(", str(ws_sum["F8"].value))
            self.assertGreaterEqual(len(ws_sum._images), 1)

            ws_mon = wb["Monthly Detail"]
            self.assertIn("=SUBTOTAL(9,", str(ws_mon["F6"].value))
            self.assertEqual(ws_mon.row_dimensions[7].outlineLevel, 1)

            ws_raw = wb["Raw Detail"]
            self.assertEqual(ws_raw.sheet_state, "visible")
            self.assertIn("Cloud preProd", str(ws_raw["B2"].value))
            self.assertIn("Latest Sync", str(ws_raw["B3"].value))
            self.assertEqual(ws_raw["C6"].value, "2026-12")
            self.assertEqual(ws_raw["C8"].value, "2026-11")
            self.assertGreater(ws_raw.column_dimensions["B"].width, 40)
            self.assertGreater(ws_raw.row_dimensions[6].height, 24.0)
            for hidden_name in ("Summary by Customer", "Monthly Detail", "Dashboard"):
                self.assertEqual(wb[hidden_name].sheet_state, "hidden")


class _DummyCtx:
    def __enter__(self):
        return self

    def __exit__(self, *args):
        return False


if __name__ == "__main__":
    unittest.main()
