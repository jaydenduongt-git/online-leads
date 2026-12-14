"""Ingest PMK Online Leads Google Sheet (THEO_DOI_KH) into PostgreSQL customerLeadsImport."""

from __future__ import annotations

import argparse
import calendar
from datetime import datetime, timedelta
import gc
import getpass
import io
import logging
import os
from pathlib import Path
import sys
import time
import traceback

import google.auth.transport.requests
from google.oauth2 import service_account
import pandas as pd
import psycopg2
from psycopg2 import sql
import requests
from sqlalchemy import create_engine

from src.config import (
    DEFAULT_SHEET_ID,
    DEFAULT_SHEET_TAB,
    build_sqlalchemy_url,
    force_ipv4_sockets,
    get_db_config,
    load_env,
    setup_logger,
)

TABLE_NAME = "customerLeadsImport"
VALID_MODES = ("current", "previous", "both")
JUNK_COL_REGEX = r"^(?:unnamed|cột_\d+|cot_\d+|column_\d+)"
DROP_EXPLICIT_COLS = ("nv_tư_vấn_online",)
NUMERIC_PG_TYPES = {"double precision", "real", "numeric", "integer", "bigint", "smallint"}


def resolve_snapshot_windows(mode: str, now_ts: datetime) -> list[tuple[str, datetime, datetime]]:
    """Return ordered (label, snapshot_month, month_end_snapshot) tuples for mode."""
    cur_start = now_ts.replace(day=1, hour=0, minute=0, second=0, microsecond=0)
    cur_last = calendar.monthrange(now_ts.year, now_ts.month)[1]
    cur_end = now_ts.replace(day=cur_last, hour=23, minute=59, second=59, microsecond=0)

    prev_last_day = cur_start - timedelta(days=1)
    prev_start = prev_last_day.replace(day=1, hour=0, minute=0, second=0, microsecond=0)
    prev_end = prev_last_day.replace(hour=23, minute=59, second=59, microsecond=0)

    if mode == "current":
        return [("current", cur_start, cur_end)]
    if mode == "previous":
        return [("previous", prev_start, prev_end)]
    if mode == "both":
        return [("previous", prev_start, prev_end), ("current", cur_start, cur_end)]
    raise ValueError(f"Unsupported snapshot mode: {mode!r}")


def clean_leads_dataframe(df: pd.DataFrame) -> pd.DataFrame:
    """Normalize headers, strip embedded newlines, and drop spreadsheet junk columns."""
    cleaned = df.dropna(how="all").copy()
    if cleaned.empty:
        return cleaned

    str_cols = cleaned.select_dtypes(include=["object", "string"]).columns
    for col in str_cols:
        cleaned[col] = cleaned[col].astype("string").str.replace(r"[\r\n]+", " ", regex=True)

    cleaned.columns = [
        str(c)
        .lower()
        .strip()
        .replace(" ", "_")
        .replace("/", "_")
        .replace("-", "_")
        .replace("\n", "_")
        .replace("\r", "")
        for c in cleaned.columns
    ]
    cleaned = cleaned.loc[:, ~cleaned.columns.str.contains(JUNK_COL_REGEX, case=False, na=False, regex=True)].copy()
    cleaned = cleaned.drop(columns=list(DROP_EXPLICIT_COLS), errors="ignore")

    if cleaned.columns.duplicated().any():
        dups = cleaned.columns[cleaned.columns.duplicated()].tolist()
        raise ValueError(f"Leads sheet has duplicate columns after normalization: {dups}")
    return cleaned


def sanitize_df_for_postgres(
    df: pd.DataFrame,
    col_types: dict[str, str],
    logger: logging.Logger,
) -> pd.DataFrame:
    """Coerce non-numeric strings in numeric PostgreSQL columns to NaN/NULL instead of failing COPY."""
    out = df.copy()
    for col in out.columns:
        pg_type = col_types.get(col)
        if pg_type not in NUMERIC_PG_TYPES:
            continue
        series = out[col]
        coerced = pd.to_numeric(series, errors="coerce")
        bad_mask = series.notna() & (series.astype(str).str.strip() != "") & coerced.isna()
        if bad_mask.any():
            samples = series.loc[bad_mask].astype(str).head(3).tolist()
            logger.warning(
                "Column %r (%s): coerced %d non-numeric value(s) to NULL (samples=%s)",
                col,
                pg_type,
                int(bad_mask.sum()),
                samples,
            )
        out[col] = coerced
    return out


def download_drive_file(file_id: str, output_path: Path, creds_path: Path | None, logger: logging.Logger) -> Path:
    """Export a Google Sheet as .xlsx using SA JSON if provided, else Application Default Credentials."""
    scopes = ["https://www.googleapis.com/auth/drive.readonly"]
    if creds_path is not None:
        if not creds_path.exists():
            raise FileNotFoundError(f"GOOGLE_SERVICE_ACCOUNT_JSON not found: {creds_path}")
        creds = service_account.Credentials.from_service_account_file(str(creds_path), scopes=scopes)
    else:
        creds, _ = google.auth.default(scopes=scopes)
    export_url = (
        f"https://www.googleapis.com/drive/v3/files/{file_id}/export"
        "?mimeType=application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )

    max_retries = 3
    for attempt in range(max_retries):
        try:
            logger.info("Authenticating with Google Drive (attempt %d/%d)...", attempt + 1, max_retries)
            creds.refresh(google.auth.transport.requests.Request())
            headers = {"Authorization": f"Bearer {creds.token}"}
            resp = requests.get(export_url, headers=headers, stream=True, timeout=300)
            resp.raise_for_status()
            with output_path.open("wb") as fh:
                for chunk in resp.iter_content(chunk_size=10 * 1024 * 1024):
                    if chunk:
                        fh.write(chunk)
            return output_path
        except (requests.exceptions.RequestException, TimeoutError, OSError) as exc:
            if attempt >= max_retries - 1:
                raise exc
            logger.warning("Transient Drive download error (%s); retrying in 10s...", exc)
            time.sleep(10)
    return output_path


def _sync_table_schema(
    conn,
    cur,
    df: pd.DataFrame,
    schema: str,
    db_cfg: dict[str, str | int],
    logger: logging.Logger,
) -> tuple[pd.DataFrame, dict[str, str], dict[str, str]]:
    """Ensure target table exists, align column casing, and add any new TEXT columns."""
    cur.execute(
        "SELECT EXISTS (SELECT FROM information_schema.tables WHERE table_schema = %s AND table_name = %s);",
        (schema, TABLE_NAME),
    )
    table_exists = bool(cur.fetchone()[0])

    if not table_exists:
        logger.info("Creating %s.%s from DataFrame schema...", schema, TABLE_NAME)
        engine = create_engine(build_sqlalchemy_url(db_cfg))
        try:
            df.head(0).to_sql(TABLE_NAME, engine, schema=schema, if_exists="replace", index=False)
        finally:
            engine.dispose()
        conn.commit()

    cur.execute(
        "SELECT column_name, data_type FROM information_schema.columns WHERE table_schema = %s AND table_name = %s;",
        (schema, TABLE_NAME),
    )
    col_types = {row[0]: str(row[1]).lower() for row in cur.fetchall()}
    canonical_cols = {name.lower(): name for name in col_types}
    aligned = df.rename(columns={col: canonical_cols[col.lower()] for col in df.columns if col.lower() in canonical_cols})
    if aligned.columns.duplicated().any():
        raise ValueError("Leads sheet columns collide with existing database column names")

    target_ident = sql.Identifier(schema, TABLE_NAME)
    for col in list(aligned.columns):
        if col not in col_types:
            logger.info("Adding new TEXT column %r to %s.%s", col, schema, TABLE_NAME)
            cur.execute(sql.SQL("ALTER TABLE {} ADD COLUMN IF NOT EXISTS {} TEXT;").format(target_ident, sql.Identifier(col)))
            col_types[col] = "text"
            canonical_cols[col.lower()] = col

    return aligned, col_types, canonical_cols


def _copy_df(cur, df: pd.DataFrame, schema: str) -> int:
    """Stream DataFrame rows into PostgreSQL using COPY FROM STDIN."""
    buf = io.StringIO()
    df.to_csv(buf, index=False, header=False, na_rep="\\N")
    buf.seek(0)
    cols_sql = sql.SQL(", ").join(sql.Identifier(col) for col in df.columns)
    copy_stmt = sql.SQL("COPY {} ({}) FROM STDIN WITH (FORMAT CSV, NULL '\\N')").format(
        sql.Identifier(schema, TABLE_NAME),
        cols_sql,
    )
    cur.copy_expert(sql=copy_stmt.as_string(cur), file=buf)
    return len(df)


def run_ingest(
    mode: str,
    schema: str,
    log_dir: Path,
    run_id_arg: int | None = None,
) -> None:
    """Execute end-to-end Google Sheet -> PostgreSQL snapshot load."""
    force_ipv4_sockets()
    script_name = Path(__file__).name
    logger = setup_logger(f"online_leads_{script_name}", log_dir, f"{TABLE_NAME}_etl.log")
    db_cfg = get_db_config()
    file_id = os.getenv("GSHEET_LEADS_ONLINE_ID", DEFAULT_SHEET_ID)
    sheet_name = os.getenv("GSHEET_LEADS_ONLINE_TAB", DEFAULT_SHEET_TAB)
    creds_env = os.getenv("GOOGLE_SERVICE_ACCOUNT_JSON", "").strip()
    creds_path = Path(creds_env) if creds_env else None

    is_child_run = run_id_arg is not None
    run_id = run_id_arg
    start_ts = datetime.now()
    temp_xlsx = log_dir / f"temp_{script_name}_{time.time_ns()}.xlsx"

    conn = None
    cur = None
    try:
        logger.info("Connecting to PostgreSQL (%s:%s/%s schema=%s)...", db_cfg["host"], db_cfg["port"], db_cfg["database"], schema)
        conn = psycopg2.connect(**db_cfg)
        cur = conn.cursor()

        master_run_tbl = sql.Identifier(schema, "masterRun")
        master_detail_tbl = sql.Identifier(schema, "masterRunDetail")

        if not is_child_run:
            cur.execute(
                sql.SQL(
                    'INSERT INTO {} ("pipelineName", "startExtractTime", "status", "executedBy") '
                    "VALUES (%s, %s, 'RUNNING', %s) RETURNING \"runId\";"
                ).format(master_run_tbl),
                (script_name, start_ts, getpass.getuser()),
            )
            run_id = int(cur.fetchone()[0])

        cur.execute(
            sql.SQL(
                'INSERT INTO {} ("runId", "targetTableName", "scriptName", "recordsInserted", "recordsUpdated", "recordsDeleted") '
                "VALUES (%s, %s, %s, 0, 0, 0);"
            ).format(master_detail_tbl),
            (run_id, TABLE_NAME, script_name),
        )
        conn.commit()

        download_drive_file(file_id, temp_xlsx, creds_path, logger)
        raw_df = pd.read_excel(temp_xlsx, sheet_name=sheet_name, engine="calamine")
        df = clean_leads_dataframe(raw_df)
        del raw_df
        gc.collect()

        if df.empty:
            raise ValueError(f"Sheet {sheet_name!r} is empty; refusing to overwrite snapshot")

        windows = resolve_snapshot_windows(mode, start_ts)
        df["snapshot_month"] = windows[0][1]
        df["month_end_snapshot"] = windows[0][2]
        df["runid"] = run_id
        df["updateddate"] = start_ts

        df, col_types, canonical_cols = _sync_table_schema(conn, cur, df, schema, db_cfg, logger)
        df = sanitize_df_for_postgres(df, col_types, logger)
        snap_month_col = canonical_cols.get("snapshot_month", "snapshot_month")
        month_end_col = canonical_cols.get("month_end_snapshot", "month_end_snapshot")

        total_inserted = 0
        total_deleted = 0
        target_ident = sql.Identifier(schema, TABLE_NAME)

        for label, snap_start, snap_end in windows:
            df[snap_month_col] = snap_start
            df[month_end_col] = snap_end
            cur.execute(
                sql.SQL("DELETE FROM {} WHERE {} = %s;").format(target_ident, sql.Identifier(snap_month_col)),
                (snap_start,),
            )
            deleted = cur.rowcount
            inserted = _copy_df(cur, df, schema)
            total_deleted += deleted
            total_inserted += inserted
            logger.info("Loaded %s (%s -> %s): deleted=%d inserted=%d", label, snap_start.date(), snap_end.date(), deleted, inserted)

        end_ts = datetime.now()
        duration_min = (end_ts - start_ts).total_seconds() / 60.0
        cur.execute(
            sql.SQL(
                'UPDATE {} SET "recordsInserted" = %s, "recordsDeleted" = %s '
                'WHERE "runId" = %s AND "targetTableName" = %s AND "scriptName" = %s;'
            ).format(master_detail_tbl),
            (total_inserted, total_deleted, run_id, TABLE_NAME, script_name),
        )
        if not is_child_run:
            cur.execute(
                sql.SQL(
                    'UPDATE {} SET "status" = %s, "endExtractTime" = %s, "recordsIngested" = %s, "durationExtractMinutes" = %s '
                    'WHERE "runId" = %s;'
                ).format(master_run_tbl),
                ("SUCCESS", end_ts, total_inserted, duration_min, run_id),
            )
        conn.commit()
        logger.info("Sync complete: inserted=%d deleted=%d in %.2f min", total_inserted, total_deleted, duration_min)
    except Exception as exc:
        trace = traceback.format_exc()
        logger.error("Pipeline failed: %s", exc, exc_info=True)
        if conn is not None:
            conn.rollback()
        if run_id is not None and not is_child_run:
            try:
                with psycopg2.connect(**db_cfg) as fail_conn, fail_conn.cursor() as fail_cur:
                    fail_cur.execute(
                        sql.SQL(
                            'UPDATE {} SET "status" = %s, "errorMessage" = %s, "endExtractTime" = NOW() WHERE "runId" = %s;'
                        ).format(sql.Identifier(schema, "masterRun")),
                        ("FAILED", f"[{script_name} FAILED] {trace}"[:1000], run_id),
                    )
                    fail_conn.commit()
            except psycopg2.Error as db_exc:
                logger.warning("Could not record FAILED status in masterRun: %s", db_exc)
        raise
    finally:
        if temp_xlsx.exists():
            temp_xlsx.unlink(missing_ok=True)
        if cur is not None:
            cur.close()
        if conn is not None:
            conn.close()


def _parse_cli(argv: list[str]) -> tuple[str, str, Path, int | None]:
    """Parse both legacy positional orchestrator args and modern --mode flags."""
    if argv and argv[0].isdigit():
        run_id = int(argv[0])
        schema = argv[3] if len(argv) >= 4 else os.getenv("DB_SCHEMA", "staging")
        log_dir = Path(argv[4]) if len(argv) >= 5 else Path(os.getenv("LOG_DIR", "logs"))
        mode = "current" if "--current" in argv else (os.getenv("LEADS_MODE") or "both").strip().lower()
        return mode, schema, log_dir, run_id

    parser = argparse.ArgumentParser(description="Ingest PMK Online Leads Google Sheet into PostgreSQL.")
    parser.add_argument("--mode", choices=VALID_MODES, default=(os.getenv("LEADS_MODE") or "both").strip().lower())
    parser.add_argument("--current", action="store_true", help="Alias for --mode current (legacy compatibility)")
    parser.add_argument("--schema", default=os.getenv("DB_SCHEMA", "staging"))
    parser.add_argument("--log-dir", default=os.getenv("LOG_DIR", "logs"))
    args = parser.parse_args(argv)
    mode = "current" if args.current else args.mode
    return mode, args.schema, Path(args.log_dir), None


def main() -> None:
    load_env()
    mode, schema, log_dir, run_id = _parse_cli(sys.argv[1:])
    try:
        run_ingest(mode=mode, schema=schema, log_dir=log_dir, run_id_arg=run_id)
    except Exception:
        sys.exit(1)


if __name__ == "__main__":
    main()
