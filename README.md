# PMK Online Leads ETL & Sales Report

Standalone domain repository for ingesting the Online Leads Google Sheet (`THEO_DOI_KH`) into PostgreSQL (`customerLeadsImport`) and exporting the converted leads (`07%`) sales report from `mvSalesReturnsDetail`.

## Structure
- `src/config.py` — `.env` loading, IPv4 socket workaround for macOS Google auth, DB/logging helpers
- `src/ingestOnlineLeadsGsheet.py` — Google Sheet export -> cleanup -> schema evolution -> `COPY` snapshot load (`current` / `previous` / `both`)
- `src/exportOnlineLeadsReport.py` — Executes the converted-leads SQL report and writes a `PMK_THEME` Excel workbook
- `sql/reports/online_leads_converted_sales.sql` — Governed SQL report with fixed month-end boundary (`<=`), `FULL OUTER JOIN` for returns-only months, and `snapshot_month` scoping
- `tests/test_online_leads.py` — Unit tests for snapshot windows, dataframe cleanup, numeric sanitization, and SQL builder

## Setup
```bash
cp .env.example .env
# Populate DB_PASSWORD and GOOGLE_SERVICE_ACCOUNT_JSON in .env
make check
```

## Commands
- `make check` — Run `ruff`, `py_compile`, and unit tests
- `make ingest` — Run the Google Sheet -> PostgreSQL snapshot load (`LEADS_MODE=both` by default)
- `python3 -m src.ingestOnlineLeadsGsheet --mode current` — Load current month snapshot only
- `make report` — Export converted Online Leads sales to Excel (`--year-month YYYY-MM` optional)
- `make run` — Run `ingest` followed by `report` in one command
