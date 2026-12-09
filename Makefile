PYTHON ?= $(shell test -x .venv/bin/python && echo .venv/bin/python || echo python3)
RUFF ?= $(shell command -v ruff 2>/dev/null || echo ../data-platform/ingestion/pmk_dw_preprod/.venv/bin/ruff)

.PHONY: lint test check sync-skills ingest report run all local-ingest local-report local-run

lint:
	"$(RUFF)" check --config ruff.toml src tests
	"$(PYTHON)" -m py_compile src/*.py tests/*.py

test:
	"$(PYTHON)" -m unittest discover -s tests -v

check: lint test

ingest:
	"$(PYTHON)" -m src.ingestOnlineLeadsGsheet

report:
	"$(PYTHON)" -m src.exportOnlineLeadsReport

report-send:
	"$(PYTHON)" -m src.exportOnlineLeadsReport --send-email

run: ingest report

all: run

# Explicit local-* aliases (ingest targets local DB_SCHEMA; report tries Cloud preProd -> fallback Local preProd)
local-ingest: ingest
local-report: report
local-report-send: report-send
local-run: run

sync-skills:
	"$(PYTHON)" "../../../../scripts/syncSkills.py" --dest .agents/skills --skills project-discovery python-engineering sql-engineering safe-database-change data-pipeline-analysis contract-and-integration-testing excel-reporting
	"$(PYTHON)" "../../../../scripts/syncSkills.py" --dest .agents/skills --skills project-discovery python-engineering sql-engineering safe-database-change data-pipeline-analysis contract-and-integration-testing excel-reporting --check
