"""Configuration, logging, and database/Google Drive helpers for online-leads."""

from __future__ import annotations

from dataclasses import dataclass
import json
import logging
from logging.handlers import RotatingFileHandler
import os
from pathlib import Path
import socket
from urllib.parse import quote_plus

from dotenv import find_dotenv, load_dotenv
import psycopg2

REPO_ROOT = Path(__file__).resolve().parents[1]
DEFAULT_SHEET_ID = "1RD8cl2KD2qqmz-PgUS2WChfftUWrZBkzK6FvthAMZys"
DEFAULT_SHEET_TAB = "THEO_DOI_KH"

_IPV4_PATCHED = False


@dataclass(frozen=True)
class ReportDbContext:
    """Resolved PostgreSQL target metadata for report provenance."""

    env_label: str
    host: str
    port: int
    database: str
    user: str
    schema: str
    is_fallback: bool


def force_ipv4_sockets(timeout_seconds: int = 120) -> None:
    """Force AF_INET resolution to avoid macOS IPv6 auth hangs with Google APIs."""
    global _IPV4_PATCHED
    socket.setdefaulttimeout(timeout_seconds)
    if _IPV4_PATCHED:
        return
    orig_getaddrinfo = socket.getaddrinfo

    def _ipv4_only(*args, **kwargs):
        return [res for res in orig_getaddrinfo(*args, **kwargs) if res[0] == socket.AF_INET]

    socket.getaddrinfo = _ipv4_only
    _IPV4_PATCHED = True


_FORMULA_PREFIXES = ("=", "+", "-", "@", "\t", "\r")


def sanitize_spreadsheet_cell(value: object) -> object:
    """Neutralize OWASP CSV/Excel formula injection on untrusted string cells."""
    if isinstance(value, str) and value.startswith(_FORMULA_PREFIXES):
        return f"'{value}"
    return value


def validate_structured_records(records: list[dict[str, object]], required_fields: tuple[str, ...]) -> list[dict[str, object]]:
    """Validate and sanitize JSON/webhook or sheet-ingested records before persistence."""
    cleaned: list[dict[str, object]] = []
    for idx, row in enumerate(records):
        if not isinstance(row, dict):
            raise ValueError(f"Record {idx} must be a JSON object.")
        missing = [f for f in required_fields if not str(row.get(f, "")).strip()]
        if missing:
            raise ValueError(f"Record {idx} missing required field(s): {', '.join(missing)}")
        cleaned.append({k: sanitize_spreadsheet_cell(v) for k, v in row.items()})
    return cleaned


def load_env(env_file: Path | None = None) -> None:
    """Load environment variables from .env in repo root or nearest parent."""
    target = env_file or (REPO_ROOT / ".env")
    if target.exists():
        load_dotenv(dotenv_path=target, override=True)
        return
    found = find_dotenv(filename=".env", usecwd=True)
    if found:
        load_dotenv(found, override=True)


def get_db_config() -> dict[str, str | int]:
    """Build PostgreSQL connection parameters from DB_CONFIG_JSON or DB_* env vars."""
    raw_json = os.getenv("DB_CONFIG_JSON")
    if raw_json:
        cfg = json.loads(raw_json)
        return {
            "host": str(cfg["host"]),
            "database": str(cfg["database"]),
            "user": str(cfg["user"]),
            "password": str(cfg["password"]),
            "port": int(cfg.get("port", 5432)),
        }

    password = os.getenv("DB_PASSWORD")
    if not password:
        raise RuntimeError("DB_PASSWORD (or DB_CONFIG_JSON) must be set in .env or environment")

    return {
        "host": os.getenv("DB_HOST", "127.0.0.1"),
        "database": os.getenv("DB_NAME", "operations-kiot"),
        "user": os.getenv("DB_USER", "postgres"),
        "password": password,
        "port": int(os.getenv("DB_PORT", "5432")),
    }


def _prefixed_db_config(prefix: str, default_port: int, default_user: str) -> dict[str, str | int] | None:
    password = os.getenv(f"{prefix}_PASSWORD")
    if not password:
        return None
    return {
        "host": os.getenv(f"{prefix}_HOST", "127.0.0.1"),
        "port": int(os.getenv(f"{prefix}_PORT", str(default_port))),
        "database": os.getenv(f"{prefix}_NAME", "operations-kiot"),
        "user": os.getenv(f"{prefix}_USER", default_user),
        "password": password,
        "connect_timeout": 5,
    }


def connect_report_db_with_fallback(
    logger: logging.Logger,
) -> tuple[psycopg2.extensions.connection, ReportDbContext]:
    """Connect to Cloud preProd first; fall back to Local preProd if unreachable."""
    cloud_cfg = _prefixed_db_config("CLOUD_PREPROD", 5434, "pmk_etl_preprod")
    cloud_schema = os.getenv("CLOUD_PREPROD_SCHEMA", "preProd")
    if cloud_cfg is not None:
        try:
            conn = psycopg2.connect(**cloud_cfg)
            ctx = ReportDbContext(
                env_label="Cloud preProd",
                host=str(cloud_cfg["host"]),
                port=int(cloud_cfg["port"]),
                database=str(cloud_cfg["database"]),
                user=str(cloud_cfg["user"]),
                schema=cloud_schema,
                is_fallback=False,
            )
            logger.info("Connected to primary %s (%s:%s/%s)", ctx.env_label, ctx.host, ctx.port, ctx.database)
            return conn, ctx
        except psycopg2.OperationalError as exc:
            logger.warning(
                "Cloud preProd (%s:%s) unreachable (%s); falling back to Local preProd.",
                cloud_cfg["host"],
                cloud_cfg["port"],
                str(exc).strip().splitlines()[0],
            )

    local_cfg = _prefixed_db_config("LOCAL_PREPROD", 5433, "postgres") or get_db_config()
    local_schema = os.getenv("LOCAL_PREPROD_SCHEMA", os.getenv("REPORT_MV_SCHEMA", "preProd"))
    conn = psycopg2.connect(**local_cfg)
    ctx = ReportDbContext(
        env_label="Local preProd [FALLBACK]" if cloud_cfg is not None else "Local preProd",
        host=str(local_cfg["host"]),
        port=int(local_cfg["port"]),
        database=str(local_cfg["database"]),
        user=str(local_cfg["user"]),
        schema=local_schema,
        is_fallback=cloud_cfg is not None,
    )
    logger.info("Connected to %s (%s:%s/%s)", ctx.env_label, ctx.host, ctx.port, ctx.database)
    return conn, ctx


def build_sqlalchemy_url(db_cfg: dict[str, str | int]) -> str:
    """Build an escaped SQLAlchemy PostgreSQL URL."""
    safe_pw = quote_plus(str(db_cfg["password"]))
    return f"postgresql+psycopg2://{db_cfg['user']}:{safe_pw}@{db_cfg['host']}:{db_cfg['port']}/{db_cfg['database']}"


def setup_logger(name: str, log_dir: Path, filename: str) -> logging.Logger:
    """Configure console + rotating file logger without duplicate handlers."""
    log_dir.mkdir(parents=True, exist_ok=True)
    logger = logging.getLogger(name)
    logger.setLevel(logging.INFO)
    if logger.handlers:
        return logger

    formatter = logging.Formatter("[%(asctime)s] [%(levelname)s] %(message)s", datefmt="%Y-%m-%d %H:%M:%S")
    stream_h = logging.StreamHandler()
    stream_h.setFormatter(formatter)
    logger.addHandler(stream_h)

    file_h = RotatingFileHandler(
        filename=log_dir / filename,
        maxBytes=5 * 1024 * 1024,
        backupCount=3,
        encoding="utf-8",
    )
    file_h.setFormatter(formatter)
    logger.addHandler(file_h)
    return logger
