"""
db_query.py
Safe execution layer for ad-hoc report queries against GMNO_RNA.

Intended use: an agent (human or LLM) writes a SELECT statement to answer a
free-form request (e.g. "top 20 worst sites by availability"), and runs it
through `run_query()` rather than against the DB directly. This enforces:

  - read-only DB role (rna_reader has SELECT only — no write access exists
    even if a check below is wrong)
  - single statement, SELECT/WITH only (no DDL/DML, no stacked queries)
  - automatic LIMIT cap if the query doesn't specify one
  - a statement timeout so a bad aggregation can't hang
  - every query is logged to query_log.txt for audit

Usage:
    python db_query.py "SELECT cell_id, date, kpi_value FROM fact_performance LIMIT 5"
"""
import re
import sys
from datetime import datetime
from pathlib import Path

import pandas as pd
import psycopg2
import yaml

# db_query.py -> query/ -> mno_rna_pipeline/ -> src/ -> repo root (4 levels up)
REPO_ROOT = Path(__file__).resolve().parents[3]
CONFIG = REPO_ROOT / "config" / "config.yaml"
LOG_FILE = REPO_ROOT / "query_log.txt"

DEFAULT_LIMIT = 50_000
STATEMENT_TIMEOUT_MS = 30_000

_FORBIDDEN = re.compile(
    r"\b(INSERT|UPDATE|DELETE|DROP|ALTER|TRUNCATE|GRANT|REVOKE|CREATE|"
    r"EXEC|EXECUTE|CALL|COPY|VACUUM|REINDEX)\b",
    re.IGNORECASE,
)
_LIMIT_RE = re.compile(r"\bLIMIT\s+\d+\b", re.IGNORECASE)


class UnsafeQueryError(ValueError):
    pass


def load_config() -> dict:
    with open(CONFIG) as f:
        return yaml.safe_load(f)


def validate_select(sql: str) -> str:
    """Raise UnsafeQueryError if sql isn't a single safe SELECT/WITH statement.
    Returns the sql with a LIMIT appended if it didn't already have one."""
    stripped = sql.strip().rstrip(";").strip()

    if not stripped:
        raise UnsafeQueryError("Empty query.")

    # Reject stacked statements
    if ";" in stripped:
        raise UnsafeQueryError("Multiple statements are not allowed.")

    first_word = stripped.split(None, 1)[0].upper()
    if first_word not in ("SELECT", "WITH"):
        raise UnsafeQueryError(
            f"Only SELECT/WITH queries are allowed (got statement starting with '{first_word}')."
        )

    if _FORBIDDEN.search(stripped):
        raise UnsafeQueryError("Query contains a forbidden keyword (write/DDL operation).")

    if not _LIMIT_RE.search(stripped):
        stripped += f" LIMIT {DEFAULT_LIMIT}"

    return stripped


def _log(prompt_or_sql: str, sql: str, row_count: int, error: str | None) -> None:
    with open(LOG_FILE, "a", encoding="utf-8") as f:
        f.write(f"--- {datetime.now().isoformat()} ---\n")
        f.write(f"SQL: {sql}\n")
        if error:
            f.write(f"ERROR: {error}\n")
        else:
            f.write(f"ROWS: {row_count}\n")
        f.write("\n")


def run_query(sql: str, cfg: dict | None = None) -> pd.DataFrame:
    """Validate and execute a read-only SQL query, returning a DataFrame."""
    safe_sql = validate_select(sql)
    cfg = cfg or load_config()
    db = cfg["database_readonly"]

    conn = psycopg2.connect(
        host=db["host"], port=db["port"], dbname=db["name"],
        user=db["user"], password=db["password"],
    )
    try:
        with conn.cursor() as cur:
            cur.execute(f"SET statement_timeout = {STATEMENT_TIMEOUT_MS}")
            cur.execute(safe_sql)
            columns = [desc[0] for desc in cur.description]
            df = pd.DataFrame(cur.fetchall(), columns=columns)
        _log(sql, safe_sql, len(df), None)
        return df
    except Exception as e:
        _log(sql, safe_sql, 0, str(e))
        raise
    finally:
        conn.close()


def main() -> None:
    if len(sys.argv) < 2:
        sys.exit('usage: python db_query.py "SELECT ..."')
    sql = sys.argv[1]
    df = run_query(sql)
    print(df.to_string(index=False))
    print(f"\n{len(df)} rows")


if __name__ == "__main__":
    main()
