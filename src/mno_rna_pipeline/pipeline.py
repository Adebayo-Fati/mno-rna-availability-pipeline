"""
GENERIC MNO RNA Daily Pipeline
-------------------------------
Single entry point for DB bootstrap, daily data load, and daily cell status
recompute. Run once to create the DB/tables, then run daily to ingest n-1
availability data and refresh every cell's status.

Schema: star schema — dim_geography -> dim_site -> dim_cell, plus dim_rna and a
long-format fact_performance table (one row per cell/date/RNA metric). New
metrics are added as dim_rna rows, not schema migrations.

dim_cell.status is recomputed from scratch on every run in one set-based
UPDATE (precedence, first match wins): COW cells/sites -> 'COW' if reporting
else 'Locked'; anything else that reported -> 'On Air'; sites in the SLU
lock workbook or the legacy locked-sites workbook -> 'Locked'; remaining ->
'Not Reporting'. The displayed value ('B'/'NR'/real number) is derived from
status at report-build time — fact_performance.rna_value stays numeric.

4G is a special case (user's rule, added 2026-07-29, narrowed 2026-08-05,
refined 2026-08-06): its own reported value isn't trusted on its own. A 4G
cell whose ID is in the SLU workbook's cell_id_terminal column is
force-Locked regardless of reporting; otherwise, if its site has at least
one 2G/3G cell, none of them are on-air that day, AND the site is on the
lock list, the 4G cell inherits 'Locked' instead of its own value — UNLESS
the 4G cell's own value that day is >= 99.9, which is trusted and reported
instead. A site whose 2G/3G cells are merely Not Reporting (not on the
lock list) no longer forces anything — its 4G cells fall through to the
normal rule. Sites with NO 2G/3G cells at all (4G-only sites) are
naturally exempt — their 4G cells always use the normal
reported/locked/not-reporting rule, same as any other technology. See
update_cell_status's docstring for the full precedence order.

All Excel reading goes through python-calamine (Rust-based, ~10x faster than
openpyxl/pyxlsb and reads .xlsx/.xlsm/.xlsb uniformly). Daily facts are bulk
COPY-staged into a temp table, then registered/inserted set-based in SQL.

Usage:
    python pipeline.py [--config path/to/config.yaml] [--reload] [--skip-ca] [--skip-cr]
"""

import argparse
import io
import logging
import re
import sys
from datetime import date, datetime, timedelta
from pathlib import Path
from typing import Optional

import psycopg2
from psycopg2.extensions import ISOLATION_LEVEL_AUTOCOMMIT
from psycopg2.extras import execute_values
from openpyxl.utils import column_index_from_string
from python_calamine import CalamineWorkbook
import yaml

# ── Logging ───────────────────────────────────────────────────────────────────
logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(message)s",
    handlers=[logging.StreamHandler(sys.stdout)],
)
log = logging.getLogger(__name__)

# ── DDL ───────────────────────────────────────────────────────────────────────
DDL_GEOGRAPHY = """
CREATE TABLE IF NOT EXISTS dim_geography (
    geography_id SERIAL PRIMARY KEY,
    region       VARCHAR(100),
    zone         VARCHAR(100),
    sub_zone     VARCHAR(100),
    state        VARCHAR(100) NOT NULL,
    lga          VARCHAR(100),
    city         VARCHAR(100)
);
"""

# Expression index (not a plain UNIQUE constraint) because NULL != NULL in a
# normal UNIQUE constraint — this would let duplicate geography rows through
# whenever region/zone/sub_zone/lga/city are missing for a state.
DDL_GEOGRAPHY_UNIQUE_IDX = """
CREATE UNIQUE INDEX IF NOT EXISTS uq_geography_key ON dim_geography (
    COALESCE(region, ''), COALESCE(zone, ''), COALESCE(sub_zone, ''),
    state, COALESCE(lga, ''), COALESCE(city, '')
);
"""

DDL_SITE = """
CREATE TABLE IF NOT EXISTS dim_site (
    site_id       VARCHAR(50) PRIMARY KEY,
    geography_id  INT REFERENCES dim_geography(geography_id) ON DELETE RESTRICT,
    site_owner    VARCHAR(100),
    ihs_managed   VARCHAR(100),
    site_type     VARCHAR(50),
    town_cat      VARCHAR(50),
    rto           VARCHAR(100),
    ceo_ncc_site  VARCHAR(100),
    updated_at    TIMESTAMP DEFAULT NOW()
);
"""

DDL_CELL = """
CREATE TABLE IF NOT EXISTS dim_cell (
    cell_id          VARCHAR(50) PRIMARY KEY,
    site_id          VARCHAR(50) REFERENCES dim_site(site_id) ON DELETE RESTRICT,
    technology       VARCHAR(10) NOT NULL CHECK (technology IN ('2G','3G','4G','5G')),
    vendor           VARCHAR(50),
    sub_vendor       VARCHAR(50),
    controller_name  VARCHAR(50),
    controller_type  VARCHAR(20),
    classification   VARCHAR(20),
    tech_type_config VARCHAR(50),
    status           VARCHAR(50),
    swap_date        DATE,
    in_ca_sheet      BOOLEAN NOT NULL DEFAULT FALSE,
    updated_at       TIMESTAMP DEFAULT NOW()
);
"""

# dim_cell existed before in_ca_sheet was introduced — CREATE TABLE IF NOT
# EXISTS won't add it to an already-created table, so bootstrap() runs this
# separately. True = the cell is listed on one of the "N CA" sheets (2G CA/
# 3G CA/4G CA/5G CA); False = it only ever appeared on the TCA sheet or was
# auto-registered from raw availability data with no CA-sheet entry at all.
# Report aggregates (trend/summary/geo_trend) filter on this so "Global RNA"
# means the same population of cells the CA sheets themselves show.
DDL_CELL_MIGRATE_IN_CA_SHEET = """
ALTER TABLE dim_cell ADD COLUMN IF NOT EXISTS in_ca_sheet BOOLEAN NOT NULL DEFAULT FALSE;
"""

DDL_RNA = """
CREATE TABLE IF NOT EXISTS dim_rna (
    rna_id                   SERIAL PRIMARY KEY,
    rna_code                 VARCHAR(30) UNIQUE NOT NULL,
    rna_name                 VARCHAR(100) NOT NULL,
    unit                     VARCHAR(20),
    applicable_technologies  VARCHAR(10)[]
);
"""

DDL_FACT = """
CREATE TABLE IF NOT EXISTS fact_performance (
    id         BIGSERIAL PRIMARY KEY,
    cell_id    VARCHAR(50) NOT NULL REFERENCES dim_cell(cell_id) ON DELETE RESTRICT,
    date       DATE NOT NULL,
    rna_id     INT NOT NULL REFERENCES dim_rna(rna_id),
    rna_value  NUMERIC(14,4),
    UNIQUE (cell_id, date, rna_id)
);
"""

DDL_INDEXES = [
    # fact_performance — primary query axes
    "CREATE INDEX IF NOT EXISTS idx_fact_date      ON fact_performance (date)",
    "CREATE INDEX IF NOT EXISTS idx_fact_rna_date  ON fact_performance (rna_id, date)",
    "CREATE INDEX IF NOT EXISTS idx_fact_cell_date ON fact_performance (cell_id, date)",

    # dim_cell — filters used in every RNA report
    "CREATE INDEX IF NOT EXISTS idx_cell_site_id    ON dim_cell (site_id)",
    "CREATE INDEX IF NOT EXISTS idx_cell_technology ON dim_cell (technology)",
    "CREATE INDEX IF NOT EXISTS idx_cell_vendor     ON dim_cell (vendor)",
    "CREATE INDEX IF NOT EXISTS idx_cell_status     ON dim_cell (status)",
    "CREATE INDEX IF NOT EXISTS idx_cell_vendor_tech ON dim_cell (vendor, technology)",

    # dim_site
    "CREATE INDEX IF NOT EXISTS idx_site_geography_id ON dim_site (geography_id)",
    "CREATE INDEX IF NOT EXISTS idx_site_owner        ON dim_site (site_owner)",
    "CREATE INDEX IF NOT EXISTS idx_site_rto          ON dim_site (rto)",

    # dim_geography
    "CREATE INDEX IF NOT EXISTS idx_geo_state  ON dim_geography (state)",
    "CREATE INDEX IF NOT EXISTS idx_geo_region ON dim_geography (region)",
    "CREATE INDEX IF NOT EXISTS idx_geo_zone   ON dim_geography (zone)",
]

# Seed RNA metric catalog. Add a row here (no migration needed) whenever a new
# metric is introduced — e.g. throughput, RRC success rate, PRB utilization.
RNA_SEED = [
    ("AVAILABILITY",      "Cell Daily Availability",                 "%", ["2G", "3G", "4G", "5G"]),
    ("TCA_BAND_1",        "2G Time Band 1 Availability",             "%", ["2G"]),
    ("TCA_BAND_2",        "2G Time Band 2 Availability",             "%", ["2G"]),
    ("TCA_BAND_3",        "2G Time Band 3 Availability",             "%", ["2G"]),
    ("TCA_AVAILABILITY",  "2G Time-Banded Average Availability",     "%", ["2G"]),
]

# ── Helpers ───────────────────────────────────────────────────────────────────
_VENDOR_CANONICAL = {
    "zte":    "ZTE",
    "huawei": "Huawei",
    "nokia":  "Nokia",
}

CONTROLLER_TYPE_BY_TECH = {
    "2G": "BSC",
    "3G": "RNC",
    "4G": "eNodeB",
    "5G": "gNodeB",
}

GEO_FIELDS = ("region", "zone", "sub_zone", "state", "lga", "city")
SITE_FIELDS = ("site_owner", "ihs_managed", "site_type", "town_cat", "rto", "ceo_ncc_site")

SLU_SITE_COLUMN_HEADER = "Site ID (Hub Site)(Lock Request)"
LEGACY_SITE_COLUMN_HEADER = "Site ID"
SLU_TERMINAL_COLUMN_HEADER = "cell_id_terminal"


def normalize_vendor(value: Optional[str]) -> Optional[str]:
    if not value:
        return value
    return _VENDOR_CANONICAL.get(value.strip().lower(), value.strip())


def load_config(path: Path) -> dict:
    """Load config.yaml and resolve every entry in `paths` to an absolute path.
    Relative entries are anchored at the repo root (one level above this
    file's directory: config/config.yaml -> repo root), so the whole
    repo stays portable across machines. Absolute entries are kept as-is,
    as an explicit override."""
    with open(path, "r") as f:
        cfg = yaml.safe_load(f)

    root = Path(path).resolve().parents[1]
    for key, value in (cfg.get("paths") or {}).items():
        p = Path(value)
        cfg["paths"][key] = str(p if p.is_absolute() else root / p)
    return cfg


def col_idx(letter: Optional[str]) -> Optional[int]:
    """Excel column letter → 0-based index. Returns None for null."""
    if not letter:
        return None
    return column_index_from_string(str(letter)) - 1


def derive_site_id(cell_id: str) -> str:
    """Strip trailing sector suffix — keeps leading letters + digits only.
    e.g. LG3391RA → LG3391,  AB0159N → AB0159,  SK0001DA → SK0001
    """
    m = re.match(r'^([A-Z]+\d+)', str(cell_id).upper().strip())
    return m.group(1) if m else str(cell_id).strip()


def to_float(value) -> Optional[float]:
    try:
        return float(value)
    except (TypeError, ValueError):
        return None


def to_date(value) -> Optional[date]:
    """Coerce datetime / Excel serial / date-string to Python date."""
    if value is None:
        return None
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    if isinstance(value, (int, float)):
        # Guard: only treat as Excel serial if in a plausible date range
        # ~40000 = 2009-07-06, ~60000 = 2064-02-21 — anything outside is a non-date integer
        if 40000 <= value <= 60000:
            try:
                return (datetime(1899, 12, 30) + timedelta(days=int(value))).date()
            except (ValueError, OverflowError):
                return None
        return None
    if isinstance(value, str):
        for fmt in ("%Y-%m-%d %H:%M:%S", "%Y-%m-%d", "%d/%m/%Y", "%m/%d/%Y"):
            try:
                return datetime.strptime(value.strip(), fmt).date()
            except ValueError:
                continue
    return None


def clean_str(value) -> Optional[str]:
    if value is None:
        return None
    if isinstance(value, float) and value.is_integer():
        value = int(value)  # float-typed ID cells must not become '123.0'
    s = str(value).strip()
    return s if s else None


def clean_id(value) -> Optional[str]:
    """clean_str + uppercase, for cell_id/site_id specifically (never for
    other text fields like vendor/region, which must keep their real case).
    dim_cell.cell_id is a case-sensitive PK — a cell whose CA-sheet casing
    ('Dl0760DA') doesn't exactly match its raw-workbook casing ('DL0760DA')
    otherwise silently becomes TWO separate DB rows: the CA-sourced one never
    receives fact data (permanently 'Not Reporting'), the raw-sourced one is
    invisible to every report aggregate. Found 2026-07-28: 18 cells across 6
    sites (all 4G) broken this way. Every cell_id/site_id extraction site
    must use this, not clean_str."""
    s = clean_str(value)
    return s.upper() if s else s


def sheet_rows(wb: CalamineWorkbook, name: str) -> list:
    """Full sheet as list of row-value lists, header included. skip_empty_area
    is off so column indices stay absolute (A=0) even with leading blanks."""
    return wb.get_sheet_by_name(name).to_python(skip_empty_area=False)


def extract_run_date(rows: list) -> Optional[date]:
    """Detect the data date from the first parseable date in sheet rows 2-3."""
    for row in rows[1:3]:
        for val in row:
            d = to_date(val)
            if d and d.year > 2000:
                return d
    return None


# ── Bootstrap ─────────────────────────────────────────────────────────────────
def _ensure_readonly_role(cfg: dict, rna_conn) -> None:
    """Create/update the rna_reader role used by db_query.py for ad-hoc report
    queries. SELECT-only, no write access — so a bad generated query can't
    damage the data this pipeline loads."""
    ro = cfg.get("database_readonly")
    if not ro:
        log.warning("  No 'database_readonly' config — skipping read-only role setup.")
        return

    with rna_conn.cursor() as cur:
        cur.execute("SELECT 1 FROM pg_roles WHERE rolname = %s", (ro["user"],))
        if cur.fetchone():
            cur.execute(f'ALTER ROLE "{ro["user"]}" WITH PASSWORD %s', (ro["password"],))
        else:
            cur.execute(f'CREATE ROLE "{ro["user"]}" LOGIN PASSWORD %s', (ro["password"],))
        cur.execute(f'GRANT CONNECT ON DATABASE "{cfg["database"]["name"]}" TO "{ro["user"]}"')
        cur.execute(f'GRANT USAGE ON SCHEMA public TO "{ro["user"]}"')
        cur.execute(f'GRANT SELECT ON ALL TABLES IN SCHEMA public TO "{ro["user"]}"')
        cur.execute(f'ALTER DEFAULT PRIVILEGES IN SCHEMA public GRANT SELECT ON TABLES TO "{ro["user"]}"')
    log.info(f"  Read-only role '{ro['user']}' ready.")


def _seed_rna_catalog(conn) -> None:
    with conn.cursor() as cur:
        execute_values(
            cur,
            """
            INSERT INTO dim_rna (rna_code, rna_name, unit, applicable_technologies)
            VALUES %s
            ON CONFLICT (rna_code) DO NOTHING
            """,
            RNA_SEED,
        )
    conn.commit()


def bootstrap(cfg: dict) -> None:
    db = cfg["database"]

    log.info("Step 1/5 — Bootstrapping database...")

    # Connect to postgres system DB to create GMNO_RNA if missing
    sys_conn = psycopg2.connect(
        host=db["host"], port=db["port"],
        dbname="postgres", user=db["user"], password=db["password"],
    )
    sys_conn.set_isolation_level(ISOLATION_LEVEL_AUTOCOMMIT)
    with sys_conn.cursor() as cur:
        cur.execute("SELECT 1 FROM pg_database WHERE datname = %s", (db["name"],))
        if cur.fetchone():
            log.info(f"  Database '{db['name']}' already exists — skipping creation.")
        else:
            cur.execute(f'CREATE DATABASE "{db["name"]}"')
            log.info(f"  Database '{db['name']}' created.")
    sys_conn.close()

    # Connect to GMNO_RNA, create tables and indexes (dependency order matters
    # for FKs: geography -> site -> cell, rna standalone, fact depends on cell+rna)
    rna_conn = psycopg2.connect(
        host=db["host"], port=db["port"],
        dbname=db["name"], user=db["user"], password=db["password"],
    )
    with rna_conn:
        with rna_conn.cursor() as cur:
            cur.execute(DDL_GEOGRAPHY)
            cur.execute(DDL_GEOGRAPHY_UNIQUE_IDX)
            cur.execute(DDL_SITE)
            cur.execute(DDL_CELL)
            cur.execute(DDL_CELL_MIGRATE_IN_CA_SHEET)
            cur.execute(DDL_RNA)
            cur.execute(DDL_FACT)
            for idx_sql in DDL_INDEXES:
                cur.execute(idx_sql)
        log.info("  Tables and indexes ready.")
        _seed_rna_catalog(rna_conn)
        _ensure_readonly_role(cfg, rna_conn)
    rna_conn.close()


def get_connection(cfg: dict):
    db = cfg["database"]
    return psycopg2.connect(
        host=db["host"], port=db["port"],
        dbname=db["name"], user=db["user"], password=db["password"],
    )


def get_readonly_connection(cfg: dict):
    """SELECT-only connection used by the report/trend builders and ad-hoc queries."""
    db = cfg["database_readonly"]
    return psycopg2.connect(
        host=db["host"], port=db["port"],
        dbname=db["name"], user=db["user"], password=db["password"],
    )


# ── Cell/Site/Geography Loader (report workbook → dim_geography/dim_site/dim_cell) ─
def _parse_ca_sheet(rows, col_map: dict, technology: str, in_ca_sheet: bool = True) -> list[dict]:
    """rows: iterable of row-value lists/tuples (header already skipped).
    in_ca_sheet: False for the TCA sheet — it shares dim_cell with the real
    "N CA" sheets but isn't one, so cells found only there shouldn't count
    as part of the CA-sheet population report aggregates filter on."""
    records = []
    for row in rows:
        cell_id = clean_id(row[col_map["cell_id"]]) if col_map["cell_id"] < len(row) else None
        if not cell_id or cell_id in ("0", "CELL ID"):
            continue
        site_raw = row[col_map["site_id"]] if col_map.get("site_id") is not None and col_map["site_id"] < len(row) else None
        site_id = clean_id(site_raw) or derive_site_id(cell_id)

        swap_raw = row[col_map["swap_date"]] if col_map.get("swap_date") is not None and col_map["swap_date"] < len(row) else None

        def get(key):
            idx = col_map.get(key)
            if idx is None or idx >= len(row):
                return None
            return clean_str(row[idx])

        records.append({
            "cell_id":          cell_id,
            "site_id":          site_id,
            "technology":       technology,
            "vendor":           normalize_vendor(get("vendor")),
            "controller":       get("controller"),
            "status":           get("status"),
            "classification":   get("classification"),
            "town_cat":         get("town_cat"),
            "site_owner":       get("site_owner"),
            "sub_vendor":       get("sub_vendor"),
            "city":             get("city"),
            "lga":              get("lga"),
            "state":            get("state"),
            "region":           get("region"),
            "zone":             get("zone"),
            "sub_zone":         get("sub_zone"),
            "tech_type_config": get("tech_type_config"),
            "swap_date":        to_date(swap_raw),
            "ceo_ncc_site":     get("ceo_ncc_site"),
            "site_type":        get("site_type"),
            "rto":              get("rto"),
            "ihs_managed":      get("ihs_managed"),
            "in_ca_sheet":      in_ca_sheet,
        })
    return records


def _upsert_geography(all_records: list[dict], conn) -> dict[str, Optional[int]]:
    """Consolidate geography attributes per site (coalescing across CA sheets
    that don't all carry the same columns), upsert distinct geography rows,
    and return {site_id: geography_id}."""
    site_geo: dict[str, dict] = {}
    for r in all_records:
        g = site_geo.setdefault(r["site_id"], {f: None for f in GEO_FIELDS})
        for f in GEO_FIELDS:
            if g[f] is None and r.get(f) is not None:
                g[f] = r[f]

    # A geography row requires a state; sites with no resolvable state get NULL geography_id
    distinct_geo = {
        tuple(g[f] for f in GEO_FIELDS)
        for g in site_geo.values()
        if g["state"] is not None
    }

    geo_id_map: dict[tuple, int] = {}
    if distinct_geo:
        upsert_sql = """
            INSERT INTO dim_geography (region, zone, sub_zone, state, lga, city)
            VALUES %s
            ON CONFLICT (COALESCE(region,''), COALESCE(zone,''), COALESCE(sub_zone,''), state, COALESCE(lga,''), COALESCE(city,''))
            DO UPDATE SET state = EXCLUDED.state
            RETURNING geography_id, region, zone, sub_zone, state, lga, city
        """
        with conn.cursor() as cur:
            results = execute_values(cur, upsert_sql, list(distinct_geo), fetch=True, page_size=5000)
        for gid, region, zone, sub_zone, state, lga, city in results:
            geo_id_map[(region, zone, sub_zone, state, lga, city)] = gid
        conn.commit()

    return {
        site_id: geo_id_map.get(tuple(g[f] for f in GEO_FIELDS))
        for site_id, g in site_geo.items()
    }


def _upsert_sites(all_records: list[dict], site_geography_id: dict, conn) -> None:
    """Consolidate site-level attributes per site_id (coalescing across CA
    sheets) and upsert into dim_site."""
    site_attrs: dict[str, dict] = {}
    for r in all_records:
        s = site_attrs.setdefault(r["site_id"], {f: None for f in SITE_FIELDS})
        for f in SITE_FIELDS:
            if s[f] is None and r.get(f) is not None:
                s[f] = r[f]

    upsert_sql = """
        INSERT INTO dim_site (
            site_id, geography_id, site_owner, ihs_managed, site_type, town_cat, rto, ceo_ncc_site, updated_at
        ) VALUES %s
        ON CONFLICT (site_id) DO UPDATE SET
            geography_id = EXCLUDED.geography_id,
            site_owner   = EXCLUDED.site_owner,
            ihs_managed  = EXCLUDED.ihs_managed,
            site_type    = EXCLUDED.site_type,
            town_cat     = EXCLUDED.town_cat,
            rto          = EXCLUDED.rto,
            ceo_ncc_site = EXCLUDED.ceo_ncc_site,
            updated_at   = NOW()
    """
    values = [
        (
            site_id, site_geography_id.get(site_id),
            s["site_owner"], s["ihs_managed"], s["site_type"], s["town_cat"], s["rto"], s["ceo_ncc_site"],
            datetime.now(),
        )
        for site_id, s in site_attrs.items()
    ]

    with conn.cursor() as cur:
        execute_values(cur, upsert_sql, values, page_size=5000)
    conn.commit()


def load_cells(cfg: dict, conn) -> dict:
    """Read all CA sheets, upsert into dim_geography/dim_site/dim_cell.
    Returns {cell_id: vendor} map."""
    path = cfg["paths"]["report_workbook"]
    log.info(f"Step 2/5 — Loading cells from: {Path(path).name}")

    ca_maps = cfg["ca_sheet_mappings"]
    all_records: list[dict] = []

    wb = CalamineWorkbook.from_path(str(path))
    available = set(wb.sheet_names)
    for sheet_name, col_map in ca_maps.items():
        if sheet_name not in available:
            log.warning(f"  Sheet '{sheet_name}' not found — skipping.")
            continue
        rows = sheet_rows(wb, sheet_name)
        records = _parse_ca_sheet(iter(rows[1:]), col_map, col_map["technology"], in_ca_sheet=(sheet_name != "TCA"))
        log.info(f"  {sheet_name}: {len(records):,} cells parsed.")
        all_records.extend(records)

    # Geography and site are consolidated across ALL rows for a given site_id
    # (different CA sheets carry different subsets of site/geography columns).
    site_geography_id = _upsert_geography(all_records, conn)
    _upsert_sites(all_records, site_geography_id, conn)
    log.info(f"  Sites upserted: {len(site_geography_id):,}")

    # Cells: deduplicate by cell_id — first occurrence wins (2G CA before TCA)
    seen: dict[str, dict] = {}
    for r in all_records:
        if r["cell_id"] not in seen:
            seen[r["cell_id"]] = r
    deduped = list(seen.values())
    log.info(f"  Unique cells to upsert: {len(deduped):,}")

    upsert_sql = """
        INSERT INTO dim_cell (
            cell_id, site_id, technology, vendor, sub_vendor,
            controller_name, controller_type, classification,
            tech_type_config, status, swap_date, in_ca_sheet, updated_at
        ) VALUES %s
        ON CONFLICT (cell_id) DO UPDATE SET
            site_id          = EXCLUDED.site_id,
            technology       = EXCLUDED.technology,
            vendor           = EXCLUDED.vendor,
            sub_vendor       = EXCLUDED.sub_vendor,
            controller_name  = EXCLUDED.controller_name,
            controller_type  = EXCLUDED.controller_type,
            classification   = EXCLUDED.classification,
            tech_type_config = EXCLUDED.tech_type_config,
            status           = EXCLUDED.status,
            swap_date        = EXCLUDED.swap_date,
            in_ca_sheet      = EXCLUDED.in_ca_sheet,
            updated_at       = NOW()
    """

    values = [
        (
            r["cell_id"], r["site_id"], r["technology"], r["vendor"], r["sub_vendor"],
            r["controller"], CONTROLLER_TYPE_BY_TECH.get(r["technology"]),
            r["classification"], r["tech_type_config"], r["status"], r["swap_date"],
            r["in_ca_sheet"], datetime.now(),
        )
        for r in deduped
    ]
    with conn.cursor() as cur:
        execute_values(cur, upsert_sql, values, page_size=5000)
    conn.commit()
    log.info("  Cells upserted successfully.")

    # The upsert above only ever SETS in_ca_sheet — it only touches cells found
    # in THIS run's CA-sheet parse, so a cell that was in_ca_sheet=TRUE from an
    # earlier run but has since been removed from the Template's CA sheets is
    # never touched again and stays stuck at TRUE forever. Confirmed 2026-08-04:
    # EB0472A-C / EN0905A-C (2G) carried a stale TRUE, weren't on the live 2G CA
    # sheet at all, and silently dragged the "Global RNA - 2G" trend row down by
    # ~0.009 points (poor-performing cells counted that shouldn't have been).
    # Reset anything not seen as in_ca_sheet in this run.
    current_in_ca_sheet_ids = [r["cell_id"] for r in deduped if r["in_ca_sheet"]]
    with conn.cursor() as cur:
        cur.execute(
            "UPDATE dim_cell SET in_ca_sheet = FALSE, updated_at = NOW() "
            "WHERE in_ca_sheet AND NOT (cell_id = ANY(%s))",
            (current_in_ca_sheet_ids,),
        )
        stale = cur.rowcount
    conn.commit()
    if stale:
        log.info(f"  {stale:,} cell(s) no longer on any CA sheet — in_ca_sheet reset to FALSE.")

    # Return vendor lookup for TCA records
    return {r["cell_id"]: r["vendor"] for r in deduped if r["vendor"]}


# ── Daily Performance Loader (raw workbook → fact_performance) ─────────────────
def _validate_header(sheet_name: str, header_row: tuple, idx: int, expected: Optional[str]) -> None:
    """Warn if actual header doesn't match expected — never crash."""
    if expected is None or idx is None:
        return
    actual = header_row[idx] if idx < len(header_row) else None
    if actual != expected:
        log.warning(
            f"  [{sheet_name}] header mismatch col idx {idx}: "
            f"expected '{expected}', got '{actual}' — reading by position anyway."
        )


def _parse_raw_sheet(sheet_name: str, rows: list, sheet_cfg: dict, run_date: Optional[date]) -> list[dict]:
    site_idx  = col_idx(sheet_cfg.get("site_col"))
    cell_idx  = col_idx(sheet_cfg["cell_col"])
    avail_idx = col_idx(sheet_cfg["avail_col"])
    technology = sheet_cfg["technology"]
    vendor     = normalize_vendor(sheet_cfg["vendor"])
    rna_code   = sheet_cfg.get("rna_code", "AVAILABILITY")

    # Validate headers
    header_row = tuple(rows[0]) if rows else ()
    _validate_header(sheet_name, header_row, cell_idx,  sheet_cfg.get("cell_header"))
    _validate_header(sheet_name, header_row, avail_idx, sheet_cfg.get("avail_header"))
    if site_idx is not None:
        _validate_header(sheet_name, header_row, site_idx, sheet_cfg.get("site_header"))

    records = []
    skipped = 0

    for row in rows[1:]:
        if not any(v not in (None, "") for v in row):
            continue

        cell_id = clean_id(row[cell_idx]) if cell_idx < len(row) else None
        if not cell_id or cell_id == "0":
            continue

        # Availability — non-numeric values (e.g. 'B') stored as NULL, row kept
        avail_raw = row[avail_idx] if avail_idx < len(row) else None
        if avail_raw == "":
            avail_raw = None  # calamine empty cell
        avail = to_float(avail_raw)
        if avail is None and avail_raw is not None:
            log.debug(f"  [{sheet_name}] Non-numeric value for {cell_id}: {avail_raw!r} — storing NULL.")
            skipped += 1

        # Date — use run_date detected from workbook; fallback: scan this row
        row_date = run_date
        if row_date is None:
            for val in row:
                d = to_date(val)
                if d and d.year > 2000:
                    row_date = d
                    break

        records.append({
            "cell_id":    cell_id,
            "date":       row_date,
            "technology": technology,
            "vendor":     vendor,
            "rna_code":   rna_code,
            "rna_value":  avail,
        })

    if skipped:
        log.info(f"  [{sheet_name}] {skipped} rows have NULL value (non-numeric source value).")

    return records


def _parse_tca_sheet(rows: list, tca_cfg: dict, cell_vendor_map: dict, run_date: Optional[date]) -> list[dict]:
    """Bands aren't pre-computed columns in the source — first_hour_col starts
    24 consecutive hourly columns, and each band is the mean of its 8-hour
    slice (00:00-08:00 / 08:00-16:00 / 16:00-00:00). run_date is used for
    every record (not the sheet's own date header, which isn't kept current
    across uploads) — same date convention as every other raw sheet."""
    tca_cell_idx   = col_idx(tca_cfg["cell_col"])
    first_hour_idx = col_idx(tca_cfg["first_hour_col"])

    rna_codes = tca_cfg.get("rna_codes", {})
    band1_code = rna_codes.get("band_1", "TCA_BAND_1")
    band2_code = rna_codes.get("band_2", "TCA_BAND_2")
    band3_code = rna_codes.get("band_3", "TCA_BAND_3")
    avg_code   = rna_codes.get("average", "TCA_AVAILABILITY")

    band_ranges = {
        band1_code: (first_hour_idx, first_hour_idx + 8),
        band2_code: (first_hour_idx + 8, first_hour_idx + 16),
        band3_code: (first_hour_idx + 16, first_hour_idx + 24),
    }

    records = []
    for row in rows[1:]:
        if not any(v not in (None, "") for v in row):
            continue

        cell_id = clean_id(row[tca_cell_idx]) if tca_cell_idx < len(row) else None
        if not cell_id or cell_id == "0":
            continue

        # TCA cells belong to the 2G network — the "TCA" label in the old
        # schema was a hack to keep a separate namespace inside one column;
        # the RNA metric (dim_rna) now provides that separation instead.
        vendor = cell_vendor_map.get(cell_id)

        band_values = {}
        for rna_code, (lo, hi) in band_ranges.items():
            hours = [h for i in range(lo, min(hi, len(row))) if (h := to_float(row[i])) is not None]
            val = round(sum(hours) / len(hours), 4) if hours else None
            band_values[rna_code] = val
            records.append({
                "cell_id": cell_id, "date": run_date, "technology": "2G",
                "vendor": vendor, "rna_code": rna_code, "rna_value": val,
            })

        vals = [v for v in band_values.values() if v is not None]
        if vals:
            avg = round(sum(vals) / len(vals), 4)
            records.append({
                "cell_id": cell_id, "date": run_date, "technology": "2G",
                "vendor": vendor, "rna_code": avg_code, "rna_value": avg,
            })

    return records


def _copy_field(value) -> str:
    """Escape a value for Postgres COPY text format (\\N = NULL)."""
    if value is None:
        return r"\N"
    return (
        str(value)
        .replace("\\", "\\\\")
        .replace("\t", "\\t")
        .replace("\n", "\\n")
        .replace("\r", "\\r")
    )


def load_daily_availability(cfg: dict, conn, cell_vendor_map: dict, reload: bool = False,
                             skip_cr: bool = False,
                             cr_technologies: tuple[str, ...] = ("2G", "3G", "4G", "5G")) -> Optional[date]:
    path = cfg["paths"]["raw_workbook"]
    log.info(f"Step 3/5 — Loading daily performance from: {Path(path).name}")

    wb = CalamineWorkbook.from_path(str(path))
    available = set(wb.sheet_names)

    sheet_mappings = cfg["sheet_mappings"]
    all_records: list[dict] = []
    run_date: Optional[date] = None

    # Parse all raw sheets; detect the data date from the first sheet that has one
    for sheet_name, sheet_cfg in sheet_mappings.items():
        if sheet_name not in available:
            log.warning(f"  Sheet '{sheet_name}' not found in raw workbook — skipping.")
            continue
        rows = sheet_rows(wb, sheet_name)
        if run_date is None:
            run_date = extract_run_date(rows)
            if run_date:
                log.info(f"  Detected data date: {run_date}")
        records = _parse_raw_sheet(sheet_name, rows, sheet_cfg, run_date)
        log.info(f"  {sheet_name}: {len(records):,} records parsed.")
        all_records.extend(records)

    if run_date is None:
        log.warning("  Could not detect data date from workbook — dates derived per row where possible.")

    # Build extended vendor map: CA sheets + raw records (covers cells not in CA)
    raw_vendor_map = {r["cell_id"]: r["vendor"] for r in all_records if r.get("vendor")}
    combined_vendor_map = {**raw_vendor_map, **cell_vendor_map}  # CA takes precedence

    # Parse TCA sheet
    tca_cfg = cfg.get("tca_sheet", {})
    tca_name = tca_cfg.get("name", "2G TIME BAND")
    if tca_name in available:
        tca_records = _parse_tca_sheet(sheet_rows(wb, tca_name), tca_cfg, combined_vendor_map, run_date)
        log.info(f"  {tca_name} (TCA): {len(tca_records):,} records parsed.")
        all_records.extend(tca_records)
    else:
        log.warning(f"  TCA sheet '{tca_name}' not found — skipping.")

    # Drop records with no date
    valid = [r for r in all_records if r["date"] is not None]
    dropped = len(all_records) - len(valid)
    if dropped:
        log.warning(f"  {dropped} records dropped — no date resolved.")

    log.info(f"  Total records parsed: {len(valid):,}")

    # CR (Change Request) exclusion — approved maintenance windows recompute
    # an affected cell's daily AVAILABILITY from the hourly RNA workbook,
    # excluding in-window hours whose value is < 100 from the average (an
    # in-window hour reading exactly 100 still counts — team decision
    # 2026-07-28, see cr_exclusion.py). The result is then floored against
    # this cell's own raw-workbook value (r["rna_value"] here, before
    # overriding) — exclusion can only raise a cell's score, never lower it
    # below what the raw workbook already reported. No-op if no CR files
    # exist for run_date. Local import avoids a circular import
    # (cr_exclusion imports load_config/derive_site_id from this module).
    if not skip_cr and run_date is not None:
        try:
            from .cr_exclusion import load_cr_overrides
        except ImportError:
            from cr_exclusion import load_cr_overrides
        cr_overrides = load_cr_overrides(cfg, run_date, cr_technologies)
        if cr_overrides:
            applied = 0
            for r in valid:
                if r["rna_code"] == "AVAILABILITY" and r["cell_id"] in cr_overrides:
                    computed = cr_overrides[r["cell_id"]]
                    raw_value = r["rna_value"]
                    r["rna_value"] = computed if raw_value is None else max(computed, raw_value)
                    applied += 1
            log.info(f"  CR exclusion: {applied:,} AVAILABILITY value(s) overridden "
                     f"(floored against each cell's raw-workbook value).")

    # A raw sheet occasionally carries the same cell/date/metric more than
    # once with different readings (seen 2026-07-25: 7 sites duplicated in
    # "4g zte raw", e.g. LG0449 listed twice with 22.92% and 56.09%). Without
    # this, the ON CONFLICT DO NOTHING insert below would silently keep
    # whichever row happened to come first in the file. Sort descending
    # (None sorts last) and keep the first occurrence per (cell_id, date,
    # rna_code) — the highest reading wins, and every drop is logged instead
    # of silently disappearing.
    valid.sort(key=lambda r: (r["rna_value"] is None, -(r["rna_value"] or 0)))
    deduped: dict[tuple, dict] = {}
    dup_count = 0
    for r in valid:
        key = (r["cell_id"], r["date"], r["rna_code"])
        if key in deduped:
            dup_count += 1
        else:
            deduped[key] = r
    if dup_count:
        log.warning(f"  {dup_count:,} duplicate cell/date/metric row(s) found — kept the highest reading for each.")
    valid = list(deduped.values())

    log.info(f"  Total records to stage: {len(valid):,}")

    # COPY everything into a temp staging table, then do registration and the
    # fact insert as set-based SQL — no per-row round-trips, no pulling the
    # full dim_cell/dim_site key sets into Python.
    with conn.cursor() as cur:
        cur.execute("DROP TABLE IF EXISTS pg_temp.stage_perf")
        cur.execute("""
            CREATE TEMP TABLE stage_perf (
                cell_id    VARCHAR(50),
                date       DATE,
                technology VARCHAR(10),
                vendor     VARCHAR(50),
                rna_code   VARCHAR(30),
                rna_value  NUMERIC(14,4)
            )
        """)

        buf = io.StringIO()
        for r in valid:
            buf.write("\t".join((
                _copy_field(r["cell_id"]),
                r["date"].isoformat(),
                _copy_field(r["technology"]),
                _copy_field(r["vendor"]),
                _copy_field(r["rna_code"]),
                _copy_field(r["rna_value"]),
            )))
            buf.write("\n")
        buf.seek(0)
        cur.copy_expert("COPY stage_perf FROM STDIN", buf)

        if reload:
            cur.execute(
                "DELETE FROM fact_performance WHERE date IN (SELECT DISTINCT date FROM stage_perf)"
            )
            log.info(f"  --reload: deleted {cur.rowcount:,} existing rows for the staged date(s).")

        # Auto-register unknown cells (and their sites first — real FK). Site ID
        # derivation mirrors derive_site_id(): leading letters+digits, uppercased.
        cur.execute("""
            INSERT INTO dim_site (site_id)
            SELECT DISTINCT COALESCE(substring(upper(s.cell_id) from '^[A-Z]+[0-9]+'), s.cell_id)
            FROM stage_perf s
            WHERE NOT EXISTS (SELECT 1 FROM dim_cell c WHERE c.cell_id = s.cell_id)
            ON CONFLICT (site_id) DO NOTHING
        """)
        cur.execute("""
            INSERT INTO dim_cell (cell_id, site_id, technology, vendor)
            SELECT DISTINCT ON (s.cell_id) s.cell_id,
                   COALESCE(substring(upper(s.cell_id) from '^[A-Z]+[0-9]+'), s.cell_id),
                   s.technology, s.vendor
            FROM stage_perf s
            WHERE NOT EXISTS (SELECT 1 FROM dim_cell c WHERE c.cell_id = s.cell_id)
            ON CONFLICT (cell_id) DO NOTHING
        """)
        if cur.rowcount:
            log.info(f"  Auto-registered {cur.rowcount:,} cells not found in CA database.")

        # dim_cell.vendor is no longer sourced from the CA sheets (see
        # ca_sheet_mappings comment in config.yaml) — backfill/correct it here
        # from each raw sheet's own reliable vendor tag (sheet_mappings), for
        # every cell staged today, not just newly auto-registered ones.
        cur.execute("""
            UPDATE dim_cell c
            SET vendor = v.vendor
            FROM (
                SELECT DISTINCT ON (cell_id) cell_id, vendor
                FROM stage_perf
                WHERE vendor IS NOT NULL
                ORDER BY cell_id, vendor
            ) v
            WHERE c.cell_id = v.cell_id AND c.vendor IS DISTINCT FROM v.vendor
        """)
        if cur.rowcount:
            log.info(f"  Vendor corrected/backfilled from raw-sheet tags for {cur.rowcount:,} cell(s).")

        cur.execute("""
            SELECT DISTINCT s.rna_code FROM stage_perf s
            WHERE NOT EXISTS (SELECT 1 FROM dim_rna r WHERE r.rna_code = s.rna_code)
        """)
        unknown_rna = [row[0] for row in cur.fetchall()]
        if unknown_rna:
            log.warning(f"  Unknown RNA codes not in dim_rna (add to RNA_SEED) — dropping rows: {unknown_rna}")

        cur.execute("""
            INSERT INTO fact_performance (cell_id, date, rna_id, rna_value)
            SELECT s.cell_id, s.date, r.rna_id, s.rna_value
            FROM stage_perf s
            JOIN dim_rna r ON r.rna_code = s.rna_code
            ON CONFLICT (cell_id, date, rna_id) DO NOTHING
        """)
        log.info(f"  {cur.rowcount:,} fact rows inserted ({len(valid):,} staged; existing duplicates skipped).")
        cur.execute("DROP TABLE stage_perf")
    conn.commit()

    return run_date


# ── Cell Status Recompute (SLU lock file + legacy locks + daily reporting) ─────
def _load_site_ids_by_header(path: str, header_name: str) -> set[str]:
    """Any site ID appearing under `header_name` is returned, regardless of
    any other column (ticket workflow state, lock reason, etc.) — deferred
    for now. Uses the first sheet whose header row contains that column."""
    wb = CalamineWorkbook.from_path(str(path))
    for name in wb.sheet_names:
        rows = sheet_rows(wb, name)
        header = rows[0] if rows else []
        if header_name not in header:
            continue
        idx = header.index(header_name)
        return {
            sid for row in rows[1:]
            if idx < len(row) and (sid := clean_id(row[idx]))
        }
    raise RuntimeError(f"Column '{header_name}' not found in any sheet of {Path(path).name}.")


def load_locked_site_ids(slu_path: str) -> set[str]:
    return _load_site_ids_by_header(slu_path, SLU_SITE_COLUMN_HEADER)


def load_legacy_locked_site_ids(legacy_path: str) -> set[str]:
    """Sites locked long-term (e.g. burnt sites, LL vacation notices) tracked
    in a separate workbook outside the active SLU ticket workflow. Same
    'locked, no further conditions checked' treatment as SLU-locked sites —
    merged into the same locked-site set before status recompute."""
    return _load_site_ids_by_header(legacy_path, LEGACY_SITE_COLUMN_HEADER)


def load_terminal_locked_cell_ids(slu_path: str) -> set[str]:
    """4G-only force-lock list (user's rule: "cell_id_terminal wins for 4g")
    — comma-delimited Cell IDs in the SLU workbook's cell_id_terminal column,
    e.g. 'OG1595A,OG1595B,OG1595C'. Mixed technologies (2G/3G/4G observed);
    the 4G-only filter is applied in update_cell_status's SQL, not here, so
    this just returns every ID found regardless of what it turns out to be.
    clean_id (not clean_str) — same casing pitfall as any other cell_id
    lookup (see clean_id's docstring)."""
    wb = CalamineWorkbook.from_path(str(slu_path))
    for name in wb.sheet_names:
        rows = sheet_rows(wb, name)
        header = rows[0] if rows else []
        if SLU_TERMINAL_COLUMN_HEADER not in header:
            continue
        idx = header.index(SLU_TERMINAL_COLUMN_HEADER)
        ids: set[str] = set()
        for row in rows[1:]:
            if idx < len(row) and row[idx]:
                ids.update(cid for part in str(row[idx]).split(",") if (cid := clean_id(part)))
        return ids
    raise RuntimeError(f"Column '{SLU_TERMINAL_COLUMN_HEADER}' not found in any sheet of {Path(slu_path).name}.")


def resolve_target_date(conn, explicit_date: Optional[date]) -> date:
    if explicit_date:
        return explicit_date
    with conn.cursor() as cur:
        cur.execute("SELECT MAX(date) FROM fact_performance")
        row = cur.fetchone()
    if not row or row[0] is None:
        raise RuntimeError("fact_performance is empty — no date to build cell status against.")
    return row[0]


def update_cell_status(conn, locked_site_ids: list[str], terminal_locked_cell_ids: list[str],
                       target_date: date) -> None:
    """Recompute every cell's status in a single set-based pass. The CASE
    encodes the precedence order (first match wins):
    1. COW cell/site -> 'COW' if reporting else 'Locked'
    2. 4G only: cell_id in the SLU workbook's cell_id_terminal column ->
       'Locked' regardless of whether it reported today (user's rule:
       "cell_id_terminal wins for 4g" — beats the reporting check that
       wins for every other rule below).
    3. 4G only, and the site has at least one 2G/3G cell: if none of that
       site's 2G/3G cells are on-air today AND the site is on the lock
       list (SLU/legacy), this 4G cell inherits 'Locked' — UNLESS the 4G
       cell's own reported value today is >= 99.9, in which case that
       value is trusted and reported instead (falls through to rule 4).
       Narrowed 2026-08-05 (was: inherit 'Locked' OR 'Not Reporting'
       depending on lock-list membership; a site whose 2G/3G cells are
       merely Not Reporting, not on the lock list, no longer forces
       anything). Refined again 2026-08-06 (the >= 99.9 escape hatch,
       user's rule — a 4G cell reporting near-perfect availability
       shouldn't be silently overridden just because its site's older
       bands are locked). Sites with NO 2G/3G cells at all (4G-only sites
       — 41 seen 2026-07-31, e.g. RV1337) are still naturally exempt from
       this rule (site_has_23g below) since they can never satisfy "has at
       least one 2G/3G cell".
    4. Everything else that reported -> 'On Air'
    5. Locked site — SLU workbook or legacy locked-sites workbook (not
       resolved above) -> 'Locked'
    6. Remaining -> 'Not Reporting'
    'Reporting' = has a non-NULL AVAILABILITY value for target_date. The
    reporting set (with its value, for rule 3's >= 99.9 check) is
    materialized once via the LEFT JOIN (rep.cell_id is NULL for
    non-reporting cells; (cell_id, date, rna_id) is unique so no DISTINCT
    needed), so each dim_cell row is scanned and written exactly once
    instead of once per rule. site_23g_on_air mirrors that same
    materialize-once approach for "does this site have any on-air 2G/3G
    cell today"; site_has_23g is date-independent (existence, not
    reporting) and only gates whether rule 3 applies at all."""
    with conn.cursor() as cur:
        cur.execute(
            """
            UPDATE dim_cell c
            SET status = CASE
                WHEN (c2.cell_id ILIKE '%%COW%%' OR c2.site_id ILIKE '%%COW%%')
                    THEN CASE WHEN rep.cell_id IS NOT NULL THEN 'COW' ELSE 'Locked' END
                WHEN c2.technology = '4G' AND c2.cell_id = ANY(%s)
                    THEN 'Locked'
                WHEN c2.technology = '4G' AND site_has_23g.site_id IS NOT NULL
                     AND site_23g_on_air.site_id IS NULL
                     AND c2.site_id = ANY(%s)
                     AND (rep.cell_id IS NULL OR rep.rna_value < 99.9)
                    THEN 'Locked'
                WHEN rep.cell_id IS NOT NULL THEN 'On Air'
                WHEN c2.site_id = ANY(%s) THEN 'Locked'
                ELSE 'Not Reporting'
            END
            FROM dim_cell c2
            LEFT JOIN (
                SELECT f.cell_id, f.rna_value
                FROM fact_performance f
                JOIN dim_rna r ON r.rna_id = f.rna_id
                WHERE f.date = %s
                  AND r.rna_code = 'AVAILABILITY' AND f.rna_value IS NOT NULL
            ) rep ON rep.cell_id = c2.cell_id
            LEFT JOIN (
                SELECT DISTINCT site_id FROM dim_cell WHERE technology IN ('2G', '3G')
            ) site_has_23g ON site_has_23g.site_id = c2.site_id
            LEFT JOIN (
                SELECT DISTINCT c3.site_id
                FROM dim_cell c3
                JOIN fact_performance f3 ON f3.cell_id = c3.cell_id
                JOIN dim_rna r3 ON r3.rna_id = f3.rna_id
                WHERE c3.technology IN ('2G', '3G')
                  AND f3.date = %s AND r3.rna_code = 'AVAILABILITY' AND f3.rna_value IS NOT NULL
            ) site_23g_on_air ON site_23g_on_air.site_id = c2.site_id
            WHERE c2.cell_id = c.cell_id
            """,
            (terminal_locked_cell_ids, locked_site_ids, locked_site_ids, target_date, target_date),
        )

    conn.commit()

    with conn.cursor() as cur:
        cur.execute("SELECT status, COUNT(*) FROM dim_cell GROUP BY status ORDER BY status")
        for status, count in cur.fetchall():
            log.info(f"    {status}: {count:,}")


# ── Main ───────────────────────────────────────────────────────────────────────
def main() -> None:
    parser = argparse.ArgumentParser(description="GENERIC MNO RNA Daily Pipeline")
    parser.add_argument(
        "--config",
        type=Path,
        default=Path(__file__).resolve().parents[2] / "config" / "config.yaml",
        help="Path to config.yaml (default: <repo root>/config/config.yaml)",
    )
    parser.add_argument(
        "--reload",
        action="store_true",
        help="Delete existing fact_performance rows for the date(s) in the raw workbook "
             "before inserting — use when re-running a corrected file for an already-loaded day.",
    )
    parser.add_argument(
        "--skip-ca",
        action="store_true",
        help="Skip the CA dimension load (Step 2) — use when the CA sheets haven't "
             "changed; the vendor lookup comes from dim_cell instead.",
    )
    parser.add_argument(
        "--skip-cr",
        action="store_true",
        help="Skip CR (Change Request) exclusion — use to load raw daily values "
             "as-is even if CR files exist for the target date.",
    )
    parser.add_argument(
        "--cr-tech",
        type=str,
        default=None,
        help="Restrict CR exclusion to specific technologies for this run only, "
             "comma-separated (e.g. '4G' or '2G,3G'). Default: all 4. Does not "
             "change any other run's behavior.",
    )
    args = parser.parse_args()
    cr_technologies = tuple(t.strip().upper() for t in args.cr_tech.split(",")) if args.cr_tech else ("2G", "3G", "4G", "5G")

    if not args.config.exists():
        log.error(f"Config file not found: {args.config}")
        sys.exit(1)

    cfg = load_config(args.config)

    # 1. Bootstrap DB + tables
    bootstrap(cfg)

    # 2–4. Data operations on GMNO_RNA
    conn = get_connection(cfg)
    try:
        # 2. Load geography/site/cell dimensions (CA load runs by default;
        #    --skip-ca pulls the vendor lookup from dim_cell instead)
        if args.skip_ca:
            log.info("Step 2/5 — CA load skipped (--skip-ca): using vendor map from dim_cell.")
            with conn.cursor() as cur:
                cur.execute("SELECT cell_id, vendor FROM dim_cell WHERE vendor IS NOT NULL")
                cell_vendor_map = dict(cur.fetchall())
        else:
            cell_vendor_map = load_cells(cfg, conn)

        # 3. Load daily performance facts
        run_date = load_daily_availability(cfg, conn, cell_vendor_map, reload=args.reload,
                                            skip_cr=args.skip_cr, cr_technologies=cr_technologies)

        # 4. Recompute cell status (SLU locks, legacy locks, COW, on-air/not-reporting)
        slu_path = cfg["paths"]["slu_workbook"]
        legacy_path = cfg["paths"]["legacy_locked_workbook"]
        log.info(f"Step 4/5 — Recomputing cell status from: {Path(slu_path).name} + {Path(legacy_path).name}")
        locked_site_ids = load_locked_site_ids(slu_path)
        log.info(f"  {len(locked_site_ids):,} SLU-locked site ID(s) found.")
        legacy_site_ids = load_legacy_locked_site_ids(legacy_path)
        log.info(f"  {len(legacy_site_ids):,} legacy-locked site ID(s) found.")
        locked_site_ids |= legacy_site_ids
        log.info(f"  {len(locked_site_ids):,} locked site ID(s) total (deduplicated).")
        terminal_locked_cell_ids = load_terminal_locked_cell_ids(slu_path)
        log.info(f"  {len(terminal_locked_cell_ids):,} cell_id_terminal ID(s) found (4G-only lock applies).")
        target_date = resolve_target_date(conn, run_date)
        update_cell_status(conn, list(locked_site_ids), list(terminal_locked_cell_ids), target_date)

        log.info("Step 5/5 — Pipeline completed successfully.")

    except Exception:
        conn.rollback()
        log.exception("Pipeline failed — transaction rolled back.")
        sys.exit(1)
    finally:
        conn.close()


if __name__ == "__main__":
    main()
