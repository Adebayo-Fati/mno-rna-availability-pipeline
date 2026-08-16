# MNO RNA Availability Pipeline

Daily ETL pipeline for **RNA (Radio Network Availability)** data at a fictional mobile network
operator, "Generic MNO" (GMNO). Every day it ingests raw per-cell availability exports from
multiple vendors (ZTE, Huawei, Nokia) across four technologies (2G/3G/4G/5G), loads them into a
Postgres star schema, and writes the results into a live Excel tracker workbook (`.xlsb`) that
downstream teams consume directly.

## What it does

1. **Load** — raw vendor Excel exports (per-technology, per-vendor sheets) are parsed and upserted
   into Postgres: geography → site → cell dimensions, plus a long-format fact table
   (`fact_performance`, one row per cell/date/metric). Every cell's `status` (On Air / Locked /
   Not Reporting / COW) is recomputed from scratch each run from a set of precedence rules — see
   [`docs/OPERATIONS.md`](docs/OPERATIONS.md) for the exact order.
2. **Report build** — a report builder reads the database (read-only role) and writes the results
   into the live `.xlsb` tracker workbook via Excel COM automation: rolling CA/TCA sheets, trend
   aggregates, geography/class breakdowns, summary sheets, and dashboards. A dated snapshot and an
   append-only history copy are written alongside it.
3. **Ad-hoc queries** — a safe, read-only SQL execution layer for one-off reporting requests
   (SELECT/WITH only, automatic LIMIT, statement timeout, full audit log).

## Architecture

Three programs, one shared Postgres database (`GMNO_RNA`):

| Program | Role | DB access |
|---|---|---|
| `mno_rna_pipeline/pipeline.py` | Loads raw vendor data → Postgres | Read/write (`postgres` role) |
| `mno_rna_pipeline/report_build.py` | Postgres → Excel tracker workbook | Read-only (`rna_reader` role) |
| `mno_rna_pipeline/query/db_query.py` | Ad-hoc free-form queries → styled `.xlsx` | Read-only, not part of the daily cycle |

`report_build.py` never writes to the database; `pipeline.py` never touches Excel. The database
schema is a star schema: `dim_geography -> dim_site -> dim_cell`, plus `dim_rna` (a metric catalog)
and `fact_performance` (one row per cell/date/metric). `report_build.py` delegates its sheet-family
updates to four builder modules (`trend_build.py`, `summary_build.py`, `geo_trend_build.py`,
`dashboard_build.py`), each computing its aggregates in set-based SQL before opening Excel.

Full architecture notes, the exact cell-status precedence rules, a step-by-step diagnosis
playbook, and known quirks are documented in [`docs/OPERATIONS.md`](docs/OPERATIONS.md).

## Setup

**Requirements:** Python 3.10+, PostgreSQL (running locally or reachable), and — for
`report_build.py` and its builder modules only — Windows with Excel installed (they drive Excel
directly via COM automation; `pyxlsb`/`openpyxl` cannot write `.xlsb` files at all).

```bash
# Install the package and its dependencies
pip install -e .
# or: pip install -r requirements.txt

# Copy the example config and fill in real values (DB credentials, file paths)
cp config/config.example.yaml config/config.yaml
```

`config/config.yaml` is git-ignored — it will hold real database credentials and local file paths
and must never be committed. `config/config.example.yaml` documents every key, including the full
`sheet_mappings` / `tca_sheet` / `ca_sheet_mappings` schema for each vendor's raw export layout.

## Running

```bash
# 1. Load the day's raw data into Postgres (bootstraps the DB/tables/roles on first run)
python -m mno_rna_pipeline.pipeline

# 2. Build/update the Excel tracker workbook from the database
python -m mno_rna_pipeline.report_build
```

Both accept `--config path/to/config.yaml` to override the default
(`<repo root>/config/config.yaml`). See each module's docstring for its full flag set
(`--reload`, `--skip-ca`, `--skip-cr`, `--date`, `--correct`, `--dry-run`, ...).

## About this repo

This is a **scrubbed, genericized public version** of a real production telecom RNA pipeline. The
real operator's name has been replaced everywhere with the placeholder "Generic MNO" / "GMNO",
including the database name, and no real data, credentials, or internal references are included.
`config/config.yaml`, raw exports, and report workbooks are all git-ignored — only the code and an
example config with placeholder credentials are published here.
