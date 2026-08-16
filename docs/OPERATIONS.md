# Generic MNO RNA Pipeline — Operating Playbook

Daily pipeline that ingests a mobile network operator's cell-level RNA (Radio Network Availability)
data from raw vendor exports into Postgres, then writes the results into a live Excel tracker
workbook (`.xlsb`) that other teams consume. Old workflow computed everything by reading huge CA
sheets back out of Excel via COM; current architecture computes everything in set-based SQL and
Excel is a thin write-only layer.

All code: `src/mno_rna_pipeline/` (ad-hoc query helpers under `src/mno_rna_pipeline/query/`).
Config: `config/config.yaml` — every path in it resolves relative to the repo root, one level up
from the config file. **Never hardcode absolute paths in this project** — the whole repo is
designed to move across machines unchanged.

Read this whole file before touching anything if you're new to this project. It supersedes any
prior HANDOFF.md.

---

## 1. Architecture at a glance

Three programs, one shared Postgres DB (`GMNO_RNA`):

| Program | Role | DB access |
|---|---|---|
| `mno_rna_pipeline/pipeline.py` | Loads raw data → DB | Read/write (`postgres` role) |
| `mno_rna_pipeline/report_build.py` | DB → Excel deliverables | Read-only (`rna_reader` role) |
| `mno_rna_pipeline/query/db_query.py` + `mno_rna_pipeline/query/excel_writer.py` | Ad-hoc free-form queries → styled `.xlsx` | Read-only, not part of the daily cycle |

`report_build.py` never writes to the DB. `pipeline.py` never touches Excel. If a report value looks
wrong, the DB is always ground truth — check it before touching Excel.

### Database schema (star schema)

`dim_geography -> dim_site -> dim_cell`, plus `dim_rna` (metric catalog) and a long-format
`fact_performance` (one row per cell/date/metric, unique on `(cell_id, date, rna_id)`).

- **`dim_cell.status`** — recomputed from scratch every `pipeline.py` run. See §4 for exact precedence.
- **`dim_cell.in_ca_sheet` (bool) — the single most important column to understand.** `TRUE` only for
  cells actually parsed off one of the "N CA" sheets (2G CA/3G CA/4G CA/5G CA) in the report workbook.
  `FALSE` for cells that only ever appeared on the TCA sheet, or were auto-registered purely from raw
  availability data with no CA-sheet entry. **Every report aggregate query** (in `trend_build.py`,
  `summary_build.py`, `geo_trend_build.py`, `dashboard_build.py`) filters `AND c.in_ca_sheet` so "Global
  RNA" etc. means exactly the population the CA sheets themselves show — not every row in the DB. If you
  ever add a new aggregate query, **you must add this filter too** or you'll silently pull in
  auto-registered junk cells.
- Two Postgres roles: `postgres` (full access, `pipeline.py`) and `rna_reader` (SELECT-only,
  `report_build.py` + `db_query.py` — a bad ad-hoc query can never damage loaded data).

---

## 2. Prerequisites

- Postgres running locally (`localhost:5432`, DB `GMNO_RNA`) — credentials in `config/config.yaml`
  under `database` / `database_readonly`. `pipeline.py`'s bootstrap step creates the DB/tables/role
  idempotently if they don't exist yet — safe to run cold.
- Python env with: `psycopg2`, `python-calamine`, `openpyxl`, `pyyaml`, `pandas`, `pyxlsb`,
  `python-docx`, `pywin32` (Windows only, for the Excel COM layer in `report_build.py` and its
  builder modules).
- The live tracker workbook (`paths.report_workbook` in config) **must be closed in Excel** before
  running `report_build.py` or any standalone builder script — they check for the `~$<filename>` lock
  file and exit with a clear error if it's open.
- Raw source files must already be placed at the paths configured under `paths:` in config.yaml before
  running `pipeline.py` (this project does not fetch/download raw files itself).

---

## 3. Playbook: running the pipeline

### 3a. First time on a fresh machine / fresh DB

Nothing extra needed — just run the normal daily command below. `bootstrap()` (Step 1/5) creates the
database, all tables, indexes, the RNA metric catalog, and the `rna_reader` role automatically via
`CREATE TABLE IF NOT EXISTS` / `CREATE ROLE IF NOT EXISTS`-equivalent checks. Idempotent — safe to run
on an already-set-up DB too.

### 3b. Normal daily run

```bash
python -m mno_rna_pipeline.pipeline
python -m mno_rna_pipeline.report_build
```

`pipeline.py` (no flags): bootstraps (no-op if already done), reloads the CA dimension sheets (full
~250K-row parse — this is the expensive step, runs by default every day), loads the day's raw
availability + TCA data, recomputes every cell's status. `report_build.py` (no flags): finds
`MAX(date)` in `fact_performance`, writes/shifts all 17 sheets for that date if not already present.

Use `--skip-ca` on `pipeline.py` if the CA/dimension sheets definitely haven't changed since the last
run and you want to skip the expensive ~250K-row reparse — the vendor lookup then comes from a cheap
`SELECT` against `dim_cell` instead. **Default is to always reload CA data** — only skip it when you're
sure it's unnecessary.

### 3c. Reloading a specific day's data (source file was wrong/updated)

```bash
python -m mno_rna_pipeline.pipeline --reload
```

Deletes existing `fact_performance` rows for whatever date(s) the currently-configured raw workbook
contains, then reinserts. **Check first whether that date's Excel column was already written** (see
§3d) — if it was, you need `--correct` on `report_build.py` afterward, not a normal run.

```powershell
# Quick check: is <date> already a column in the CA sheets?
python -c "
from python_calamine import CalamineWorkbook
wb = CalamineWorkbook.from_path(r'<report_workbook path from config>')
rows = wb.get_sheet_by_name('4G CA').to_python(skip_empty_area=False)
print(rows[0][-7:])  # last 7 header cells = the 7 trailing date columns
"
```

### 3d. Correcting an already-built report column

If `report_build.py` already ran for the date you just reloaded, a normal run will **skip** that sheet
entirely (each CA/TCA sheet checks "is my last column's date already >= target? then skip" — this guard
exists specifically to prevent double-shifting and losing a day from the rolling window). You must use:

```bash
python -m mno_rna_pipeline.report_build --correct --date YYYY-MM-DD
```

This overwrites that date's *existing* column in place across all 17 sheets (values + Status +
Trend/Summary/Geo aggregates), instead of shifting/inserting a new one. Hard guard: refuses to run if
the column it finds isn't exactly the expected date, so it can never silently clobber the wrong column.
History and the dated Report Output snapshot are corrected too.

**Always verify after `--correct`** — don't trust the log alone:

```powershell
python -c "
from python_calamine import CalamineWorkbook
wb = CalamineWorkbook.from_path(r'<report_workbook path>')
rows = wb.get_sheet_by_name('4G CA').to_python(skip_empty_area=False)
header = rows[0]
cid_col = header.index('Cell ID')
for row in rows[1:]:
    if row[cid_col] and str(row[cid_col]).startswith('<CELL_ID_PREFIX>'):
        print(row[cid_col], row[-1])  # last col = most recent date's value
"
```

---

## 4. Status precedence (`dim_cell.status`) — exact order, first match wins

```
1. COW cell/site (cell_id or site_id ILIKE '%COW%')
     -> 'COW'    if it reported an AVAILABILITY value that day
     -> 'Locked' otherwise
2. Anything else that reported an AVAILABILITY value that day
     -> 'On Air'
3. Site is in the SLU lock workbook OR the legacy locked-sites workbook (unioned together)
     -> 'Locked'
4. Everything remaining
     -> 'Not Reporting'
```

**This order was deliberately set by explicit user instruction** — SLU/legacy lock runs *after* the
COW/reporting checks, not before. A site that's SLU-locked but still reporting a value shows `On Air` or
`COW`, not `Locked`. This is intentional, the opposite of the naive "lock always wins" reading — do not
"fix" this back without explicit confirmation from the user.

Implemented as a single set-based `UPDATE ... CASE` in `pipeline.py::update_cell_status` — one scan of
`dim_cell`, not one query per rule.

(`pipeline.py` also implements a separate, narrower precedence rule specifically for 4G cells tied to
the SLU workbook's `cell_id_terminal` column and site-level 2G/3G reporting — see
`update_cell_status`'s docstring in the code for the exact, more recently refined order; it layers on
top of, not instead of, the four rules above.)

---

## 5. Diagnosing "a value in the report looks wrong" — step by step

This exact playbook found and fixed a real bug (duplicate rows in a raw sheet corrupting one site's 4G
data). Follow it in order:

1. **Query the DB directly first**, don't open Excel:
   ```bash
   python -m mno_rna_pipeline.query.db_query "SELECT f.cell_id, c.technology, c.vendor, c.status, c.in_ca_sheet, f.rna_value, f.date FROM fact_performance f JOIN dim_cell c ON c.cell_id=f.cell_id JOIN dim_rna r ON r.rna_id=f.rna_id WHERE r.rna_code='AVAILABILITY' AND (c.site_id='<SITE_ID>' OR c.cell_id LIKE '<SITE_ID>%') AND f.date >= '<recent date>' ORDER BY f.cell_id, f.date"
   ```
   Every query is logged to `query_log.txt` at the repo root — check it too if something ran before you
   got there.
2. **Look for suspicious patterns**: uniform values across many distinct cells at one site (real outages
   usually aren't *identical* to 4 decimal places across sectors), `vendor IS NULL` where it shouldn't
   be, or a value that's wildly inconsistent with sibling technologies at the same site.
3. **Check the raw source file directly** with `python_calamine` — search the relevant vendor sheet
   (`sheet_mappings` in config tells you which sheet/columns) for the cell/site in question. Check for
   **duplicate rows** for the same cell — this was the root cause of a real incident (7 sites had
   every 4G ZTE cell listed twice with different readings; `pipeline.py`'s `ON CONFLICT DO NOTHING`
   silently kept whichever came first).
4. **Check scope**: if duplicates are found, scan the *whole* sheet for the same pattern, not just the
   one reported cell — the real incident affected 7 sites (84 duplicated cells), only one of which was
   reported by name.
5. **Fix at the right layer**: if it's a raw-file data quality issue (duplicates, garbage values), fix
   it in `pipeline.py`'s parsing (there's already a dedup safety net — see §6). If it's a config/mapping
   issue (wrong column letters, wrong sheet name), fix `config.yaml`. Never hand-edit the DB directly to
   patch a symptom.
6. **Reload + correct + re-verify**: `pipeline.py --reload` → check whether the report date was already
   built (§3d) → `report_build.py --correct --date ...` if so → re-query the DB AND re-read the actual
   Excel column to confirm the fix landed in both places, not just the DB.

---

## 6. Known quirks and gotchas (read before extending anything)

### Raw sheet duplicate rows
Raw vendor sheets occasionally list the same cell/date/metric more than once with different readings.
`pipeline.py::load_daily_availability` sorts all parsed records descending by value and deduplicates
per `(cell_id, date, rna_code)`, keeping the **highest** reading (per explicit user instruction — "sort
highest to lowest, then deduplicate"), logging a warning with the count. Without this, `ON CONFLICT DO
NOTHING` would silently keep whichever row happened to come first in the file.

### CA sheets have no Vendor column
The CA/TCA sheets in the report workbook don't carry a Vendor column. A stale hardcoded column index
used to silently read rolling date-column garbage ("100", "17.5006") as vendor — masked for a while
because `in_ca_sheet` filtering happened to hide the damage, until it didn't. Fix: `ca_sheet_mappings`
in config has no `vendor` key; vendor is sourced **only** from each raw sheet's own reliable tag
(`sheet_mappings`, e.g. "2g zte raw" → ZTE) and backfilled onto `dim_cell` inside
`load_daily_availability`. If a real Vendor column ever appears in the CA sheets, you can add
`vendor: <col>` back to `ca_sheet_mappings` — see the comment in `config.example.yaml` right above that
section.

### TCA / "2G TIME BAND" sheet layout
This raw sheet does **not** carry band values in columns A/B/C — those are always blank (just labels
"band 1"/"band 2"/"band 3"). Real data is 24 hourly columns starting at `first_hour_col` (currently
`E`) in config, one column per hour, **all sharing the same date** (the sheet's own date header has
been observed frozen across multiple later uploads — it is not reliably maintained).
- Band 1 = 00:00–08:00 = hours 0–7 = first 8 hourly columns
- Band 2 = 08:00–16:00 = hours 8–15 = next 8 hourly columns
- Band 3 = 16:00–00:00 = hours 16–23 = last 8 hourly columns

`pipeline.py::_parse_tca_sheet` averages each 8-hour slice and tags every record with the workbook's
detected `run_date` — **not** the sheet's own date header.

**Known leftover, not cleaned up**: rows inserted under an old frozen date (~155K rows, all
`rna_value = NULL`) may still sit in `fact_performance`, orphaned. Confirm with the user before
deleting.

### `dashboard_build.py` exists but is NOT wired into `report_build.py`
Updates two more sheets — **CITY LEVEL DASHBOARD** and **AVAILABILITY DASHBOARD** (fixed-width
"Day1/Day2" rolling layout, unlike the append-forever Trend family). Same `in_ca_sheet`-filtered
population, reuses `geo_trend_build`'s queries. Fully built and standalone-runnable
(`python -m mno_rna_pipeline.dashboard_build`), but `report_build.py`'s `main()` does not import or
call it. **If these dashboards are supposed to update daily, this needs to be added** to
`report_build.py`'s orchestration (import + call `prepare_updates()`/`apply_updates()` alongside
`trend_build`/`summary_build`/`geo_trend_build`). Confirm with the user whether this is intentionally
still in progress before wiring it in.

### Trend sheet row 10, "2G (Excluding LL and IBS)" — unresolved
Code only excludes `owner == 'll powered'`. No `"IBS"` string appears anywhere in the codebase. Either
no site currently has an "IBS" `site_owner` value (the label is historical and this has always been a
no-op), or a real exclusion category was silently dropped when this sheet was rewritten to be
DB-driven. **Flagged, not yet resolved.** Don't add an "IBS" exclusion without confirming what owner
value it should actually match.

### Report workbook is both read AND written by this pipeline
`paths.report_workbook` is the CA-dimension source (`pipeline.py` Step 2) **and** the file
`report_build.py` writes into daily. This means file mtime/hash can never be used to detect "did the CA
data actually change" — the file changes every single day regardless. This is why `--skip-ca` is a
manual flag, not an automatic staleness check.

### Date gaps
`fact_performance` can have real gaps in daily coverage. Don't assume continuous daily data — check
`SELECT date, COUNT(*) FROM fact_performance GROUP BY date ORDER BY date DESC` before relying on a
contiguous history.

---

## 7. Config file map (`config/config.yaml`)

- `database` / `database_readonly` — connection creds. Never print the password in chat or commit it
  elsewhere; reference "see config.yaml" instead. `config.yaml` is git-ignored; only
  `config/config.example.yaml` (placeholder credentials) is tracked.
- `paths.raw_workbook` — daily vendor export (`.xlsm`).
- `paths.report_workbook` — the live tracker (`.xlsb`) — see the dual read/write note in §6.
- `paths.slu_workbook` / `paths.legacy_locked_workbook` — the two locked-site sources, unioned before
  status recompute (§4).
- `paths.report_output_dir` / `paths.history_dir` — dated snapshots / append-forever archive.
- `sheet_mappings` — per-vendor raw sheet column layout + expected headers (used only for a warning if
  mismatched, parsing still proceeds by position).
- `tca_sheet` — see §6 TCA section. Keys: `name`, `cell_col`, `first_hour_col`, `rna_codes`.
- `ca_sheet_mappings` — CA/TCA sheet column layout, keyed by sheet name. No `vendor` key (§6).

All relative paths in `paths:` resolve against the repo root (one level above `config/config.yaml`) —
see `load_config()` in `pipeline.py`.

---

## 8. Verification commands (read-only, safe to run anytime)

```bash
# Recent load history / find date gaps
python -m mno_rna_pipeline.query.db_query "SELECT date, COUNT(*) FROM fact_performance GROUP BY date ORDER BY date DESC LIMIT 10"

# Status distribution sanity check
python -m mno_rna_pipeline.query.db_query "SELECT status, COUNT(*) FROM dim_cell GROUP BY status"

# Confirm in_ca_sheet is actually excluding non-CA cells
python -m mno_rna_pipeline.query.db_query "SELECT in_ca_sheet, COUNT(*) FROM dim_cell WHERE technology='2G' GROUP BY in_ca_sheet"

# Check for duplicate cell/date/metric rows before they'd get silently deduped
python -m mno_rna_pipeline.query.db_query "SELECT cell_id, date, rna_id, COUNT(*) FROM fact_performance GROUP BY 1,2,3 HAVING COUNT(*) > 1"
```

Every `db_query.py` call is logged to `query_log.txt` at the repo root — check it to see what's already
been investigated before repeating work.
