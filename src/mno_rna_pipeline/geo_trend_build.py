"""
GENERIC MNO RNA Geography/Class Trend Sheets Builder
----------------------------------------------------------
Updates 7 full-history trend sheets in the Database Template, computed
set-based from the database: Regional Level, State Level, Zone Level,
Sub Zone Level, City Level Trend, Site Class Trend, Time Band RNA.

Two grouped scans per pending day feed all seven:
  - RNA_GROUP_SQL: AVAILABILITY, every technology, sliced by region/state/
    zone/sub_zone/city_top/classification/vendor in one pass.
  - TCA_GROUP_SQL: the 2G-only TCA_AVAILABILITY metric (the time-banded
    average), sliced by the same geography fields — feeds each sheet's
    "2G TCA" block.
  - TIME_BAND_SQL: global (no geography split) 2G TCA_BAND_1/2/3 averages —
    feeds Time Band RNA, the smallest of the seven.

All three join dim_cell on c.in_ca_sheet (see trend_build.TREND_GROUP_SQL's
comment) so these sheets' averages are computed over the same cell
population the "N CA" sheets themselves show — cells that only exist via
the TCA sheet or raw-data auto-registration are excluded. Applies to all
four technologies, not just 2G.

city_top = the raw `city` field, matched exactly — mirrors the original
workbook's AVERAGEIFS formula (e.g. City Level Trend's
`AVERAGEIFS('2G CA'!GY:GY,'2G CA'!$G:$G,"On Air",'2G CA'!$J:$J,'City Level
Trend'!$A3)`), which matches the city column literally against the row
label. By explicit user decision (2026-08-07), reverted from an earlier
prefix-split (`split_part(city,'_',1)`) that grouped sub-location-tagged
rows like "IBADAN METRO_NEW BODIJA" under their metro prefix — that gave
fuller city coverage than the original formula but wasn't what the
reference workbook does. With an exact match, only rows whose city field is
precisely e.g. "IBADAN METRO" count; the ~90% of Ibadan-area sites carrying
a "IBADAN METRO_<neighborhood>" tag are excluded from that city's number,
same as the original spreadsheet. Same field feeds City Level Trend,
CITY LEVEL DASHBOARD, and AVAILABILITY DASHBOARD's city block.

Zone Level's "2G TCH GAP" block = (2G RNA − 2G TCA) per zone — reverse-
engineered by exact numeric match against two live rows (both to 13
decimal places) since the sheet holds pasted values, not formulas. Only
Zone Level carries this block; Regional/State/Sub Zone Level don't.

Site Class Trend and Time Band RNA both put the row label in column B and
start date columns at C, one column to the right of every other sheet
here (which use column A for the label, dates from B) — summary_build's
column-bookkeeping helpers take a data_start_col parameter for this.

report_build.py calls this inside its Excel session, after trend_build and
summary_build. Also runnable standalone:

Usage:
    python geo_trend_build.py [--config path/to/config.yaml] [--dry-run]
"""
from __future__ import annotations

import argparse
import datetime as dt
import logging
import re
import sys
from pathlib import Path

import pandas as pd
import win32com.client as win32

try:
    from .pipeline import load_config, get_readonly_connection
    from .trend_build import to_excel_serial, col_letter, pending_dates
    from .summary_build import norm, weighted_mean, read_sheet_last_date, _sync_column, _write_value, MAX_SCAN_COL
except ImportError:
    from pipeline import load_config, get_readonly_connection
    from trend_build import to_excel_serial, col_letter, pending_dates
    from summary_build import norm, weighted_mean, read_sheet_last_date, _sync_column, _write_value, MAX_SCAN_COL

log = logging.getLogger(__name__)

XL_LAST_CELL = 11

CLASS_LABELS = {"platinum", "gold", "silver"}  # Bronze/garbage classification values have no row in this sheet
VENDOR_CODE = {"ngh": "huawei", "nge": "ericsson", "ngz": "zte", "ngnk": "nokia"}

_TECH_TITLE_RE = re.compile(r'^[2345]G$')
_VENDOR_TITLE_RE = re.compile(r'^(NG[A-Z]+)-([2345]G)$', re.IGNORECASE)

RNA_GROUP_SQL = """
    SELECT c.technology,
           LOWER(COALESCE(g.region, ''))                  AS region,
           LOWER(COALESCE(g.state, ''))                    AS state,
           LOWER(COALESCE(g.zone, ''))                     AS zone,
           LOWER(COALESCE(g.sub_zone, ''))                 AS sub_zone,
           LOWER(COALESCE(g.city, ''))                     AS city_top,
           LOWER(COALESCE(c.classification, ''))           AS classification,
           LOWER(COALESCE(c.vendor, ''))                   AS vendor,
           SUM(f.rna_value)   AS value_sum,
           COUNT(f.rna_value) AS value_count
    FROM fact_performance f
    JOIN dim_rna  r ON r.rna_id  = f.rna_id  AND r.rna_code = 'AVAILABILITY'
    JOIN dim_cell c ON c.cell_id = f.cell_id AND c.status   = 'On Air' AND c.in_ca_sheet
    LEFT JOIN dim_site      s ON s.site_id      = c.site_id
    LEFT JOIN dim_geography g ON g.geography_id = s.geography_id
    WHERE f.date = %s AND f.rna_value IS NOT NULL
    GROUP BY 1, 2, 3, 4, 5, 6, 7, 8
"""

TCA_GROUP_SQL = """
    SELECT LOWER(COALESCE(g.region, ''))                  AS region,
           LOWER(COALESCE(g.state, ''))                    AS state,
           LOWER(COALESCE(g.zone, ''))                     AS zone,
           LOWER(COALESCE(g.sub_zone, ''))                 AS sub_zone,
           LOWER(COALESCE(g.city, ''))                     AS city_top,
           SUM(f.rna_value)   AS value_sum,
           COUNT(f.rna_value) AS value_count
    FROM fact_performance f
    JOIN dim_rna  r ON r.rna_id  = f.rna_id  AND r.rna_code = 'TCA_AVAILABILITY'
    JOIN dim_cell c ON c.cell_id = f.cell_id AND c.status   = 'On Air' AND c.technology = '2G' AND c.in_ca_sheet
    LEFT JOIN dim_site      s ON s.site_id      = c.site_id
    LEFT JOIN dim_geography g ON g.geography_id = s.geography_id
    WHERE f.date = %s AND f.rna_value IS NOT NULL
    GROUP BY 1, 2, 3, 4, 5
"""

TIME_BAND_SQL = """
    SELECT r.rna_code, SUM(f.rna_value) AS value_sum, COUNT(f.rna_value) AS value_count
    FROM fact_performance f
    JOIN dim_rna  r ON r.rna_id  = f.rna_id AND r.rna_code IN ('TCA_BAND_1', 'TCA_BAND_2', 'TCA_BAND_3')
    JOIN dim_cell c ON c.cell_id = f.cell_id AND c.status = 'On Air' AND c.technology = '2G' AND c.in_ca_sheet
    WHERE f.date = %s AND f.rna_value IS NOT NULL
    GROUP BY 1
"""

# header_row0: 0-based row pyxlsb scans (prepare phase) to find each sheet's
# newest date column — matches the header row its Excel-side updater uses.
_SHEET_HEADER_ROW0 = {
    "Regional Level":    0,  # row 1: "2G RNA"
    "State Level ":      1,  # row 2: "State Level RNA - 2G"
    "Zone Level":        1,  # row 2: "Zone Level RNA - 2G"
    "Sub Zone Level":    1,  # row 2: "Sub Zone Level RNA - 2G"
    "City Level Trend":  1,  # row 2: "CITY"
    "Site Class Trend":  1,  # row 2: "2G"
    "Time Band RNA":     0,  # row 1: "Global RNA"
}


def _classify_block(title: str) -> tuple[str | None, str]:
    """(tech, block_type) from a section title. GAP/TCA are always 2G
    (TCA doesn't apply to other technologies) even when the title omits it
    (e.g. State Level's "State Level RNA -TCA")."""
    upper = title.upper()
    if "GAP" in upper:
        return "2G", "GAP"
    if "TCA" in upper:
        return "2G", "TCA"
    m = re.search(r'([2345][A-Z])', title)
    return (m.group(1) if m else None), "RNA"


# ── DB phase ──────────────────────────────────────────────────────────────────
def _snapshot(conn, sql: str, date: dt.date) -> pd.DataFrame:
    with conn.cursor() as cur:
        cur.execute(sql, (date,))
        cols = [d[0] for d in cur.description]
        rows = cur.fetchall()
    return pd.DataFrame(rows, columns=cols)


def _time_band_means(conn, date: dt.date) -> dict[str, float | None]:
    with conn.cursor() as cur:
        cur.execute(TIME_BAND_SQL, (date,))
        rows = cur.fetchall()
    return {code: (float(s) / n if n else None) for code, s, n in rows}


def prepare_updates(conn, template_path: Path, correct: bool = False,
                    target_date: dt.date | None = None):
    """DB phase: for each of the 7 sheets, the (date, rna_df, tca_df,
    band_means) tuples it needs. Each sheet catches up independently on
    every DB day newer than its own last column; a given date's snapshots
    are computed once and shared across whichever sheets need them."""
    per_sheet_since = {
        name: read_sheet_last_date(template_path, name, row0)
        for name, row0 in _SHEET_HEADER_ROW0.items()
    }
    missing = [name for name, since in per_sheet_since.items() if since is None]
    if missing:
        log.warning(f"  Sheet(s) not found or unreadable — skipping: {missing}")

    if correct:
        if target_date is None:
            raise ValueError("correct=True requires target_date")
        per_sheet_dates = {name: [target_date] for name, since in per_sheet_since.items() if since is not None}
    else:
        per_sheet_dates = {
            name: pending_dates(conn, since)
            for name, since in per_sheet_since.items() if since is not None
        }

    needed_dates = sorted({d for dates in per_sheet_dates.values() for d in dates})
    rna_snap = {d: _snapshot(conn, RNA_GROUP_SQL, d) for d in needed_dates}
    tca_snap = {d: _snapshot(conn, TCA_GROUP_SQL, d) for d in needed_dates}
    band_snap = {d: _time_band_means(conn, d) for d in needed_dates}

    return {
        name: [(d, rna_snap[d], tca_snap[d], band_snap[d]) for d in dates]
        for name, dates in per_sheet_dates.items()
    }


# ── Regional / State / Zone / Sub Zone Level (shared handler) ────────────────
def _update_geo_sheet(ws, geo_col: str, day_list, correct: bool, has_mtd: bool) -> None:
    last_row = ws.Cells.SpecialCells(XL_LAST_CELL).Row
    col_a = [r[0] for r in ws.Range(f"A1:A{last_row}").Value]

    section_rows = [i for i, v in enumerate(col_a, start=1) if isinstance(v, str) and ("RNA" in v.upper() or "TCA" in v.upper())]
    section_info = {r: _classify_block(col_a[r - 1]) for r in section_rows}
    bounds = sorted(section_rows) + [last_row + 1]

    for target_date, rna_df, tca_df, _band in day_list:
        col, mtd_col, month_cols, inserted = _sync_column(ws, section_rows, target_date, has_mtd=has_mtd, correct=correct)

        rna_values: dict[tuple[str, str], float | None] = {}  # (tech, area) -> value, for GAP reuse
        n = 0
        for i in range(len(bounds) - 1):
            start, end = bounds[i], bounds[i + 1]
            tech, block_type = section_info[start]

            if block_type == "GAP":
                for r in range(start + 1, end):
                    area = ws.Cells(r, 1).Value
                    if area is None:
                        continue
                    rna_v = rna_values.get(("2G", norm(area)))
                    tca_v = rna_values.get(("2G_TCA", norm(area)))
                    gap = (rna_v - tca_v) if (rna_v is not None and tca_v is not None) else None
                    _write_value(ws, r, col, gap, mtd_col, month_cols)
                    n += 1
                continue

            df = tca_df if block_type == "TCA" else rna_df[rna_df["technology"] == tech]
            cache_key_tech = "2G_TCA" if block_type == "TCA" else tech
            for r in range(start + 1, end):
                area = ws.Cells(r, 1).Value
                if area is None:
                    continue
                mask = df[geo_col] == norm(area)
                val = weighted_mean(df, mask)
                rna_values[(cache_key_tech, norm(area))] = val
                _write_value(ws, r, col, val, mtd_col, month_cols)
                n += 1

        verb = "corrected" if not inserted else "inserted"
        log.info(f"    {ws.Name}: {verb} column {col_letter(col)} ({target_date:%d-%b-%Y}); {n} rows.")


# ── City Level Trend ───────────────────────────────────────────────────────────
def _update_city_level_trend(ws, day_list, correct: bool) -> None:
    """"CITY" rows carry the actual date header; the row directly above a
    "CITY" occurrence (if it's a bare tech/TCA label) sets that block's type
    — the very first "CITY" has no such label above it and defaults to 2G RNA."""
    last_row = ws.Cells.SpecialCells(XL_LAST_CELL).Row
    col_a = [r[0] for r in ws.Range(f"A1:A{last_row}").Value]

    city_rows = [i for i, v in enumerate(col_a, start=1) if v == "CITY"]
    section_info = {}
    for r in city_rows:
        title_above = col_a[r - 2] if r >= 2 else None
        tech, block_type = _classify_block(title_above) if isinstance(title_above, str) else (None, None)
        section_info[r] = (tech, block_type) if tech else ("2G", "RNA")
    bounds = sorted(city_rows) + [last_row + 1]

    for target_date, rna_df, tca_df, _band in day_list:
        col, _, _, inserted = _sync_column(ws, city_rows, target_date, has_mtd=False, correct=correct)
        n = 0
        for i in range(len(bounds) - 1):
            start, end = bounds[i], bounds[i + 1]
            tech, block_type = section_info[start]
            df = tca_df if block_type == "TCA" else rna_df[rna_df["technology"] == tech]
            for r in range(start + 1, end):
                city = ws.Cells(r, 1).Value
                if city is None:
                    continue
                mask = df["city_top"] == norm(city)
                val = weighted_mean(df, mask)
                ws.Cells(r, col).Value = val if val is not None else "NA"
                n += 1
        verb = "corrected" if not inserted else "inserted"
        log.info(f"    City Level Trend: {verb} column {col_letter(col)} ({target_date:%d-%b-%Y}); {n} rows.")


# ── Site Class Trend ───────────────────────────────────────────────────────────
def _parse_class_blocks(ws, last_row: int) -> list[dict]:
    """Each block (bare tech, or vendor-tech like 'NGH-2G') is followed by a
    'Network' row (unfiltered mean) and however many Class rows exist
    (Ericsson blocks are shorter — no fixed row count is assumed)."""
    col_a = [r[0] for r in ws.Range(f"A1:A{last_row}").Value]
    col_b = [r[0] for r in ws.Range(f"B1:B{last_row}").Value]

    def block_title(v) -> tuple[str, str | None] | None:
        if not isinstance(v, str):
            return None
        v = v.strip()
        if _TECH_TITLE_RE.match(v):
            return v, None
        if m := _VENDOR_TITLE_RE.match(v):
            return m.group(2).upper(), VENDOR_CODE.get(m.group(1).lower())
        return None

    blocks = []
    i = 1
    while i <= last_row:
        title = block_title(col_a[i - 1])
        if title is None:
            i += 1
            continue
        tech, vendor = title
        header_row = i
        network_row = None
        class_rows: dict[str, int] = {}

        j = i + 1
        while j <= last_row:
            aj = col_a[j - 1]
            if block_title(aj) is not None or (isinstance(aj, str) and aj.strip().lower() == "vendor wise"):
                break
            label = str(col_b[j - 1]).strip().lower() if col_b[j - 1] else ""
            if label == "network":
                network_row = j
            elif label in CLASS_LABELS:
                class_rows[label] = j
            j += 1

        blocks.append({"tech": tech, "vendor": vendor, "network_row": network_row,
                       "class_rows": class_rows, "header_row": header_row})
        i = j

    return blocks


def _update_site_class_trend(ws, day_list, correct: bool) -> None:
    last_row = ws.Cells.SpecialCells(XL_LAST_CELL).Row
    blocks = _parse_class_blocks(ws, last_row)
    header_rows = [b["header_row"] for b in blocks]
    log.info(f"    Site Class Trend: identified {len(blocks)} blocks.")

    for target_date, rna_df, _tca_df, _band in day_list:
        col, _, _, inserted = _sync_column(ws, header_rows, target_date, has_mtd=False, correct=correct, data_start_col=3)
        n = 0
        for b in blocks:
            tech_mask = rna_df["technology"] == b["tech"]
            if b["vendor"]:
                tech_mask = tech_mask & (rna_df["vendor"] == b["vendor"])
            if b["network_row"]:
                val = weighted_mean(rna_df, tech_mask)
                ws.Cells(b["network_row"], col).Value = val if val is not None else "NA"
                n += 1
            for cls, r in b["class_rows"].items():
                mask = tech_mask & (rna_df["classification"] == cls)
                val = weighted_mean(rna_df, mask)
                ws.Cells(r, col).Value = val if val is not None else "NA"
                n += 1
        verb = "corrected" if not inserted else "inserted"
        log.info(f"    Site Class Trend: {verb} column {col_letter(col)} ({target_date:%d-%b-%Y}); {n} rows.")


# ── Time Band RNA ──────────────────────────────────────────────────────────────
def _update_time_band_rna(ws, day_list, correct: bool) -> None:
    last_row = ws.Cells.SpecialCells(XL_LAST_CELL).Row
    col_b = [r[0] for r in ws.Range(f"B1:B{last_row}").Value]

    band_row = {}
    for i, label in enumerate(col_b, start=1):
        if not isinstance(label, str):
            continue
        lab = label.strip()
        if lab.startswith("00:00"):
            band_row["TCA_BAND_1"] = i
        elif lab.startswith("08:00"):
            band_row["TCA_BAND_2"] = i
        elif lab.startswith("16:00"):
            band_row["TCA_BAND_3"] = i

    for target_date, _rna_df, _tca_df, band_means in day_list:
        col, _, _, inserted = _sync_column(ws, [1], target_date, has_mtd=False, correct=correct, data_start_col=3)
        for code, row in band_row.items():
            val = band_means.get(code)
            ws.Cells(row, col).Value = val if val is not None else "NA"
        verb = "corrected" if not inserted else "inserted"
        log.info(f"    Time Band RNA: {verb} column {col_letter(col)} ({target_date:%d-%b-%Y}).")


_SHEET_UPDATERS = {
    "Regional Level":   lambda ws, days, correct: _update_geo_sheet(ws, "region", days, correct, has_mtd=True),
    "State Level ":     lambda ws, days, correct: _update_geo_sheet(ws, "state", days, correct, has_mtd=True),
    "Zone Level":        lambda ws, days, correct: _update_geo_sheet(ws, "zone", days, correct, has_mtd=True),
    "Sub Zone Level":    lambda ws, days, correct: _update_geo_sheet(ws, "sub_zone", days, correct, has_mtd=False),
    "City Level Trend":  _update_city_level_trend,
    "Site Class Trend":  _update_site_class_trend,
    "Time Band RNA":     _update_time_band_rna,
}


def apply_updates(excel, wb, updates, correct: bool = False) -> None:
    for sheet_name, day_list in updates.items():
        if not day_list:
            log.info(f"    {sheet_name}: already up to date.")
            continue
        try:
            ws = wb.Sheets(sheet_name)
        except Exception:
            log.warning(f"    Sheet '{sheet_name}' not found in workbook — skipping.")
            continue
        _SHEET_UPDATERS[sheet_name](ws, sorted(day_list, key=lambda t: t[0]), correct)
    excel.CutCopyMode = False


# ── Standalone CLI ────────────────────────────────────────────────────────────
def main() -> None:
    logging.basicConfig(
        level=logging.INFO,
        format="%(asctime)s [%(levelname)s] %(message)s",
        handlers=[logging.StreamHandler(sys.stdout)],
    )
    parser = argparse.ArgumentParser(description="GENERIC MNO RNA geography/class trend sheets builder (standalone catch-up)")
    parser.add_argument(
        "--config", type=Path, default=Path(__file__).resolve().parents[2] / "config" / "config.yaml",
        help="Path to config.yaml (default: <repo root>/config/config.yaml)",
    )
    parser.add_argument("--dry-run", action="store_true",
                        help="Compute and print pending dates without modifying the workbook.")
    args = parser.parse_args()

    cfg = load_config(args.config)
    template = Path(cfg["paths"]["report_workbook"])
    if not template.exists():
        sys.exit(f"Workbook not found: {template}")

    conn = get_readonly_connection(cfg)
    try:
        updates = prepare_updates(conn, template)
    finally:
        conn.close()

    total = sum(len(v) for v in updates.values())
    if total == 0:
        log.info("All 7 geo/class trend sheets already up to date — nothing to insert.")
        return
    for name, day_list in updates.items():
        if day_list:
            log.info(f"{name}: {len(day_list)} day(s) pending — {', '.join(f'{d:%d-%b-%Y}' for d, *_ in day_list)}")

    if args.dry_run:
        log.info("[DRY RUN] No changes made to the workbook.")
        return

    lock_file = template.parent / f"~${template.name}"
    if lock_file.exists():
        sys.exit(f"'{template.name}' appears to be open in Excel ({lock_file.name} exists). Close it and re-run.")

    excel = win32.DispatchEx("Excel.Application")
    excel.Visible = False
    excel.DisplayAlerts = False
    excel.ScreenUpdating = False
    try:
        wb = excel.Workbooks.Open(str(template))
        excel.Calculation = -4135  # xlCalculationManual
        try:
            apply_updates(excel, wb, updates)
            wb.Save()
            log.info(f"Saved {template.name}.")
        finally:
            wb.Close(SaveChanges=False)
    finally:
        excel.Quit()


if __name__ == "__main__":
    main()
