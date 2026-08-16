"""
GENERIC MNO RNA Dashboard Sheets Builder
--------------------------------------------
Rolling-window (shift-in-place) update for CITY LEVEL DASHBOARD and
AVAILABILITY DASHBOARD. Unlike the Trend-family sheets (which grow forever),
these have a FIXED-width layout — whatever sits in the "Day2" slot moves to
"Day1", the newest pending date's values go into "Day2", and (Availability
Dashboard only) MTD is recomputed from a genuine month-to-date DB range scan,
since there's no column history on the sheet itself to sum from the way
Trend-family MTD works.

Same in_ca_sheet-restricted population as every other sheet family (see
trend_build.TREND_GROUP_SQL's comment) — reuses geo_trend_build.RNA_GROUP_SQL/
TCA_GROUP_SQL directly for the region/city_top slices, so this module adds
only one new query (Towerco's owner/sub_vendor breakdown, mirroring
summary_build.SUMMARY_GROUP_SQL's site_subvendor derivation).

CITY LEVEL DASHBOARD: City x [2G,3G,4G,5G,TCH] x 2 day-blocks, no MTD.
TCH = 2G TCA_AVAILABILITY per city (same city_top exact-match as City
Level Trend).

AVAILABILITY DASHBOARD: 3 stacked blocks (Region, City, Towerco), each with
Day1 | Day2 | MTD column groups sharing one column layout (label, Day1 x4,
Day2 x4, gap, label restated, MTD x4). Blocks are found dynamically by
searching for " RNA " in the title-row cells rather than hardcoded row
numbers, in case a block's row count ever changes.
  - Region: 6 regions + a "GLOBAL RNA" row — the plain unfiltered on-air
    mean for that tech (confirmed with the user), not an average of the
    6 regions. Computed for free from the same regional snapshot by
    summing that tech's value_sum/count across every region — no extra
    query needed.
  - City: same city_top breakdown as City Level Trend, no TCH column here.
  - Towerco: I H S / ATC / PAT (+swap) / Carville / IPI Collo, same
    categorization as summary_build's Towercos Summary. Per the user:
    "I H S HW Managed" duplicates "I H S"'s value, and "I H S Non
    HW-Managed" is computed as everything matching none of this block's
    tracked categories (the Others bucket) — ihs_managed itself was never
    populated from any CA sheet mapping, so the real HW-managed/non-managed
    split isn't derivable; this is a deliberate stand-in, not the original
    metric.

Dates aren't stored as real date cells on Availability Dashboard — only
embedded in title text like "Global and Regional RNA 14 July 2026" (and,
for MTD, "...MTD (01 - 14 July 2026)"). Rewriting preserves whatever prefix
text is already there (regex-replaces just the trailing date), rather than
hardcoding each block's title wording.

Both sheets' current Day2 date doubles as the rerun guard: if it's already
>= the pending date, the shift is skipped (or, in --correct mode, Day2 +
MTD are overwritten in place without touching Day1) — the same fix applied
to report_build.py's CA-sheet shift after the duplicate-column incident.
Unlike the Trend-family sheets there is no backfill here: a fixed 2-slot
layout can only ever show the two most recent days, so catching up after a
gap just means jumping straight to the latest date as Day2.

report_build.py calls this inside its Excel session, after geo_trend_build.
Also runnable standalone:

Usage:
    python dashboard_build.py [--config path/to/config.yaml] [--dry-run]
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
    from . import geo_trend_build as gtb
    from .pipeline import load_config, get_readonly_connection
    from .summary_build import norm, weighted_mean
    from .trend_build import to_excel_serial, _cell_date
except ImportError:
    import geo_trend_build as gtb
    from pipeline import load_config, get_readonly_connection
    from summary_build import norm, weighted_mean
    from trend_build import to_excel_serial, _cell_date

log = logging.getLogger(__name__)

XL_LAST_CELL = 11

# City labels that don't match their own city_top value verbatim — the row
# text says "ENUGU"/"ONITSHA"/"CALABAR" in some blocks but the underlying
# city field only ever carries the "...METRO" form (confirmed: no bare
# "ENUGU" exists in dim_geography.city, only "ENUGU METRO" and its
# sub-locations) — same discrepancy resolved for City Level Trend.
_CITY_LABEL_ALIASES = {"enugu": "enugu metro", "onitsha": "onitsha metro", "calabar": "calabar metro"}


def _city_key(label) -> str:
    n = norm(label)
    return _CITY_LABEL_ALIASES.get(n, n)


DASH_TOWERCO_SQL = """
    WITH site_subvendor AS (
        SELECT site_id, MIN(sub_vendor) AS sub_vendor
        FROM dim_cell
        WHERE sub_vendor IS NOT NULL
        GROUP BY site_id
    )
    SELECT c.technology,
           LOWER(COALESCE(s.site_owner, '')) AS owner,
           LOWER(COALESCE(COALESCE(c.sub_vendor, ssv.sub_vendor), '')) AS sub_vendor,
           SUM(f.rna_value)   AS value_sum,
           COUNT(f.rna_value) AS value_count
    FROM fact_performance f
    JOIN dim_rna  r ON r.rna_id  = f.rna_id  AND r.rna_code = 'AVAILABILITY'
    JOIN dim_cell c ON c.cell_id = f.cell_id AND c.status   = 'On Air' AND c.in_ca_sheet
    LEFT JOIN dim_site       s   ON s.site_id   = c.site_id
    LEFT JOIN site_subvendor ssv ON ssv.site_id = c.site_id
    WHERE f.date = %s AND f.rna_value IS NOT NULL
    GROUP BY 1, 2, 3
"""

# MTD variants add f.date to the grouping (same filters/joins as the single-day
# queries otherwise) so the Python side can average each day's own mean
# ("Way 1" -- average of daily averages) instead of pooling the whole month's
# raw rows into one weighted mean. This matches the original workbook's MTD
# formula (AVERAGEIFS over a row of already-computed daily values) and now
# matches every other MTD in this codebase (Trend/Summary/Geo), by explicit
# user decision 2026-08-07 -- see daily_mean_average() below.
DASH_TOWERCO_MTD_SQL = """
    WITH site_subvendor AS (
        SELECT site_id, MIN(sub_vendor) AS sub_vendor
        FROM dim_cell
        WHERE sub_vendor IS NOT NULL
        GROUP BY site_id
    )
    SELECT f.date,
           c.technology,
           LOWER(COALESCE(s.site_owner, '')) AS owner,
           LOWER(COALESCE(COALESCE(c.sub_vendor, ssv.sub_vendor), '')) AS sub_vendor,
           SUM(f.rna_value)   AS value_sum,
           COUNT(f.rna_value) AS value_count
    FROM fact_performance f
    JOIN dim_rna  r ON r.rna_id  = f.rna_id  AND r.rna_code = 'AVAILABILITY'
    JOIN dim_cell c ON c.cell_id = f.cell_id AND c.status   = 'On Air' AND c.in_ca_sheet
    LEFT JOIN dim_site       s   ON s.site_id   = c.site_id
    LEFT JOIN site_subvendor ssv ON ssv.site_id = c.site_id
    WHERE f.date BETWEEN %s AND %s AND f.rna_value IS NOT NULL
    GROUP BY 1, 2, 3, 4
"""
DASH_RNA_MTD_SQL = """
    SELECT f.date,
           c.technology,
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
    WHERE f.date BETWEEN %s AND %s AND f.rna_value IS NOT NULL
    GROUP BY 1, 2, 3, 4, 5, 6, 7, 8, 9
"""


def _range_snapshot(conn, sql: str, start: dt.date, end: dt.date) -> pd.DataFrame:
    with conn.cursor() as cur:
        cur.execute(sql, (start, end))
        cols = [d[0] for d in cur.description]
        rows = cur.fetchall()
    return pd.DataFrame(rows, columns=cols)


def daily_mean_average(df: pd.DataFrame, mask) -> float | None:
    """MTD as 'average of each day's already-computed mean' -- matches the
    original workbook's AVERAGEIFS(day-row range) MTD formula, and every
    other MTD in this codebase. df must carry a 'date' column (only the MTD
    snapshots do); each day contributes one equally-weighted vote regardless
    of how many cells reported that day."""
    sub = df[mask]
    if sub.empty:
        return None
    by_day = sub.groupby("date")[["value_sum", "value_count"]].sum()
    daily_means = (by_day["value_sum"] / by_day["value_count"]).replace([float("inf"), -float("inf")], None).dropna()
    return float(daily_means.mean()) if len(daily_means) else None


# ── DB phase ──────────────────────────────────────────────────────────────────
def prepare_updates(conn, correct: bool = False, target_date: dt.date | None = None) -> dict:
    """Both sheets track only the single most recent date — no backfill list
    like the Trend-family sheets, since a fixed 2-slot layout can't show a
    backlog. In correct mode, target_date is required and re-fetched fresh."""
    if correct:
        if target_date is None:
            raise ValueError("correct=True requires target_date")
        needed_date = target_date
    else:
        with conn.cursor() as cur:
            cur.execute("SELECT MAX(date) FROM fact_performance")
            row = cur.fetchone()
        needed_date = row[0] if row else None
        if needed_date is None:
            return {}

    rna_df = gtb._snapshot(conn, gtb.RNA_GROUP_SQL, needed_date)
    tca_df = gtb._snapshot(conn, gtb.TCA_GROUP_SQL, needed_date)
    towerco_df = gtb._snapshot(conn, DASH_TOWERCO_SQL, needed_date)

    month_start = needed_date.replace(day=1)
    rna_mtd_df = _range_snapshot(conn, DASH_RNA_MTD_SQL, month_start, needed_date)
    towerco_mtd_df = _range_snapshot(conn, DASH_TOWERCO_MTD_SQL, month_start, needed_date)

    return {
        "CITY LEVEL DASHBOARD": (needed_date, rna_df, tca_df),
        "AVAILABILITY DASHBOARD": (needed_date, rna_df, towerco_df, rna_mtd_df, towerco_mtd_df),
    }


# ── Value computation (shared by both sheets) ────────────────────────────────
# `agg` picks the aggregator: weighted_mean (default, single-day snapshots)
# or daily_mean_average (MTD snapshots -- see that function's docstring).
def _towerco_value(label: str, tech: str, df: pd.DataFrame, agg=weighted_mean) -> float | None:
    key = norm(label)
    tech_mask = df["technology"] == tech
    if key in ("i h s", "i h s hw managed"):  # HW Managed duplicates I H S — see module docstring
        return agg(df, tech_mask & (df["owner"] == "i h s"))
    if key == "atc":
        return agg(df, tech_mask & (df["owner"] == "atc"))
    if key == "pat":
        return agg(df, tech_mask & df["owner"].isin(["pat", "swap"]))
    if key == "carville":
        return agg(df, tech_mask & (df["owner"] == "generic mno") & (df["sub_vendor"] == "carville"))
    if key == "ipi collo":
        return agg(df, tech_mask & (df["owner"] == "generic mno") & (df["sub_vendor"] == "ipt"))
    if key == "i h s non hw-managed":
        known = (
            df["owner"].isin(["i h s", "atc", "pat", "swap"])
            | ((df["owner"] == "generic mno") & df["sub_vendor"].isin(["carville", "ipt"]))
        )
        return agg(df, tech_mask & ~known)
    raise ValueError(f"Unrecognized Towerco label: {label!r}")


def _region_or_city_value(label: str, tech: str, geo_col: str, df: pd.DataFrame, agg=weighted_mean) -> float | None:
    tech_mask = df["technology"] == tech
    if geo_col == "region" and norm(label) == "global rna":
        return agg(df, tech_mask)  # plain unfiltered mean, not an average of regions
    key = _city_key(label) if geo_col == "city_top" else norm(label)
    return agg(df, tech_mask & (df[geo_col] == key))


# ── CITY LEVEL DASHBOARD ───────────────────────────────────────────────────────
_CITY_LABEL_COL = 1
_CITY_DAY1_COLS = (2, 3, 4, 5, 6)   # 2G, 3G, 4G, 5G, TCH
_CITY_DAY2_COLS = (7, 8, 9, 10, 11)
_TECHS = ("2G", "3G", "4G", "5G")


def _write_city_row_values(ws, rows: list[int], cols: tuple[int, ...], rna_df: pd.DataFrame, tca_df: pd.DataFrame) -> None:
    for row in rows:
        label = ws.Cells(row, _CITY_LABEL_COL).Value
        if label is None:
            continue
        key = _city_key(label)
        for col, tech in zip(cols[:4], _TECHS):
            val = weighted_mean(rna_df, (rna_df["technology"] == tech) & (rna_df["city_top"] == key))
            ws.Cells(row, col).Value = val if val is not None else "NA"
        tch = weighted_mean(tca_df, tca_df["city_top"] == key)
        ws.Cells(row, cols[4]).Value = tch if tch is not None else "NA"


def _update_city_dashboard(ws, payload, correct: bool) -> None:
    target_date, rna_df, tca_df = payload
    current_day2 = _cell_date(ws.Cells(1, _CITY_DAY2_COLS[0]).Value)

    last_row = ws.Cells.SpecialCells(XL_LAST_CELL).Row
    data_rows = [r for r in range(3, last_row + 1) if ws.Cells(r, _CITY_LABEL_COL).Value is not None]

    if current_day2 is not None and current_day2 >= target_date:
        if not correct:
            log.info(f"    CITY LEVEL DASHBOARD: already up to date (Day2={current_day2}) — skipping.")
            return
        _write_city_row_values(ws, data_rows, _CITY_DAY2_COLS, rna_df, tca_df)
        ws.Cells(1, _CITY_DAY2_COLS[0]).Value = to_excel_serial(target_date)
        log.info(f"    CITY LEVEL DASHBOARD: corrected Day2 in place ({target_date:%d-%b-%Y}).")
        return

    day1_range = ws.Range(ws.Cells(data_rows[0], _CITY_DAY1_COLS[0]), ws.Cells(data_rows[-1], _CITY_DAY1_COLS[-1]))
    day2_range = ws.Range(ws.Cells(data_rows[0], _CITY_DAY2_COLS[0]), ws.Cells(data_rows[-1], _CITY_DAY2_COLS[-1]))
    day1_range.Value = day2_range.Value
    ws.Cells(1, _CITY_DAY1_COLS[0]).Value = ws.Cells(1, _CITY_DAY2_COLS[0]).Value

    _write_city_row_values(ws, data_rows, _CITY_DAY2_COLS, rna_df, tca_df)
    ws.Cells(1, _CITY_DAY2_COLS[0]).Value = to_excel_serial(target_date)
    log.info(f"    CITY LEVEL DASHBOARD: shifted to Day2={target_date:%d-%b-%Y} (was {current_day2}).")


# ── AVAILABILITY DASHBOARD ─────────────────────────────────────────────────────
_AV_LABEL_COL, _AV_LABEL_MTD_COL = 2, 12
_AV_DAY1_COLS = (3, 4, 5, 6)
_AV_DAY2_COLS = (7, 8, 9, 10)
_AV_MTD_COLS = (13, 14, 15, 16)
_AV_TITLE_DAY1_COL, _AV_TITLE_DAY2_COL, _AV_TITLE_MTD_COL = 3, 7, 12

_DAY_TITLE_RE = re.compile(r'^(?P<prefix>.*?)\s+\d{1,2} \w+ \d{4}$')
_MTD_TITLE_RE = re.compile(r'^(?P<prefix>.*MTD \(01 - ).*\)\s*$')
_TRAILING_DATE_RE = re.compile(r'(\d{1,2} \w+ \d{4})\s*\)?\s*$')


def _rewrite_day_title(old_title: str, new_date: dt.date) -> str:
    m = _DAY_TITLE_RE.match(old_title or "")
    prefix = m.group("prefix") if m else (old_title or "").strip()
    return f"{prefix} {new_date:%d %B %Y}"


def _rewrite_mtd_title(old_title: str, target_date: dt.date) -> str:
    m = _MTD_TITLE_RE.match(old_title or "")
    prefix = m.group("prefix") if m else f"{(old_title or '').strip()} MTD (01 - "
    return f"{prefix}{target_date:%d %B %Y})"


def _parse_day_from_title(title: str) -> dt.date | None:
    m = _TRAILING_DATE_RE.search((title or "").strip())
    if not m:
        return None
    try:
        return dt.datetime.strptime(m.group(1), "%d %B %Y").date()
    except ValueError:
        return None


def _find_availability_blocks(ws, last_row: int) -> list[dict]:
    """Blocks found by ' RNA ' text in the title row (col C or L), not
    hardcoded row numbers, in case row counts ever change."""
    col_b = [r[0] for r in ws.Range(f"B1:B{last_row}").Value]
    col_c = [r[0] for r in ws.Range(f"C1:C{last_row}").Value]
    col_l = [r[0] for r in ws.Range(f"L1:L{last_row}").Value]

    title_rows = [
        i for i, (c, l) in enumerate(zip(col_c, col_l), start=1)
        if (isinstance(c, str) and " RNA " in c) or (isinstance(l, str) and " RNA " in l)
    ]
    bounds = title_rows + [last_row + 1]

    blocks = []
    for i, title_row in enumerate(title_rows):
        header_row = title_row + 1
        data_start = header_row + 1
        data_end = bounds[i + 1] - 1
        while data_end >= data_start and col_b[data_end - 1] is None:
            data_end -= 1
        header_label = col_b[header_row - 1]
        if isinstance(header_label, str) and "region" in header_label.lower():
            geo_col = "region"
        elif isinstance(header_label, str) and "city" in header_label.lower():
            geo_col = "city_top"
        else:
            geo_col = None  # Towerco block
        blocks.append({"title_row": title_row, "header_row": header_row,
                       "data_start": data_start, "data_end": data_end, "geo_col": geo_col})
    return blocks


def _write_availability_block(ws, block: dict, label_col: int, cols: tuple[int, ...],
                              rna_df: pd.DataFrame, towerco_df: pd.DataFrame, agg=weighted_mean) -> None:
    for row in range(block["data_start"], block["data_end"] + 1):
        label = ws.Cells(row, label_col).Value
        if label is None:
            continue
        for col, tech in zip(cols, _TECHS):
            if block["geo_col"] is None:
                val = _towerco_value(label, tech, towerco_df, agg)
            else:
                val = _region_or_city_value(label, tech, block["geo_col"], rna_df, agg)
            ws.Cells(row, col).Value = val if val is not None else "NA"


def _shift_availability_day2_to_day1(ws, blocks: list[dict]) -> None:
    for block in blocks:
        ws.Cells(block["title_row"], _AV_TITLE_DAY1_COL).Value = ws.Cells(block["title_row"], _AV_TITLE_DAY2_COL).Value
        day2_range = ws.Range(ws.Cells(block["data_start"], _AV_DAY2_COLS[0]), ws.Cells(block["data_end"], _AV_DAY2_COLS[-1]))
        day1_range = ws.Range(ws.Cells(block["data_start"], _AV_DAY1_COLS[0]), ws.Cells(block["data_end"], _AV_DAY1_COLS[-1]))
        day1_range.Value = day2_range.Value


def _stamp_availability_day2_mtd_titles(ws, blocks: list[dict], target_date: dt.date) -> None:
    for block in blocks:
        old_day2 = ws.Cells(block["title_row"], _AV_TITLE_DAY2_COL).Value
        ws.Cells(block["title_row"], _AV_TITLE_DAY2_COL).Value = _rewrite_day_title(old_day2, target_date)
        old_mtd = ws.Cells(block["title_row"], _AV_TITLE_MTD_COL).Value
        ws.Cells(block["title_row"], _AV_TITLE_MTD_COL).Value = _rewrite_mtd_title(old_mtd, target_date)


def _update_availability_dashboard(ws, payload, correct: bool) -> None:
    target_date, rna_df, towerco_df, rna_mtd_df, towerco_mtd_df = payload
    last_row = ws.Cells.SpecialCells(XL_LAST_CELL).Row
    blocks = _find_availability_blocks(ws, last_row)

    current_day2 = _parse_day_from_title(ws.Cells(blocks[0]["title_row"], _AV_TITLE_DAY2_COL).Value)

    if current_day2 is not None and current_day2 >= target_date:
        if not correct:
            log.info(f"    Availability Dashboard: already up to date (Day2={current_day2}) — skipping.")
            return
        for block in blocks:
            _write_availability_block(ws, block, _AV_LABEL_COL, _AV_DAY2_COLS, rna_df, towerco_df)
            _write_availability_block(ws, block, _AV_LABEL_MTD_COL, _AV_MTD_COLS, rna_mtd_df, towerco_mtd_df,
                                      agg=daily_mean_average)
        _stamp_availability_day2_mtd_titles(ws, blocks, target_date)
        log.info(f"    Availability Dashboard: corrected Day2/MTD in place ({target_date:%d-%b-%Y}).")
        return

    _shift_availability_day2_to_day1(ws, blocks)
    for block in blocks:
        _write_availability_block(ws, block, _AV_LABEL_COL, _AV_DAY2_COLS, rna_df, towerco_df)
        _write_availability_block(ws, block, _AV_LABEL_MTD_COL, _AV_MTD_COLS, rna_mtd_df, towerco_mtd_df,
                                  agg=daily_mean_average)
    _stamp_availability_day2_mtd_titles(ws, blocks, target_date)
    log.info(f"    Availability Dashboard: shifted to Day2={target_date:%d-%b-%Y} (was {current_day2}).")


# ── Orchestration ─────────────────────────────────────────────────────────────
def apply_updates(excel, wb, updates: dict, correct: bool = False) -> None:
    if "CITY LEVEL DASHBOARD" in updates:
        ws = wb.Sheets("CITY LEVEL DASHBOARD")
        _update_city_dashboard(ws, updates["CITY LEVEL DASHBOARD"], correct)
    if "AVAILABILITY DASHBOARD" in updates:
        ws = wb.Sheets("AVAILABILITY DASHBOARD")
        _update_availability_dashboard(ws, updates["AVAILABILITY DASHBOARD"], correct)


# ── Standalone CLI ────────────────────────────────────────────────────────────
def main() -> None:
    logging.basicConfig(
        level=logging.INFO,
        format="%(asctime)s [%(levelname)s] %(message)s",
        handlers=[logging.StreamHandler(sys.stdout)],
    )
    parser = argparse.ArgumentParser(description="GENERIC MNO RNA dashboard sheets builder (standalone catch-up)")
    parser.add_argument(
        "--config", type=Path, default=Path(__file__).resolve().parents[2] / "config" / "config.yaml",
        help="Path to config.yaml (default: <repo root>/config/config.yaml)",
    )
    parser.add_argument("--dry-run", action="store_true",
                        help="Compute and print the pending date without modifying the workbook.")
    args = parser.parse_args()

    cfg = load_config(args.config)
    template = Path(cfg["paths"]["report_workbook"])
    if not template.exists():
        sys.exit(f"Workbook not found: {template}")

    conn = get_readonly_connection(cfg)
    try:
        updates = prepare_updates(conn)
    finally:
        conn.close()

    if not updates:
        log.info("fact_performance is empty — nothing to do.")
        return
    needed_date = next(iter(updates.values()))[0]
    log.info(f"Pending date: {needed_date}")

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
