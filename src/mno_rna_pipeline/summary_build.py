"""
GENERIC MNO RNA Summary Sheets Builder
-------------------------------------------
Regenerates four sheets in the Database Template, computed from the
database instead of the raw CA sheets: LGA LEVEL, Towercos Summary,
ATO CELL COUNT <99 & <90, and ATO. ("Lean Sites" is intentionally out of
scope — its site list/status source wasn't identified.)

Replaces the standalone report_build3.py, which recomputed these breakdowns
by reading the CA sheets back out of the workbook (four ~250K-row COM
reads + per-row boolean masks per sheet). dim_cell/dim_site/dim_geography
already hold status, owner, vendor, sub-vendor, region, zone, sub-zone,
state and LGA for every cell, so each pending day collapses to one grouped
scan of fact_performance — a few thousand pre-summed rows — reused across
all four sheets instead of re-reading the workbook four times.

Sub Vendor is a site-level attribute (e.g. IPT/Carville/Watt) carried
natively only on the 2G CA sheet; dim_cell.sub_vendor is therefore NULL for
non-2G cells. Mirrors the original script's fix: derive it per site from
whichever 2G cell at that site has it set (site_subvendor CTE below).

Column bookkeeping (date header, MTD label/recompute, month rollover) is
per-sheet and driven by each sheet's own last-existing date, so a sheet
that fell behind catches up on every date the database has for it — not
bounded by a rolling window the way the original CA-sheet reads were.
Historical columns stamp the date/MTD label into every section's own
header row (LGA LEVEL/ATO/ATO CELL COUNT all have multiple stacked
per-technology sections); the original script only stamped the first
section when inserting a NEW column, silently omitting the others. This
version stamps every discovered section header row, matching the
convention the existing data already follows.

report_build.py calls this inside its Excel session (both build and
--correct modes), right after trend_build. Also runnable standalone:

Usage:
    python summary_build.py [--config path/to/config.yaml] [--dry-run]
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
from pyxlsb import open_workbook as open_xlsb

try:
    from .pipeline import load_config, get_readonly_connection
    from .trend_build import to_excel_serial, col_letter, _cell_date, pending_dates
except ImportError:
    from pipeline import load_config, get_readonly_connection
    from trend_build import to_excel_serial, col_letter, _cell_date, pending_dates

log = logging.getLogger(__name__)

XL_LAST_CELL = 11
XL_PASTE_FORMATS = -4122
MAX_SCAN_COL = 400  # header-row scan width; these sheets run ~200 date columns

SHEET_NAMES = ["LGA LEVEL", "ATO CELL COUNT <99 & <90", "ATO", "Towercos Summary"]

TOWERCO_TITLE_MAP = {
    "i h s rna": ("i h s", None),
    "atc rna": ("atc", None),
    "swap rna": ("pat", None),
    "swap/pat rna": ("pat", None),
    "ipi collo": ("generic mno", "ipt"),
    "carville": ("generic mno", "carville"),
    "generic mno": ("generic mno", None),
}

# One grouped scan per pending day: every distinct dimension combination
# with its value sum/count plus <99/<90 threshold counts, so any subset
# weighted-mean or threshold count used by the four sheets below is exactly
# recoverable from this single result set. site_subvendor derives the
# Sub Vendor attribute at site level (native only on the 2G CA sheet) for
# every other technology's cells at that site.
# c.in_ca_sheet restricts the population to cells actually listed on an "N CA"
# sheet, matching trend_build's TREND_GROUP_SQL — see the comment there for
# why (cells that only exist via TCA/raw auto-registration can skew the
# average significantly). Applies to all four technologies.
SUMMARY_GROUP_SQL = """
    WITH site_subvendor AS (
        SELECT site_id, MIN(sub_vendor) AS sub_vendor
        FROM dim_cell
        WHERE sub_vendor IS NOT NULL
        GROUP BY site_id
    )
    SELECT c.technology,
           LOWER(COALESCE(g.lga, ''))        AS lga,
           LOWER(COALESCE(g.zone, ''))       AS zone,
           LOWER(COALESCE(g.sub_zone, ''))   AS sub_zone,
           LOWER(COALESCE(g.state, ''))      AS state,
           LOWER(COALESCE(g.region, ''))     AS region,
           LOWER(COALESCE(s.site_owner, '')) AS owner,
           LOWER(COALESCE(COALESCE(c.sub_vendor, ssv.sub_vendor), '')) AS sub_vendor,
           SUM(f.rna_value)                                  AS value_sum,
           COUNT(f.rna_value)                                AS value_count,
           SUM(CASE WHEN f.rna_value < 99 THEN 1 ELSE 0 END) AS below_99,
           SUM(CASE WHEN f.rna_value < 90 THEN 1 ELSE 0 END) AS below_90
    FROM fact_performance f
    JOIN dim_rna  r ON r.rna_id  = f.rna_id  AND r.rna_code = 'AVAILABILITY'
    JOIN dim_cell c ON c.cell_id = f.cell_id AND c.status   = 'On Air' AND c.in_ca_sheet
    LEFT JOIN dim_site       s   ON s.site_id      = c.site_id
    LEFT JOIN dim_geography  g   ON g.geography_id = s.geography_id
    LEFT JOIN site_subvendor ssv ON ssv.site_id    = c.site_id
    WHERE f.date = %s AND f.rna_value IS NOT NULL
    GROUP BY 1, 2, 3, 4, 5, 6, 7, 8
"""


def norm(x) -> str:
    # Mirrors Excel's AVERAGEIFS/SUMIFS text matching: case-insensitive, no
    # whitespace trim — some raw owner values carry a genuine trailing space.
    return "" if x is None else str(x).lower()


def norm_punct(x) -> str:
    """Collapse periods/whitespace, for loosely-formatted labels like
    'I.H.S RNA' vs the DB owner value 'i h s'."""
    return re.sub(r"[.\s]+", " ", norm(x)).strip()


def weighted_mean(df: pd.DataFrame, mask) -> float | None:
    sub = df[mask]
    n = sub["value_count"].sum()
    return float(sub["value_sum"].sum() / n) if n else None


def threshold_counts(df: pd.DataFrame, mask) -> tuple[int, int]:
    sub = df[mask]
    return int(sub["below_99"].sum()), int(sub["below_90"].sum())


# ── DB phase ──────────────────────────────────────────────────────────────────
def compute_day_snapshot(conn, target_date: dt.date) -> pd.DataFrame:
    with conn.cursor() as cur:
        cur.execute(SUMMARY_GROUP_SQL, (target_date,))
        cols = [d[0] for d in cur.description]
        rows = cur.fetchall()
    return pd.DataFrame(rows, columns=cols)


def read_sheet_last_date(template_path: Path, sheet_name: str, header_row0: int) -> dt.date | None:
    """Newest date column already in one sheet's header row (0-based), read
    cheaply via pyxlsb — no Excel needed."""
    with open_xlsb(str(template_path)) as wb:
        if sheet_name not in wb.sheets:
            return None
        with wb.get_sheet(sheet_name) as sh:
            row = {}
            for r in sh.rows():
                for c in r:
                    if c.r == header_row0:
                        row[c.c] = c.v
                if r and r[0].r > header_row0:
                    break
    dates = [d for v in row.values() if (d := _cell_date(v)) is not None]
    return max(dates) if dates else None


# header_row0: the 0-based row pyxlsb should scan to find this sheet's newest
# date column during the (Excel-free) prepare phase. Matches the header_row
# each sheet's Excel-side updater uses for bookkeeping (its first section).
_SHEET_HEADER_ROW0 = {
    "LGA LEVEL": 1,                        # row 2: "LGA Level RNA - 2G"
    "ATO CELL COUNT <99 & <90": 1,          # row 2: "Sub-Zones/Cell Count <99"
    "ATO": 1,                               # row 2: "ATO" / "Sub Zone Level RNA - 2G"
    "Towercos Summary": 0,                  # row 1: "2G"
}


def prepare_updates(conn, template_path: Path, correct: bool = False,
                    target_date: dt.date | None = None) -> dict[str, list[tuple[dt.date, pd.DataFrame]]]:
    """DB phase: for each of the 4 sheets, the (date, snapshot) pairs it needs
    — computed before Excel opens so the connection can close first. Each
    sheet catches up independently on every DB day newer than its own last
    column; the same date's snapshot is computed once and shared across
    sheets that both need it. In correct mode only target_date is recomputed."""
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
        per_sheet_dates = {
            name: [target_date] for name, since in per_sheet_since.items() if since is not None
        }
    else:
        per_sheet_dates = {}
        for name, since in per_sheet_since.items():
            if since is None:
                continue
            per_sheet_dates[name] = pending_dates(conn, since)

    needed_dates = sorted({d for dates in per_sheet_dates.values() for d in dates})
    snapshots = {d: compute_day_snapshot(conn, d) for d in needed_dates}

    return {
        name: [(d, snapshots[d]) for d in dates]
        for name, dates in per_sheet_dates.items()
    }


# ── Excel column bookkeeping (shared across all sheet families) ─────────────
# data_start_col: most sheets put the row label in column A and start date
# columns at B (2). Site Class Trend / Time Band RNA put the label in column
# B and start dates at C (3) instead — every helper below takes this as a
# parameter rather than hardcoding column 2, so both layouts share one path.
def _existing_dates(ws, header_row: int, max_col: int, data_start_col: int = 2) -> dict[dt.date, int]:
    row = ws.Range(ws.Cells(header_row, data_start_col), ws.Cells(header_row, max_col)).Value[0]
    return {d: c for c, v in enumerate(row, start=data_start_col) if (d := _cell_date(v)) is not None}


def _find_mtd_col(ws, header_row: int, max_col: int, data_start_col: int = 2) -> int | None:
    row = ws.Range(ws.Cells(header_row, data_start_col), ws.Cells(header_row, max_col)).Value[0]
    return next((c for c, v in enumerate(row, start=data_start_col) if isinstance(v, str) and "mtd" in v.lower()), None)


def _month_columns(ws, header_row: int, mtd_col: int, ref_date: dt.date, data_start_col: int = 2) -> list[int]:
    row = ws.Range(ws.Cells(header_row, data_start_col), ws.Cells(header_row, mtd_col - 1)).Value[0] if mtd_col > data_start_col else []
    return [
        c for c, v in enumerate(row, start=data_start_col)
        if (d := _cell_date(v)) is not None and d.year == ref_date.year and d.month == ref_date.month
    ]


def _sync_column(ws, header_rows: list[int], target_date: dt.date, has_mtd: bool,
                 correct: bool = False, data_start_col: int = 2) -> tuple[int, int | None, list[int], bool]:
    """Ensure ws has a column for target_date, inserting one before the MTD
    column (or appending at the end if there's no MTD) if missing. Stamps the
    date (and, on month rollover, the MTD label) into every section header
    row, not just the first — historical columns already carry the stamp in
    every section. Returns (col, mtd_col, month_cols, inserted)."""
    primary = header_rows[0]
    mtd_col = _find_mtd_col(ws, primary, MAX_SCAN_COL, data_start_col) if has_mtd else None
    existing = _existing_dates(ws, primary, (mtd_col - 1) if mtd_col else MAX_SCAN_COL, data_start_col)
    last_col = max(existing.values()) if existing else data_start_col - 1

    if target_date in existing:
        col = existing[target_date]
        month_cols = _month_columns(ws, primary, mtd_col, target_date, data_start_col) if mtd_col else []
        return col, mtd_col, month_cols, False

    if correct:
        raise RuntimeError(
            f"--correct target date {target_date} has no existing column in "
            f"'{ws.Name}' — nothing to correct in place."
        )

    if mtd_col is not None:
        ws.Columns(mtd_col).Insert()
        new_col, new_mtd_col = mtd_col, mtd_col + 1
    else:
        new_col, new_mtd_col = last_col + 1, None

    ws.Columns(last_col).Copy()
    ws.Columns(new_col).PasteSpecial(Paste=XL_PASTE_FORMATS)

    serial = to_excel_serial(target_date)
    for hr in header_rows:
        ws.Cells(hr, new_col).Value = serial

    if new_mtd_col is not None:
        new_label = f"MTD ({target_date:%b'%y})"
        if ws.Cells(primary, new_mtd_col).Value != new_label:
            for hr in header_rows:
                ws.Cells(hr, new_mtd_col).Value = new_label

    month_cols = _month_columns(ws, primary, new_mtd_col, target_date, data_start_col) if new_mtd_col else []
    return new_col, new_mtd_col, month_cols, True


def _write_value(ws, row: int, col: int, value, mtd_col: int | None, month_cols: list[int]) -> None:
    ws.Cells(row, col).Value = value if value is not None else "NA"
    if mtd_col is None or not isinstance(value, (int, float)):
        return  # None/"NA": leave MTD as-is rather than average text
    vals = [value]
    for mc in month_cols:
        if mc == col:
            continue
        v = ws.Cells(row, mc).Value
        if isinstance(v, (int, float)):
            vals.append(v)
    ws.Cells(row, mtd_col).Value = sum(vals) / len(vals)


# ── LGA LEVEL ─────────────────────────────────────────────────────────────────
def _update_lga_level(ws, day_list: list[tuple[dt.date, pd.DataFrame]], correct: bool) -> None:
    last_row = ws.Cells.SpecialCells(XL_LAST_CELL).Row
    colA = [r[0] for r in ws.Range(f"A1:A{last_row}").Value]

    section_rows = [i for i, v in enumerate(colA, start=1) if isinstance(v, str) and "Level RNA" in v]
    tech_of_section = {}
    for r in section_rows:
        m = re.search(r"-\s*(\d[A-Z])\s*$", colA[r - 1])
        tech_of_section[r] = m.group(1) if m else None
    bounds = sorted(section_rows) + [last_row + 1]

    for target_date, df in day_list:
        col, _, _, inserted = _sync_column(ws, section_rows, target_date, has_mtd=False, correct=correct)
        n = 0
        for i in range(len(bounds) - 1):
            start, end = bounds[i], bounds[i + 1]
            tech_mask = df["technology"] == tech_of_section[start]
            for r in range(start + 1, end):
                lga = ws.Cells(r, 1).Value
                if lga is None:
                    continue
                mask = tech_mask & (df["lga"] == norm(lga))
                val = weighted_mean(df, mask)
                ws.Cells(r, col).Value = val if val is not None else "NA"
                n += 1
        verb = "corrected" if not inserted else "inserted"
        log.info(f"    LGA LEVEL: {verb} column {col_letter(col)} ({target_date:%d-%b-%Y}); {n} rows.")


# ── ATO CELL COUNT <99 & <90 ───────────────────────────────────────────────────
def _update_ato_cell_count(ws, day_list: list[tuple[dt.date, pd.DataFrame]], correct: bool) -> None:
    last_row = ws.Cells.SpecialCells(XL_LAST_CELL).Row
    colA = [r[0] for r in ws.Range(f"A1:A{last_row}").Value]

    section_rows = [i for i, v in enumerate(colA, start=1) if isinstance(v, str) and "Sub-Zones" in v]
    if len(section_rows) != 2:
        raise RuntimeError(f"Expected 2 sections (<99, <90) in ATO CELL COUNT, found {len(section_rows)}: {section_rows}")
    thresholds = {}
    for r in section_rows:
        m = re.search(r"<\s*(\d+)", colA[r - 1])
        thresholds[r] = int(m.group(1))
    bounds = sorted(section_rows) + [last_row + 1]

    for target_date, df in day_list:
        col, _, _, inserted = _sync_column(ws, section_rows, target_date, has_mtd=False, correct=correct)
        tech_mask = df["technology"] == "2G"
        n = 0
        for i, start in enumerate(section_rows):
            end = bounds[bounds.index(start) + 1]
            threshold = thresholds[start]
            field = "below_99" if threshold == 99 else "below_90"
            for r in range(start + 1, end):
                subzone = ws.Cells(r, 1).Value
                if subzone is None:
                    continue
                mask = tech_mask & (df["sub_zone"] == norm(subzone))
                ws.Cells(r, col).Value = int(df.loc[mask, field].sum())
                n += 1
        verb = "corrected" if not inserted else "inserted"
        log.info(f"    ATO CELL COUNT: {verb} column {col_letter(col)} ({target_date:%d-%b-%Y}); {n} rows.")


# ── ATO ───────────────────────────────────────────────────────────────────────
def _update_ato(ws, day_list: list[tuple[dt.date, pd.DataFrame]], correct: bool) -> None:
    last_row = ws.Cells.SpecialCells(XL_LAST_CELL).Row
    colA = [r[0] for r in ws.Range(f"A1:A{last_row}").Value]
    colB = [r[0] for r in ws.Range(f"B1:B{last_row}").Value]

    section_rows = [i for i, (a, b) in enumerate(zip(colA, colB), start=1)
                    if a == "ATO" and isinstance(b, str) and "Sub Zone Level RNA" in b]
    tech_of_section = {}
    for r in section_rows:
        m = re.search(r"-\s*(\d[A-Z])\s*$", colB[r - 1])
        tech_of_section[r] = m.group(1) if m else None
    bounds = sorted(section_rows) + [last_row + 1]

    for target_date, df in day_list:
        col, mtd_col, month_cols, inserted = _sync_column(ws, section_rows, target_date, has_mtd=True, correct=correct)
        n = 0
        for i in range(len(section_rows)):
            start, end = section_rows[i], bounds[i + 1]
            tech_mask = df["technology"] == tech_of_section[start]
            for r in range(start + 1, end):
                subzone = ws.Cells(r, 2).Value
                if subzone is None:
                    continue
                mask = tech_mask & (df["sub_zone"] == norm(subzone))
                val = weighted_mean(df, mask)
                _write_value(ws, r, col, val, mtd_col, month_cols)
                n += 1
        verb = "corrected" if not inserted else "inserted"
        log.info(f"    ATO: {verb} column {col_letter(col)} ({target_date:%d-%b-%Y}); {n} rows; MTD refreshed.")


# ── Towercos Summary ───────────────────────────────────────────────────────────
def _is_tech_separator(v) -> bool:
    return isinstance(v, str) and bool(re.match(r"^[2345]G\b", v.strip()))


def _is_network_row(v) -> bool:
    return isinstance(v, str) and "Network" in v


def _parse_towercos_blocks(ws, last_row: int) -> list[dict]:
    """Walk column A/B and identify each (owner, sub_vendor, tech) block and
    its REGION / ZONES / ATO-roster / State-Level sub-sections, driven purely
    by the labels already in the sheet."""
    colA = [r[0] for r in ws.Range(f"A1:A{last_row}").Value]
    colB = [r[0] for r in ws.Range(f"B1:B{last_row}").Value]

    blocks = []
    current_owner, current_subvendor = TOWERCO_TITLE_MAP["i h s rna"]
    current_tech = None
    current_block = None
    i, n = 1, last_row
    while i <= n:
        a, b = colA[i - 1], colB[i - 1]

        if _is_network_row(a):
            m = re.match(r"^([2345]G)\b", a.strip())
            current_tech = m.group(1) if m else current_tech
            current_block = {
                "owner": current_owner, "sub_vendor": current_subvendor, "tech": current_tech,
                "network_row": i, "region_rows": [], "zone_rows": [], "ato_rows": [], "state_rows": [],
            }
            blocks.append(current_block)
            i += 1
            continue

        if a == "REGION" and current_block is not None:
            i += 1
            while i <= n and isinstance(colA[i - 1], str) and not _is_tech_separator(colA[i - 1]) and colA[i - 1] not in ("ZONES", "ATO Name", "State Level RNA"):
                current_block["region_rows"].append(i)
                i += 1
            continue

        if a == "ZONES" and current_block is not None:
            i += 1
            while i <= n and isinstance(colA[i - 1], str) and not _is_tech_separator(colA[i - 1]) and colA[i - 1] not in ("REGION", "ATO Name", "State Level RNA"):
                current_block["zone_rows"].append(i)
                i += 1
            continue

        if a == "ATO Name" and colB[i - 1] == "Sub-Zones" and current_block is not None:
            i += 1
            while i <= n and colB[i - 1] is not None and not _is_tech_separator(colA[i - 1] if isinstance(colA[i - 1], str) else ""):
                current_block["ato_rows"].append(i)
                i += 1
            continue

        if a == "State Level RNA" and current_block is not None:
            i += 1
            while i <= n and isinstance(colA[i - 1], str) and not _is_tech_separator(colA[i - 1]) and colA[i - 1] not in ("REGION", "ZONES", "ATO Name"):
                current_block["state_rows"].append(i)
                i += 1
            continue

        if isinstance(a, str) and b is None and a not in ("REGION", "ZONES", "ATO Name", "State Level RNA") and not _is_tech_separator(a) and not _is_network_row(a):
            key = norm_punct(a)
            if key in TOWERCO_TITLE_MAP:
                current_owner, current_subvendor = TOWERCO_TITLE_MAP[key]
                current_tech = None

        i += 1

    return blocks


def _update_towercos_summary(ws, day_list: list[tuple[dt.date, pd.DataFrame]], correct: bool) -> None:
    last_row = ws.Cells.SpecialCells(XL_LAST_CELL).Row
    blocks = _parse_towercos_blocks(ws, last_row)
    log.info(f"    Towercos Summary: identified {len(blocks)} blocks.")

    for target_date, df in day_list:
        col, mtd_col, month_cols, inserted = _sync_column(ws, [1], target_date, has_mtd=True, correct=correct)
        n = 0
        for block in blocks:
            tech_mask = df["technology"] == block["tech"]
            owner_mask = tech_mask & (df["owner"] == block["owner"])
            if block["sub_vendor"]:
                owner_mask = owner_mask & (df["sub_vendor"] == block["sub_vendor"])

            _write_value(ws, block["network_row"], col, weighted_mean(df, owner_mask), mtd_col, month_cols)
            n += 1
            for r in block["region_rows"]:
                mask = owner_mask & (df["region"] == norm(ws.Cells(r, 1).Value))
                _write_value(ws, r, col, weighted_mean(df, mask), mtd_col, month_cols)
                n += 1
            for r in block["zone_rows"]:
                mask = owner_mask & (df["zone"] == norm(ws.Cells(r, 1).Value))
                _write_value(ws, r, col, weighted_mean(df, mask), mtd_col, month_cols)
                n += 1
            for r in block["ato_rows"]:
                subzone = ws.Cells(r, 2).Value
                if subzone is None:
                    continue
                mask = owner_mask & (df["sub_zone"] == norm(subzone))
                _write_value(ws, r, col, weighted_mean(df, mask), mtd_col, month_cols)
                n += 1
            for r in block["state_rows"]:
                mask = owner_mask & (df["state"] == norm(ws.Cells(r, 1).Value))
                _write_value(ws, r, col, weighted_mean(df, mask), mtd_col, month_cols)
                n += 1
        verb = "corrected" if not inserted else "inserted"
        log.info(f"    Towercos Summary: {verb} column {col_letter(col)} ({target_date:%d-%b-%Y}); {n} cells; MTD refreshed.")


_SHEET_UPDATERS = {
    "LGA LEVEL": _update_lga_level,
    "ATO CELL COUNT <99 & <90": _update_ato_cell_count,
    "ATO": _update_ato,
    "Towercos Summary": _update_towercos_summary,
}


# ── Excel phase (called from report_build.py's open session, or standalone) ──
def apply_updates(excel, wb, updates: dict[str, list[tuple[dt.date, pd.DataFrame]]], correct: bool = False) -> None:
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
    parser = argparse.ArgumentParser(description="GENERIC MNO RNA summary sheets builder (standalone catch-up)")
    parser.add_argument(
        "--config", type=Path, default=Path(__file__).resolve().parents[2] / "config" / "config.yaml",
        help="Path to config.yaml (default: <repo root>/config/config.yaml)",
    )
    parser.add_argument("--dry-run", action="store_true",
                        help="Compute and print values without modifying the workbook.")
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
        log.info("All 4 summary sheets already up to date — nothing to insert.")
        return
    for name, day_list in updates.items():
        if day_list:
            log.info(f"{name}: {len(day_list)} day(s) pending — {', '.join(f'{d:%d-%b-%Y}' for d, _ in day_list)}")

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
