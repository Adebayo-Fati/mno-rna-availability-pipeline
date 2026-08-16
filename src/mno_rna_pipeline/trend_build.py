"""
GENERIC MNO RNA Trend Sheet Builder
----------------------------------------
Computes the ~90 aggregate rows of the "Global&Vendor Wise Trend" sheet
(global / vendor / towerco / sub-vendor / regional / Lagos / town-category
availability) for every day not yet present in the sheet, straight from the
GMNO_RNA database — one grouped scan of fact_performance joined to the
dimension tables per day — then inserts one date column per day just before
the MTD column via Excel COM, refreshing MTD and relabeling it across a
month rollover.

Replaces the standalone report_build2.py, which recomputed these aggregates
by reading the CA sheets back OUT of the workbook (a multi-million-cell COM
read + ~50 pandas mask passes). The DB already holds status, vendor,
sub-vendor, owner, region, city and town category for every cell, so the
whole aggregation collapses to one set-based query returning a few thousand
pre-grouped sums/counts, combined here in a single pass.

Deliberate semantic difference from the Excel-driven original: dimension
text is trimmed at ingest (pipeline.clean_str), so an owner like
"LL Powered " (trailing space) counts under LL Powered instead of falling
into "Others" the way Excel's untrimmed AVERAGEIFS matching did.

report_build.py calls this inside its Excel session (both build and
--correct modes). It is also runnable standalone to catch the Trend sheet
up without touching the CA sheets:

Usage:
    python trend_build.py [--config path/to/config.yaml] [--dry-run]
"""
from __future__ import annotations

import argparse
import datetime as dt
import logging
import shutil
import sys
from pathlib import Path

import win32com.client as win32
from pyxlsb import open_workbook as open_xlsb

try:
    from .pipeline import load_config, get_readonly_connection
except ImportError:
    from pipeline import load_config, get_readonly_connection

log = logging.getLogger(__name__)

TREND_SHEET = "Global&Vendor Wise Trend"

XL_CALCULATION_MANUAL = -4135
XL_LAST_CELL = 11
XL_PASTE_FORMATS = -4122

# Writing a Python datetime straight into a cell via COM shifts it by the local
# DST offset (pywin32 date marshaling quirk) — writing the raw Excel serial
# number instead round-trips exactly.
EXCEL_EPOCH = dt.date(1899, 12, 30)

# Row-1 scan width when locating the MTD column. The sheet grows one column per
# day (~197 as of Jul 2026), so 2000 covers several more years for the cost of
# a single bulk read.
MAX_SCAN_COL = 2000

REGIONS = ["LAGOS", "WEST", "NORTH EAST", "NORTH WEST", "SOUTH SOUTH", "SOUTH EAST"]
TECHS = ("2G", "3G", "4G", "5G")

VENDORS = {"huawei": "Huawei", "zte": "ZTE", "nokia": "Nokia"}
TOWN_CATS = {"rest of urban": "Rest of Urban", "ron": "RON", "top 5": "Top 5"}
TOWERCO_MAP = {"i h s": "I H S", "atc": "ATC", "ll powered": "LL Powered", "eastcastle": "Eastcastle"}
PAT_OWNERS = {"pat", "swap"}
SUBVENDORS = {"ipt": "IPT", "carville": "CARVILLE", "ll powered": "LL Powered", "watt": "Watt"}
# IPT/CARVILLE/Watt in the original workbook are matched purely by sub-vendor
# tag (AVERAGEIFS on the Sub Vendor column only, no owner criterion) -- unlike
# "LL Powered"/"Others" here, which have no live reference formula to confirm
# against and stay scoped to Generic MNO-owned cells as before.
SUBVENDOR_UNGATED = {"ipt": "IPT", "carville": "CARVILLE", "watt": "Watt"}

# Row numbers in the Trend sheet, verified against the live Database Template
# (2026-07-17). Rows 3, 4, 19-29 (TCA / TCH-Gap blocks) and 15, 33 (NGE/
# Ericsson vendor rows, no matching data) are intentionally absent.
ROWS = {
    "global_rna": {"2G": 2, "3G": 5, "4G": 6, "5G": 8},
    "global_combined": 7,
    "excl_ll_2g": 10,
    "gmno_owned": 11,
    "lagos_og": {"2G": 48, "3G": 49, "4G": 50, "5G": 51},
    "vendor": {
        "2G": {"Huawei": 14, "ZTE": 16, "Nokia": 17},
        "3G": {"Huawei": 32, "ZTE": 34, "Nokia": 35},
        "4G": {"Huawei": 38, "ZTE": 39, "Nokia": 40},
        "5G": {"Huawei": 43, "ZTE": 44, "Nokia": 45},
    },
    "towerco": {
        "I H S": 54, "ATC": 55, "PAT": 56, "LL Powered": 57, "Eastcastle": 58,
        "Others": 59, "Generic MNO Owned Site": 60,
    },
    "gmno_subvendor": {"IPT": 61, "CARVILLE": 62, "LL Powered": 63, "Others": 64, "Watt": 65},
    "regional_combined": {r: 68 + i for i, r in enumerate(REGIONS)},
    "regional_gmno_owned": {r: 76 + i for i, r in enumerate(REGIONS)},
    "regional_level": {
        "2G": {r: 84 + i for i, r in enumerate(REGIONS)},
        "3G": {r: 92 + i for i, r in enumerate(REGIONS)},
        "4G": {r: 100 + i for i, r in enumerate(REGIONS)},
        "5G": {r: 108 + i for i, r in enumerate(REGIONS)},
    },
    "town_cat": {
        "Rest of Urban": {"2G": 116, "3G": 117, "4G": 118, "5G": 119},
        "RON": {"2G": 122, "3G": 123, "4G": 124},
        "Top 5": {"2G": 127, "3G": 128, "4G": 129, "5G": 130},
    },
}

# Section-title rows: every date column echoes its own header date into these
# rows (a repeated visual stamp, unrelated to the computed metrics). Rows 19
# and 25 (Vendor Wise TCA / TCH-Gap headers) are hidden rows and deliberately
# excluded — nothing is ever written to a hidden row.
SECTION_HEADER_ROWS = [13, 31, 37, 42, 47, 53, 67, 75, 83, 91, 99, 107, 115, 121, 126]

MTD_LABEL_ROWS = [1, *SECTION_HEADER_ROWS]  # everywhere the "MTD (Mon'YY)" text is echoed

# One grouped scan per day: every distinct dimension combination with its
# value sum + count, so any subset mean is exactly recoverable downstream.
# Mirrors the CA-sheet semantics: only 'On Air' cells with a numeric value.
# c.in_ca_sheet excludes cells that exist in dim_cell but never appear on any
# "N CA" sheet (TCA-only or auto-registered-from-raw-data cells) — without it,
# "Global RNA" pulls in a population the CA sheets themselves don't show,
# which can shift the average noticeably. Example from 2026-07-19: the 2G CA
# sheet has 51,505 cells (50,446 On Air, avg 99.33%); the DB's technology='2G'
# set has 1,163 more, 982 of them On Air but averaging only 72.68%, which
# dragged the unfiltered DB-wide average down to 98.82%. Applies uniformly
# across all four technologies, confirmed 2026-07-20 — not a 2G-only fix.
TREND_GROUP_SQL = """
    SELECT c.technology,
           LOWER(COALESCE(c.vendor, ''))     AS vendor,
           LOWER(COALESCE(s.site_owner, '')) AS owner,
           LOWER(COALESCE(c.sub_vendor, '')) AS sub_vendor,
           LOWER(COALESCE(g.region, ''))     AS region,
           LOWER(COALESCE(s.town_cat, ''))   AS town_cat,
           (LOWER(COALESCE(g.city, '')) = 'lagos') AS is_lagos,
           SUM(f.rna_value)   AS value_sum,
           COUNT(f.rna_value) AS value_count
    FROM fact_performance f
    JOIN dim_rna  r ON r.rna_id  = f.rna_id  AND r.rna_code = 'AVAILABILITY'
    JOIN dim_cell c ON c.cell_id = f.cell_id AND c.status   = 'On Air' AND c.in_ca_sheet
    LEFT JOIN dim_site      s ON s.site_id      = c.site_id
    LEFT JOIN dim_geography g ON g.geography_id = s.geography_id
    WHERE f.date = %s AND f.rna_value IS NOT NULL
    GROUP BY 1, 2, 3, 4, 5, 6, 7
"""

PENDING_DATES_SQL = """
    SELECT DISTINCT f.date
    FROM fact_performance f
    JOIN dim_rna r ON r.rna_id = f.rna_id
    WHERE r.rna_code = 'AVAILABILITY' AND f.rna_value IS NOT NULL AND f.date > %s
    ORDER BY f.date
"""


def to_excel_serial(d: dt.date) -> int:
    return (d - EXCEL_EPOCH).days


def col_letter(c: int) -> str:
    s = ""
    while c > 0:
        c, r = divmod(c - 1, 26)
        s = chr(65 + r) + s
    return s


def _cell_date(value) -> dt.date | None:
    """COM returns date-formatted cells as pywintypes.datetime; pyxlsb returns
    raw serials — normalize both to a plain date."""
    if isinstance(value, dt.datetime):
        return dt.date(value.year, value.month, value.day)
    if isinstance(value, (int, float)):
        return EXCEL_EPOCH + dt.timedelta(days=int(value))
    return None


# ── DB aggregation ────────────────────────────────────────────────────────────
class _Agg:
    __slots__ = ("s", "n")

    def __init__(self):
        self.s = 0.0
        self.n = 0

    def add(self, s: float, n: int) -> None:
        self.s += s
        self.n += n

    @property
    def mean(self) -> float | None:
        return self.s / self.n if self.n else None


def pending_dates(conn, since: dt.date) -> list[dt.date]:
    with conn.cursor() as cur:
        cur.execute(PENDING_DATES_SQL, (since,))
        return [row[0] for row in cur.fetchall()]


def compute_row_values(conn, target_date: dt.date) -> dict[int, float | str | None]:
    """{sheet row -> value} for one day, from a single grouped DB scan routed
    through every breakdown bucket in one pass."""
    with conn.cursor() as cur:
        cur.execute(TREND_GROUP_SQL, (target_date,))
        groups = cur.fetchall()

    g = {t: _Agg() for t in TECHS}
    lagos = {t: _Agg() for t in TECHS}
    vend = {(t, lbl): _Agg() for t in TECHS for lbl in VENDORS.values()}
    reg = {(t, r): _Agg() for t in TECHS for r in REGIONS}
    town = {(t, c): _Agg() for t in TECHS for c in TOWN_CATS.values()}
    excl_ll, gmno_owned = _Agg(), _Agg()
    towerco = {lbl: _Agg() for lbl in ("I H S", "ATC", "PAT", "LL Powered", "Eastcastle", "Others")}
    subv = {lbl: _Agg() for lbl in ("IPT", "CARVILLE", "LL Powered", "Watt", "Others")}
    reg_gmno = {r: _Agg() for r in REGIONS}
    region_by_lc = {r.lower(): r for r in REGIONS}

    for tech, vendor, owner, sub_vendor, region, town_cat, is_lagos, vsum, vcount in groups:
        if tech not in g:
            continue
        vsum, vcount = float(vsum), int(vcount)
        r = region_by_lc.get(region)

        g[tech].add(vsum, vcount)
        if is_lagos:
            lagos[tech].add(vsum, vcount)
        if (v_lbl := VENDORS.get(vendor)):
            vend[(tech, v_lbl)].add(vsum, vcount)
        if r:
            reg[(tech, r)].add(vsum, vcount)
        if (tc := TOWN_CATS.get(town_cat)):
            town[(tech, tc)].add(vsum, vcount)

        if tech == "2G":
            if owner != "ll powered":
                excl_ll.add(vsum, vcount)
            if (sv_lbl := SUBVENDOR_UNGATED.get(sub_vendor)):
                subv[sv_lbl].add(vsum, vcount)
            if owner == "generic mno":
                gmno_owned.add(vsum, vcount)
                if sub_vendor not in SUBVENDOR_UNGATED:
                    subv[SUBVENDORS.get(sub_vendor, "Others")].add(vsum, vcount)
                if r:
                    reg_gmno[r].add(vsum, vcount)
            elif (t_lbl := TOWERCO_MAP.get(owner)):
                towerco[t_lbl].add(vsum, vcount)
            elif owner in PAT_OWNERS:
                towerco["PAT"].add(vsum, vcount)
            else:
                towerco["Others"].add(vsum, vcount)

    values: dict[int, float | str | None] = {}

    for tech, row in ROWS["global_rna"].items():
        values[row] = g[tech].mean if g[tech].mean is not None else "NA"

    combined = [g[t].mean for t in ("2G", "3G", "4G") if g[t].mean is not None]
    values[ROWS["global_combined"]] = (sum(combined) / len(combined)) if combined else "NA"

    values[ROWS["excl_ll_2g"]] = excl_ll.mean if excl_ll.mean is not None else "NA"
    values[ROWS["gmno_owned"]] = gmno_owned.mean if gmno_owned.mean is not None else "NA"

    for tech, row in ROWS["lagos_og"].items():
        m = lagos[tech].mean
        values[row] = m if m is not None else "NA"

    for tech, vendors in ROWS["vendor"].items():
        for lbl, row in vendors.items():
            m = vend[(tech, lbl)].mean
            values[row] = m if m is not None else "NA"

    for lbl, row in ROWS["towerco"].items():
        m = gmno_owned.mean if lbl == "Generic MNO Owned Site" else towerco[lbl].mean
        values[row] = m if m is not None else "NA"

    for lbl, row in ROWS["gmno_subvendor"].items():
        m = subv[lbl].mean
        values[row] = m if m is not None else "NA"

    for r, row in ROWS["regional_combined"].items():
        vals = [reg[(t, r)].mean for t in TECHS if reg[(t, r)].mean is not None]
        values[row] = sum(vals) / len(vals) if vals else "NA"

    for r, row in ROWS["regional_gmno_owned"].items():
        m = reg_gmno[r].mean
        values[row] = m if m is not None else "NA"

    for tech, regions in ROWS["regional_level"].items():
        for r, row in regions.items():
            m = reg[(tech, r)].mean
            values[row] = m if m is not None else "NA"

    for cat, techs in ROWS["town_cat"].items():
        for tech, row in techs.items():
            m = town[(tech, cat)].mean
            values[row] = m if m is not None else "NA"

    return values


def read_trend_last_date(template_path: Path) -> dt.date | None:
    """Newest date column already in the Trend sheet, read cheaply via pyxlsb
    (no Excel needed). None if the sheet or its MTD column is missing."""
    with open_xlsb(str(template_path)) as wb:
        if TREND_SHEET not in wb.sheets:
            return None
        with wb.get_sheet(TREND_SHEET) as sh:
            row1 = {c.c: c.v for c in next(sh.rows())}
    mtd_col = next(
        (c for c in sorted(row1) if isinstance(row1[c], str) and "mtd" in row1[c].lower()),
        None,
    )
    if mtd_col is None:
        return None
    return _cell_date(row1.get(mtd_col - 1))


def prepare_updates(conn, template_path: Path, target_date: dt.date,
                    correct: bool = False) -> list[tuple[dt.date, dict]]:
    """DB phase: everything apply_updates() will need, computed before Excel
    opens so the connection can be closed first. In correct mode only
    target_date is recomputed; otherwise every DB day newer than the Trend
    sheet's last column is prepared (multi-day backfill in one run)."""
    since = read_trend_last_date(template_path)
    if since is None:
        log.warning(f"  '{TREND_SHEET}' sheet (or its MTD column) not found — skipping Trend step.")
        return []

    dates = [target_date] if correct else pending_dates(conn, since)
    if not dates:
        log.info("  Trend sheet already up to date.")
    return [(d, compute_row_values(conn, d)) for d in dates]


# ── Excel writing (COM) ───────────────────────────────────────────────────────
def _locate_mtd(ws, target: dt.date):
    row1 = ws.Range(ws.Cells(1, 2), ws.Cells(1, MAX_SCAN_COL)).Value[0]
    mtd_col = next(
        (c for c, v in enumerate(row1, start=2) if isinstance(v, str) and "mtd" in v.lower()),
        None,
    )
    if mtd_col is None:
        raise RuntimeError(f"No MTD column found in '{TREND_SHEET}' header row.")
    last_date_col = mtd_col - 1
    last_date = _cell_date(ws.Cells(1, last_date_col).Value)
    month_cols = [
        c for c, v in enumerate(row1, start=2)
        if c < mtd_col and (d := _cell_date(v)) is not None
        and d.year == target.year and d.month == target.month
    ]
    return mtd_col, last_date_col, last_date, month_cols


def _relabel_mtd_if_new_month(ws, mtd_col: int, target: dt.date) -> str | None:
    """Month rollover: rewrite the MTD label at row 1 and every visible
    section-header echo row (never hidden rows — MTD_LABEL_ROWS excludes
    19/25). The month averaging window resets implicitly, since month_cols
    only matches target's year/month."""
    new_label = f"MTD ({target:%b'%y})"
    if ws.Cells(1, mtd_col).Value == new_label:
        return None
    for row in MTD_LABEL_ROWS:
        ws.Cells(row, mtd_col).Value = new_label
    return new_label


def _write_column(ws, row_values: dict, target: dt.date, col: int, mtd_col: int,
                  month_block, month_lo: int, exclude_col: int | None) -> None:
    """Write one date column's values + recompute MTD in the same pass.
    month_block holds every same-month date column's values (read in one bulk
    call); exclude_col drops a stale column from the MTD average when
    overwriting in place (correct mode)."""
    last_row = ws.Cells.SpecialCells(XL_LAST_CELL).Row
    existing_mtd = [v for (v,) in ws.Range(ws.Cells(1, mtd_col), ws.Cells(last_row, mtd_col)).Value]

    serial = to_excel_serial(target)
    new_vals: list = [None] * last_row
    new_vals[0] = serial  # row 1 header; the bulk write below would otherwise blank it
    for row in SECTION_HEADER_ROWS:
        new_vals[row - 1] = serial

    for row, value in row_values.items():
        idx = row - 1
        new_vals[idx] = value
        if isinstance(value, str):
            continue  # "NA" rows: leave MTD as-is rather than average text
        month_vals = []
        if month_block:
            for j, v in enumerate(month_block[idx - 1]):  # block starts at sheet row 2
                if exclude_col is not None and month_lo + j == exclude_col:
                    continue
                if isinstance(v, (int, float)):
                    month_vals.append(v)
        if isinstance(value, (int, float)):
            month_vals.append(value)
        if month_vals:
            existing_mtd[idx] = sum(month_vals) / len(month_vals)

    ws.Range(ws.Cells(1, col), ws.Cells(last_row, col)).Value = [[v] for v in new_vals]
    ws.Range(ws.Cells(1, mtd_col), ws.Cells(last_row, mtd_col)).Value = [[v] for v in existing_mtd]


def _month_block(ws, month_cols: list[int]):
    if not month_cols:
        return [], 0
    last_row = ws.Cells.SpecialCells(XL_LAST_CELL).Row
    block = ws.Range(ws.Cells(2, month_cols[0]), ws.Cells(last_row, month_cols[-1])).Value
    return block, month_cols[0]


def apply_updates(excel, wb, updates: list[tuple[dt.date, dict]], correct: bool = False) -> None:
    """Insert (or, in correct mode, overwrite) one Trend column per prepared
    day, oldest first, refreshing MTD after each. Skips days already present;
    a correction whose column is missing falls back to a plain insert."""
    try:
        ws = wb.Sheets(TREND_SHEET)
    except Exception:
        log.warning(f"    Sheet '{TREND_SHEET}' not found in workbook — skipping Trend update.")
        return

    for target, row_values in sorted(updates, key=lambda u: u[0]):
        mtd_col, last_date_col, last_date, month_cols = _locate_mtd(ws, target)

        if last_date is not None and last_date >= target:
            if correct and last_date == target:
                block, lo = _month_block(ws, month_cols)
                _write_column(ws, row_values, target, last_date_col, mtd_col,
                              block, lo, exclude_col=last_date_col)
                log.info(f"    Trend: corrected column {col_letter(last_date_col)} "
                         f"({target:%d-%b-%Y}) in place; MTD recomputed.")
            else:
                log.info(f"    Trend: column for {target:%d-%b-%Y} already present — skipping.")
            continue

        relabeled = _relabel_mtd_if_new_month(ws, mtd_col, target)
        if relabeled:
            log.info(f"    Trend: month rollover — MTD relabeled to {relabeled!r}.")

        ws.Columns(mtd_col).Insert()  # shifts MTD (and everything after) one right
        new_col, new_mtd_col = mtd_col, mtd_col + 1
        ws.Columns(last_date_col).Copy()
        ws.Columns(new_col).PasteSpecial(XL_PASTE_FORMATS)
        excel.CutCopyMode = False

        block, lo = _month_block(ws, month_cols)  # cols < mtd_col: unaffected by the insert
        _write_column(ws, row_values, target, new_col, new_mtd_col, block, lo, exclude_col=None)
        log.info(f"    Trend: inserted column {col_letter(new_col)} ({target:%d-%b-%Y}); "
                 f"MTD refreshed in {col_letter(new_mtd_col)}.")


# ── Standalone CLI ────────────────────────────────────────────────────────────
def main() -> None:
    logging.basicConfig(
        level=logging.INFO,
        format="%(asctime)s [%(levelname)s] %(message)s",
        handlers=[logging.StreamHandler(sys.stdout)],
    )
    parser = argparse.ArgumentParser(description="GENERIC MNO RNA Trend sheet builder (standalone catch-up)")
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

    since = read_trend_last_date(template)
    if since is None:
        sys.exit(f"'{TREND_SHEET}' sheet (or its MTD column) not found in {template.name}.")
    log.info(f"Trend sheet's newest existing column: {since:%d-%b-%Y}")

    conn = get_readonly_connection(cfg)
    try:
        dates = pending_dates(conn, since)
        updates = [(d, compute_row_values(conn, d)) for d in dates]
    finally:
        conn.close()

    if not updates:
        log.info("Trend sheet already up to date — nothing to insert.")
        return
    log.info(f"{len(updates)} day(s) to insert: {', '.join(f'{d:%d-%b-%Y}' for d, _ in updates)}")

    if args.dry_run:
        for d, row_values in updates:
            log.info(f"[DRY RUN] {d:%d-%b-%Y} — {len(row_values)} rows:")
            for row in sorted(row_values):
                v = row_values[row]
                log.info(f"  row {row:>3}: {f'{v:.4f}' if isinstance(v, float) else v}")
        log.info("[DRY RUN] No changes made to the workbook.")
        return

    lock_file = template.parent / f"~${template.name}"
    if lock_file.exists():
        sys.exit(f"'{template.name}' appears to be open in Excel ({lock_file.name} exists). Close it and re-run.")

    # DispatchEx: a fresh, isolated Excel process — never collides with an
    # interactive session the user may have open.
    excel = win32.DispatchEx("Excel.Application")
    excel.Visible = False
    excel.DisplayAlerts = False
    excel.ScreenUpdating = False
    try:
        wb = excel.Workbooks.Open(str(template))
        excel.Calculation = XL_CALCULATION_MANUAL
        try:
            apply_updates(excel, wb, updates)
            wb.Save()
            log.info(f"Saved {template.name} after {len(updates)} day(s).")
        finally:
            wb.Close(SaveChanges=False)
    finally:
        excel.Quit()

    # Keep the delivered artifact consistent: refresh the dated snapshot for
    # the newest day so it includes the Trend column just written.
    latest = max(d for d, _ in updates)
    snapshot = Path(cfg["paths"]["report_output_dir"]) / f"{template.stem} {latest:%d%m%Y}{template.suffix}"
    shutil.copy2(template, snapshot)
    log.info(f"Report Output snapshot refreshed: {snapshot.name}")


if __name__ == "__main__":
    main()
