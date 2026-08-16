"""
GENERIC MNO RNA Excel Report Builder
--------------------------------------
Daily rolling-window update for the CA/TCA sheets (2G CA, 3G CA, 4G CA,
5G CA, TCA) in the live Database Template workbook:
  - drop the oldest trailing date column, append a new one with that day's
    derived RNA display value ('B' locked / 'NR' not reporting / real
    number otherwise), copying formatting from the adjacent date column
  - overwrite the sheet's Status column with the freshly computed
    dim_cell.status for each cell
Per sheet, skipped (not shifted) if its last column's date is already >=
target_date — shift_sheet has no other way to know a rerun for the same
day is a no-op, and running it anyway silently doubles that day's column
and permanently drops the oldest one (History too, since append_sheet has
the same blind spot — the dropped column isn't recoverable from History
either once it's gone from the Template, since History only starts
appending from whatever day the pipeline first ran).

In the same Excel session it also updates, set-based from the database:
  - "Global&Vendor Wise Trend" via trend_build.py
  - LGA LEVEL, Towercos Summary, ATO CELL COUNT <99 & <90, and ATO via
    summary_build.py
  - Regional Level, State Level, Zone Level, Sub Zone Level, City Level
    Trend, Site Class Trend, Time Band RNA via geo_trend_build.py
One new date column per DB day not yet in each sheet, MTD refreshed where
applicable, month rollover handled. All are cumulative in the Template, so
History needs no separate handling for them.

Also shifts (not appends to) two fixed-width dashboard sheets via
dashboard_build.py — CITY LEVEL DASHBOARD and AVAILABILITY DASHBOARD — which
only ever show the 2 most recent days (+ MTD for the latter); see that
module's docstring for the shift mechanic. These aren't cumulative, so like
the CA sheets they carry the same rerun guard. By design they have no
History counterpart — each shift simply overwrites Day1 for good, a plain
2-day rolling view with no archive, confirmed as the intended behavior.

Also maintains two more artifacts from the same day's values:
  - History/<template filename> — same 5 sheets, but columns are NEVER
    deleted; a new day's column is appended forever (row/column growth is
    a known, deferred concern). Seeded by copying the Database Template
    the first time this runs.
  - Report Output/<template stem> DDMMYYYY.<ext> — a dated snapshot copy
    of the freshly updated Database Template, one new file per day.

All Excel manipulation goes through real Excel via COM (pywin32), not
openpyxl/pyxlsb — pyxlsb cannot write at all, and .xlsb can't be written by
any pure-Python library. Driving Excel directly is also the only way to
guarantee zero formatting loss, and it's fast: benchmarked at ~24s total
for open + shift all 5 sheets + save on the real ~500K-row tracker file.

Usage:
    python report_build.py [--config path/to/config.yaml] [--date YYYY-MM-DD]
"""

import argparse
import logging
import shutil
import sys
from datetime import date, datetime, timedelta
from pathlib import Path
from typing import Optional

import win32com.client as win32

try:
    from . import dashboard_build
    from . import geo_trend_build
    from . import summary_build
    from . import trend_build
    from .pipeline import load_config, get_readonly_connection
except ImportError:
    import dashboard_build
    import geo_trend_build
    import summary_build
    import trend_build
    from pipeline import load_config, get_readonly_connection

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(message)s",
    handlers=[logging.StreamHandler(sys.stdout)],
)
log = logging.getLogger(__name__)

SHEET_NAMES = ["2G CA", "3G CA", "4G CA", "5G CA", "TCA"]
CELL_ID_HEADER = "Cell ID"
STATUS_HEADER = "Status"

EXCEL_EPOCH = date(1899, 12, 30)


def date_to_serial(d: date) -> int:
    return (d - EXCEL_EPOCH).days


def _cell_to_date(value) -> Optional[date]:
    """Excel COM returns date-formatted cells as pywintypes.datetime, not the
    raw serial we wrote — normalize both possible read-back shapes to a
    plain date for comparison."""
    if value is None:
        return None
    if isinstance(value, (int, float)):
        return EXCEL_EPOCH + timedelta(days=int(value))
    if hasattr(value, "year"):
        return date(value.year, value.month, value.day)
    return None


def _last_column_date(ws) -> Optional[date]:
    n_cols = ws.UsedRange.Columns.Count
    return _cell_to_date(ws.Cells(1, n_cols).Value)


def resolve_target_date(conn, explicit_date: Optional[date]) -> date:
    if explicit_date:
        return explicit_date
    with conn.cursor() as cur:
        cur.execute("SELECT MAX(date) FROM fact_performance")
        row = cur.fetchone()
    if not row or row[0] is None:
        raise RuntimeError("fact_performance is empty — run pipeline.py first.")
    return row[0]


def load_cell_status_value_map(conn, target_date: date) -> dict:
    """{cell_id: (status, rna_value)} for every cell, using that day's
    AVAILABILITY reading (NULL if none)."""
    with conn.cursor() as cur:
        cur.execute(
            """
            SELECT c.cell_id, c.status, f.rna_value
            FROM dim_cell c
            LEFT JOIN (
                SELECT f.cell_id, f.rna_value
                FROM fact_performance f
                JOIN dim_rna r ON r.rna_id = f.rna_id
                WHERE f.date = %s AND r.rna_code = 'AVAILABILITY'
            ) f ON f.cell_id = c.cell_id
            """,
            (target_date,),
        )
        return {cell_id: (status, rna_value) for cell_id, status, rna_value in cur.fetchall()}


def derive_display_value(status: Optional[str], rna_value):
    if status == "Locked":
        return "B"
    if status == "Not Reporting":
        return "NR"
    return float(rna_value) if rna_value is not None else None


def _find_col(header_values, name: str) -> int:
    for i, v in enumerate(header_values, start=1):
        if v == name:
            return i
    raise RuntimeError(f"Column '{name}' not found in header: {header_values}")


def _row_values_for_sheet(ws, cell_id_col: int, n_rows: int, cell_map: dict):
    cell_ids = [row[0] for row in ws.Range(ws.Cells(2, cell_id_col), ws.Cells(n_rows, cell_id_col)).Value]

    missing = 0
    new_col_values = []
    status_values = []
    for cid in cell_ids:
        status, rna_value = cell_map.get(cid, (None, None))
        if cid not in cell_map:
            missing += 1
        new_col_values.append([derive_display_value(status, rna_value)])
        status_values.append([status or ""])

    if missing:
        log.warning(f"    {missing:,} cell(s) in sheet not found in dim_cell — left blank.")

    return new_col_values, status_values


def shift_sheet(excel, ws, cell_map: dict, new_date_serial: int) -> None:
    """Rolling window: delete oldest trailing date column, append a new one."""
    used = ws.UsedRange
    n_rows = used.Rows.Count
    n_cols = used.Columns.Count

    header = list(ws.Range(ws.Cells(1, 1), ws.Cells(1, n_cols)).Value[0])
    cell_id_col = _find_col(header, CELL_ID_HEADER)
    status_col = _find_col(header, STATUS_HEADER)

    oldest_date_col = n_cols - 6  # 7 trailing date columns -> oldest is 7th from the end
    last_col = n_cols

    ws.Columns(oldest_date_col).Delete()

    new_col = last_col       # now-empty, freed by the delete shifting everything left by 1
    prev_col = last_col - 1  # the (now) last existing date column

    ws.Columns(prev_col).Copy()
    ws.Columns(new_col).PasteSpecial(Paste=win32.constants.xlPasteFormats)
    excel.CutCopyMode = False

    ws.Cells(1, new_col).Value = new_date_serial

    new_col_values, status_values = _row_values_for_sheet(ws, cell_id_col, n_rows, cell_map)
    ws.Range(ws.Cells(2, new_col), ws.Cells(n_rows, new_col)).Value = new_col_values
    ws.Range(ws.Cells(2, status_col), ws.Cells(n_rows, status_col)).Value = status_values


def append_sheet(excel, ws, cell_map: dict, new_date_serial: int) -> None:
    """History: never delete — just append a new trailing date column."""
    used = ws.UsedRange
    n_rows = used.Rows.Count
    n_cols = used.Columns.Count

    header = list(ws.Range(ws.Cells(1, 1), ws.Cells(1, n_cols)).Value[0])
    cell_id_col = _find_col(header, CELL_ID_HEADER)
    status_col = _find_col(header, STATUS_HEADER)

    prev_col = n_cols
    new_col = n_cols + 1

    ws.Columns(prev_col).Copy()
    ws.Columns(new_col).PasteSpecial(Paste=win32.constants.xlPasteFormats)
    excel.CutCopyMode = False

    ws.Cells(1, new_col).Value = new_date_serial

    new_col_values, status_values = _row_values_for_sheet(ws, cell_id_col, n_rows, cell_map)
    ws.Range(ws.Cells(2, new_col), ws.Cells(n_rows, new_col)).Value = new_col_values
    ws.Range(ws.Cells(2, status_col), ws.Cells(n_rows, status_col)).Value = status_values


def correct_last_column(ws, cell_map: dict, expected_date: date) -> None:
    """Overwrite an already-written date column in place (values + Status),
    without shifting the window — for correcting bad data after fixing an
    ingestion bug. Refuses to run if the last column isn't the expected
    date, so it can't silently clobber the wrong column."""
    used = ws.UsedRange
    n_rows = used.Rows.Count
    n_cols = used.Columns.Count

    header = list(ws.Range(ws.Cells(1, 1), ws.Cells(1, n_cols)).Value[0])
    cell_id_col = _find_col(header, CELL_ID_HEADER)
    status_col = _find_col(header, STATUS_HEADER)

    last_col = n_cols
    actual_date = _cell_to_date(ws.Cells(1, last_col).Value)
    if actual_date != expected_date:
        raise RuntimeError(
            f"Last column date {actual_date!r} != expected {expected_date} — "
            "refusing to overwrite; sheet may already be in an unexpected state."
        )

    new_col_values, status_values = _row_values_for_sheet(ws, cell_id_col, n_rows, cell_map)
    ws.Range(ws.Cells(2, last_col), ws.Cells(n_rows, last_col)).Value = new_col_values
    ws.Range(ws.Cells(2, status_col), ws.Cells(n_rows, status_col)).Value = status_values


def correct_report(template_path: Path, history_dir: Path, report_output_dir: Path,
                    cell_map: dict, target_date: date, trend_updates: list, summary_updates: dict,
                    geo_updates: dict, dashboard_updates: dict) -> None:
    """Fix already-written data for target_date in place — Template and
    History's last column get overwritten (values + Status), with no
    column delete/insert, so no day is lost from the rolling window and
    no extra column gets appended to History."""
    excel = win32.gencache.EnsureDispatch("Excel.Application")
    excel.Visible = False
    excel.DisplayAlerts = False
    excel.ScreenUpdating = False

    try:
        log.info(f"  Opening Database Template: {template_path.name}")
        wb = excel.Workbooks.Open(str(template_path))
        excel.Calculation = win32.constants.xlCalculationManual
        for sheet_name in SHEET_NAMES:
            t0 = datetime.now()
            ws = wb.Sheets(sheet_name)
            correct_last_column(ws, cell_map, target_date)
            log.info(f"    {sheet_name}: corrected in {(datetime.now() - t0).total_seconds():.1f}s")
        if trend_updates:
            trend_build.apply_updates(excel, wb, trend_updates, correct=True)
        if summary_updates:
            summary_build.apply_updates(excel, wb, summary_updates, correct=True)
        if geo_updates:
            geo_trend_build.apply_updates(excel, wb, geo_updates, correct=True)
        if dashboard_updates:
            dashboard_build.apply_updates(excel, wb, dashboard_updates, correct=True)
        wb.Save()
        wb.Close(SaveChanges=False)
        log.info("  Database Template corrected and saved.")

        history_path = history_dir / template_path.name
        if history_path.exists():
            hist_wb = excel.Workbooks.Open(str(history_path))
            for sheet_name in SHEET_NAMES:
                t0 = datetime.now()
                ws = hist_wb.Sheets(sheet_name)
                correct_last_column(ws, cell_map, target_date)
                log.info(f"    History/{sheet_name}: corrected in {(datetime.now() - t0).total_seconds():.1f}s")
            hist_wb.Save()
            hist_wb.Close(SaveChanges=False)
            log.info(f"  History corrected: {history_path.name}")
        else:
            log.warning("  History file not found — skipping correction there.")
    finally:
        excel.Quit()

    dated_name = f"{template_path.stem} {target_date:%d%m%Y}{template_path.suffix}"
    report_output_path = report_output_dir / dated_name
    shutil.copy2(template_path, report_output_path)
    log.info(f"  Report Output snapshot re-written: {report_output_path.name}")


def build_report(template_path: Path, history_dir: Path, report_output_dir: Path,
                  cell_map: dict, target_date: date, trend_updates: list, summary_updates: dict,
                  geo_updates: dict, dashboard_updates: dict) -> None:
    new_date_serial = date_to_serial(target_date)

    excel = win32.gencache.EnsureDispatch("Excel.Application")
    excel.Visible = False
    excel.DisplayAlerts = False
    excel.ScreenUpdating = False

    try:
        # 1. Shift the live Database Template in place
        log.info(f"  Opening Database Template: {template_path.name}")
        wb = excel.Workbooks.Open(str(template_path))
        excel.Calculation = win32.constants.xlCalculationManual  # requires an open workbook to set
        for sheet_name in SHEET_NAMES:
            ws = wb.Sheets(sheet_name)
            if (last := _last_column_date(ws)) is not None and last >= target_date:
                log.info(f"    {sheet_name}: already up to date (last column {last}) — skipping shift.")
                continue
            t0 = datetime.now()
            shift_sheet(excel, ws, cell_map, new_date_serial)
            log.info(f"    {sheet_name}: shifted in {(datetime.now() - t0).total_seconds():.1f}s")
        if trend_updates:
            trend_build.apply_updates(excel, wb, trend_updates)
        if summary_updates:
            summary_build.apply_updates(excel, wb, summary_updates)
        if geo_updates:
            geo_trend_build.apply_updates(excel, wb, geo_updates)
        if dashboard_updates:
            dashboard_build.apply_updates(excel, wb, dashboard_updates)
        wb.Save()
        wb.Close(SaveChanges=False)
        log.info("  Database Template updated and saved.")

        # 2. History: seed on first run, else append a new column (never delete)
        history_path = history_dir / template_path.name
        if not history_path.exists():
            shutil.copy2(template_path, history_path)
            log.info(f"  History seeded from Database Template: {history_path.name}")
        else:
            hist_wb = excel.Workbooks.Open(str(history_path))
            for sheet_name in SHEET_NAMES:
                ws = hist_wb.Sheets(sheet_name)
                if (last := _last_column_date(ws)) is not None and last >= target_date:
                    log.info(f"    History/{sheet_name}: already up to date (last column {last}) — skipping append.")
                    continue
                t0 = datetime.now()
                append_sheet(excel, ws, cell_map, new_date_serial)
                log.info(f"    History/{sheet_name}: appended in {(datetime.now() - t0).total_seconds():.1f}s")
            hist_wb.Save()
            hist_wb.Close(SaveChanges=False)
            log.info(f"  History updated: {history_path.name}")

    finally:
        excel.Quit()

    # 3. Report Output: dated snapshot copy of the freshly updated template
    dated_name = f"{template_path.stem} {target_date:%d%m%Y}{template_path.suffix}"
    report_output_path = report_output_dir / dated_name
    shutil.copy2(template_path, report_output_path)
    log.info(f"  Report Output snapshot written: {report_output_path.name}")


def main() -> None:
    parser = argparse.ArgumentParser(description="GENERIC MNO RNA Excel report builder")
    parser.add_argument(
        "--config",
        type=Path,
        default=Path(__file__).resolve().parents[2] / "config" / "config.yaml",
        help="Path to config.yaml (default: <repo root>/config/config.yaml)",
    )
    parser.add_argument(
        "--date",
        type=str,
        default=None,
        help="Target date YYYY-MM-DD (default: latest date in fact_performance)",
    )
    parser.add_argument(
        "--correct",
        action="store_true",
        help="Overwrite the already-written last column (values + Status) for --date "
             "in place, without shifting the window — use after fixing an ingestion "
             "bug and reloading, to correct data already written for that day.",
    )
    args = parser.parse_args()

    if not args.config.exists():
        log.error(f"Config file not found: {args.config}")
        sys.exit(1)

    cfg = load_config(args.config)
    explicit_date = datetime.strptime(args.date, "%Y-%m-%d").date() if args.date else None

    template_path = Path(cfg["paths"]["report_workbook"])
    history_dir = Path(cfg["paths"]["history_dir"])
    report_output_dir = Path(cfg["paths"]["report_output_dir"])
    history_dir.mkdir(parents=True, exist_ok=True)
    report_output_dir.mkdir(parents=True, exist_ok=True)

    conn = get_readonly_connection(cfg)
    try:
        target_date = resolve_target_date(conn, explicit_date)
        log.info(f"Step 1/2 — Target date: {target_date}")

        cell_map = load_cell_status_value_map(conn, target_date)
        log.info(f"  Loaded status/value for {len(cell_map):,} cells.")

        # Trend/summary aggregates are computed now (DB phase) so the
        # connection can close before Excel opens; the sheet writes happen
        # inside the same Excel session as the CA sheets below.
        trend_updates = trend_build.prepare_updates(
            conn, template_path, target_date, correct=args.correct
        )
        summary_updates = summary_build.prepare_updates(
            conn, template_path, correct=args.correct, target_date=target_date
        )
        geo_updates = geo_trend_build.prepare_updates(
            conn, template_path, correct=args.correct, target_date=target_date
        )
        dashboard_updates = dashboard_build.prepare_updates(
            conn, correct=args.correct, target_date=target_date
        )
    finally:
        conn.close()

    if args.correct:
        log.info("Step 2/2 — Correcting Excel report in place (Template, History, Report Output)...")
        correct_report(template_path, history_dir, report_output_dir, cell_map, target_date, trend_updates, summary_updates, geo_updates, dashboard_updates)
    else:
        log.info("Step 2/2 — Building Excel report (Template, History, Report Output)...")
        build_report(template_path, history_dir, report_output_dir, cell_map, target_date, trend_updates, summary_updates, geo_updates, dashboard_updates)
    log.info("Report build completed successfully.")


if __name__ == "__main__":
    main()
