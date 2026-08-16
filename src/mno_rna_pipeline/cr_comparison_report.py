"""
GENERIC MNO RNA CR Exclusion Comparison Report (one-off)
------------------------------------------------------------
For every cell whose AVAILABILITY value was overridden by CR exclusion
(cr_exclusion.py) on a given date, shows the original raw-workbook daily
value side by side with the exclusion-adjusted value actually loaded into
fact_performance, plus which CR(s) and excluded hours drove the change.

Not part of the daily pipeline — a standalone audit artifact, written to
Report Output as its own workbook (not a sheet bolted onto the live
.xlsb template, which pyxlsb/calamine can't write to anyway).

Usage:
    python cr_comparison_report.py --date YYYY-MM-DD [--config path/to/config.yaml]
"""
from __future__ import annotations

import argparse
import datetime as dt
import logging
import sys
from pathlib import Path

import pandas as pd
from python_calamine import CalamineWorkbook

try:
    from .pipeline import load_config, get_readonly_connection, sheet_rows, _parse_raw_sheet, derive_site_id
    from .cr_exclusion import find_cr_files, parse_cr_file, excluded_hours_by_site, compute_overrides
    from .query.excel_writer import build_excel
except ImportError:
    from pipeline import load_config, get_readonly_connection, sheet_rows, _parse_raw_sheet, derive_site_id
    from cr_exclusion import find_cr_files, parse_cr_file, excluded_hours_by_site, compute_overrides
    sys.path.insert(0, str(Path(__file__).parent / "query"))
    from excel_writer import build_excel

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(message)s",
    handlers=[logging.StreamHandler(sys.stdout)],
)
log = logging.getLogger(__name__)


def _condense_hours(hours: set[int]) -> str:
    """{0,1,2,3,4} -> '00:00-05:00'; non-contiguous sets -> comma-joined ranges."""
    if not hours:
        return ""
    ordered = sorted(hours)
    ranges = []
    start = prev = ordered[0]
    for h in ordered[1:]:
        if h == prev + 1:
            prev = h
            continue
        ranges.append((start, prev))
        start = prev = h
    ranges.append((start, prev))
    return ", ".join(f"{a:02d}:00-{b + 1:02d}:00" for a, b in ranges)


def _original_values(cfg: dict, run_date: dt.date, cell_ids: set[str]) -> dict[str, float]:
    """Re-parses the raw daily workbook exactly as pipeline.py does (same
    highest-wins dedup for any duplicate rows), scoped to just the cells we
    need — the AVAILABILITY value that would have loaded without CR
    exclusion overriding it."""
    path = cfg["paths"]["raw_workbook"]
    wb = CalamineWorkbook.from_path(str(path))
    available = set(wb.sheet_names)
    candidates = []
    for sheet_name, sheet_cfg in cfg["sheet_mappings"].items():
        if sheet_name not in available:
            continue
        records = _parse_raw_sheet(sheet_name, sheet_rows(wb, sheet_name), sheet_cfg, run_date)
        candidates.extend(r for r in records if r["cell_id"] in cell_ids)

    candidates.sort(key=lambda r: (r["rna_value"] is None, -(r["rna_value"] or 0)))
    original: dict[str, float] = {}
    for r in candidates:
        original.setdefault(r["cell_id"], r["rna_value"])
    return original


def build_report(cfg: dict, target_date: dt.date) -> Path | None:
    cr_dir = Path(cfg["paths"]["cr_dir"])
    xlsx, xlsb = find_cr_files(cr_dir, target_date)
    if not xlsx or not xlsb:
        log.info(f"No CR files found for {target_date} — nothing to report.")
        return None

    entries = parse_cr_file(xlsx, target_date)
    if not entries:
        log.info("No valid CR entries — nothing to report.")
        return None

    excluded = excluded_hours_by_site(entries, target_date)
    overrides = compute_overrides(xlsb, excluded)
    if not overrides:
        log.info("No cells were overridden — nothing to report.")
        return None

    cr_ids_by_site: dict[str, set[str]] = {}
    for e in entries:
        for site in e["sites"]:
            cr_ids_by_site.setdefault(site, set()).add(e["cr_id"])

    cell_ids = set(overrides)
    original = _original_values(cfg, target_date, cell_ids)

    conn = get_readonly_connection(cfg)
    try:
        with conn.cursor() as cur:
            cur.execute(
                "SELECT cell_id, site_id, technology, vendor FROM dim_cell WHERE cell_id = ANY(%s)",
                (list(cell_ids),),
            )
            cell_info = {row[0]: {"site_id": row[1], "technology": row[2], "vendor": row[3]}
                         for row in cur.fetchall()}
    finally:
        conn.close()

    rows = []
    for cell_id, windowed_avg in overrides.items():
        info = cell_info.get(cell_id, {})
        site_id = info.get("site_id") or derive_site_id(cell_id)
        orig = original.get(cell_id)
        # Same floor pipeline.py applies: exclusion can only raise a cell's
        # score, never lower it below the raw-workbook value.
        final = windowed_avg if orig is None else max(windowed_avg, orig)
        rows.append({
            "CR ID(s)": ", ".join(sorted(cr_ids_by_site.get(site_id, []))),
            "Site ID": site_id,
            "Cell ID": cell_id,
            "Technology": info.get("technology"),
            "Vendor": info.get("vendor"),
            "CR Window Hours": _condense_hours(excluded.get(site_id, set())),
            "RNA (Raw Workbook)": orig,
            "Windowed Avg (<100 hrs excluded)": windowed_avg,
            "RNA (After Exclusion, Final)": final,
            "Delta": (round(final - orig, 4) if orig is not None else None),
        })

    df = pd.DataFrame(rows).sort_values(["Site ID", "Cell ID"]).reset_index(drop=True)

    report_output_dir = Path(cfg["paths"]["report_output_dir"])
    report_output_dir.mkdir(parents=True, exist_ok=True)
    out_path = report_output_dir / f"CR Exclusion Comparison {target_date:%d%m%Y}.xlsx"
    build_excel(df, out_path, title=f"CR Exclusion Comparison — {target_date:%d %B %Y}")

    log.info(f"{len(df):,} cell(s) written to {out_path}")
    return out_path


def main() -> None:
    parser = argparse.ArgumentParser(description="GENERIC MNO RNA CR exclusion comparison report (one-off)")
    parser.add_argument(
        "--config", type=Path, default=Path(__file__).resolve().parents[2] / "config" / "config.yaml",
        help="Path to config.yaml (default: <repo root>/config/config.yaml)",
    )
    parser.add_argument("--date", type=str, required=True, help="Target date YYYY-MM-DD")
    args = parser.parse_args()

    cfg = load_config(args.config)
    target_date = dt.datetime.strptime(args.date, "%Y-%m-%d").date()
    build_report(cfg, target_date)


if __name__ == "__main__":
    main()
