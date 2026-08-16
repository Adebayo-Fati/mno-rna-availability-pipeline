"""
GENERIC MNO RNA CR (Change Request) Exclusion
------------------------------------------------
Some sites have approved, time-boxed maintenance windows (CRs) during which
an availability dip is expected and shouldn't count against them. Rather
than skip the whole day, this recomputes an affected cell's daily
AVAILABILITY from the 24-hour hourly RNA workbook.

Per project team decision (2026-07-28), exclusion within a CR window is
value-conditional, not blanket: an hour inside the window is only excluded
('B') if its own reading is < 100 — an in-window hour reading exactly 100
still counts normally, same as any hour outside the window. The remaining
(non-excluded) hours are averaged. Then, the caller (pipeline.py) floors
that average against the cell's original raw-workbook value — if the
windowed average is still lower than the raw value, the raw value is used
instead, so exclusion can only ever help a cell's score, never hurt it. See
compute_overrides() for the averaging step and pipeline.py's
load_daily_availability() for the floor.

Two input files per day, both dated in their filename and located by fuzzy
date match inside paths.cr_dir (no manual config update needed each day):
  - "EXCLUSION FOR <DATE>.xlsx", "CR EXCLUSION FOR <DATE> (...).docx", or
    "CR EXCLUSION FOR <DATE>.txt" — one CR per block of rows/paragraphs/
    lines (see below). The exclusion file has arrived as .xlsx through
    2026-07-29, .docx from 2026-08-02, and .txt from 2026-08-05 — same
    content shape every time (this team's file format is unpredictable
    release to release, no advance notice), parse_cr_file picks the
    reader by suffix (_LINE_READERS, falling back to _lines_from_xlsx)
    and everything downstream of that is format-agnostic.
  - "...HOURLY RNA <DATE>.xlsb"   — 2G/3G/4G/5G sheets, CELL ID + 24 hourly
    columns (00:00-23:00) for that single date.
If either file isn't found for the target date, CR exclusion is skipped —
it's optional per day, not every day has a CR.

The exclusion file's layout has already changed three times (2026-07-26
sample: one multi-line blob crammed into a single cell per CR, fields
separated by embedded newlines; 2026-07-29: one field per row instead, no
embedded newlines; 2026-08-02: same one-field-per-row shape but as .docx
paragraphs instead of .xlsx rows; 2026-08-05: same shape again but plain
.txt) and real files were already inconsistent even before that (3 of 7
CRs sampled 2026-07-26 had no "Site impact" header at all, one used two
different sub-headers instead). Every _lines_from_* reader normalizes its
source to the same flat line-stream (_flatten_lines additionally splits
any xlsx cell that itself contains embedded newlines), so parse_cr_file's
block scanner never needs to know which format or layout it's looking at.
A CR's block runs from its "CR-<...>" line to the next "Implementer:"
line — this is what lets the same scan handle a 1-site CR (~20 lines) and
a 2012-site CR (~2000 lines, one site ID per line, seen 2026-07-29)
identically. Site lists are NOT parsed via a "Site impact" header for the
same reason as before: instead, every comma-split token that is *purely*
a site-ID shape (2-4 letters + 3+ digits, optional "_suffix") found
anywhere in a CR's block is treated as an impacted site — handles one
site per line, several comma-joined on one line, or (2026-07-29 sample)
215 comma-joined on a single line, all the same way, while naturally
skipping every other field (Vendor/Domain/Region/description/work-order
lines) without needing to know their exact labels. Applies to all 4
technologies for each impacted site (confirmed with the user 2026-07-28)
— CRs describe impact across multiple technologies at once.

Hour-overlap rule: an hourly column is excluded if the CR's implementation
window overlaps that hour's [h:00, h+1:00) interval AT ALL (partial overlap
counts), so a window like "00:30 to 04:30" excludes hours 0-4, not just
1-3. If multiple CRs hit the same site, excluded hours are unioned.

Usage (standalone preview, doesn't touch the DB):
    python cr_exclusion.py --date YYYY-MM-DD [--config path/to/config.yaml]
"""
from __future__ import annotations

import argparse
import datetime as dt
import logging
import re
import sys
from pathlib import Path
from typing import Optional

import docx
from python_calamine import CalamineWorkbook

try:
    from .pipeline import load_config, derive_site_id
except ImportError:
    from pipeline import load_config, derive_site_id

log = logging.getLogger(__name__)

_SITE_LINE_RE = re.compile(r'^\s*([A-Z]{2,4}\d{3,})(?:_\S.*)?\s*$')
_CR_ID_RE = re.compile(r'CR-\d{8}-\d+')
# End time's date prefix is optional — seen both "... 00:00:00 to 05:00:00"
# and "... 09:00:00 to 2026-07-29 17:00:00" in the same file (2026-07-29).
_IMPL_TIME_RE = re.compile(
    r'Implementation Time:\s*(\d{4}-\d{2}-\d{2})\s+(\d{1,2}:\d{2}:\d{2})\s+to\s+(?:\d{4}-\d{2}-\d{2}\s+)?(\d{1,2}:\d{2}:\d{2})',
    re.IGNORECASE,
)

_ORDINAL_SUFFIX = {1: "ST", 2: "ND", 3: "RD"}


def _ordinal(day: int) -> str:
    suf = "TH" if 11 <= day % 100 <= 13 else _ORDINAL_SUFFIX.get(day % 10, "TH")
    return f"{day}{suf}"


def _date_pattern(d: dt.date) -> re.Pattern:
    """Matches '26TH JULY 2026', '26TH OF JULY 2026', '26 JULY 2026', etc. —
    filenames for the same date have used inconsistent phrasing in practice."""
    month = d.strftime("%B").upper()
    return re.compile(rf'{d.day}(ST|ND|RD|TH)?\s*(OF\s+)?{month}\s*{d.year}', re.IGNORECASE)


def find_cr_files(cr_dir: Path, target_date: dt.date) -> tuple[Optional[Path], Optional[Path]]:
    """(exclusion_file, hourly_xlsb) for target_date, or (None, None) if
    either is missing — CR exclusion is optional, not every day has one.
    exclusion_file may be .xlsx, .docx, or .txt (see module docstring) —
    parse_cr_file dispatches on its suffix."""
    if not cr_dir.is_dir():
        return None, None
    pattern = _date_pattern(target_date)
    candidates = [p for p in cr_dir.iterdir() if p.is_file() and pattern.search(p.stem)]
    exclusion_file = next((p for p in candidates if p.suffix.lower() in (".xlsx", ".docx", ".txt")), None)
    xlsb = next((p for p in candidates if p.suffix.lower() == ".xlsb"), None)
    return exclusion_file, xlsb


def _extract_sites(lines: list[str]) -> set[str]:
    """Site IDs found anywhere in `lines` (already scoped to one CR's block
    by the caller — no 'Implementer:' boundary to apply here). Every line is
    comma-split first, then each piece is checked against the strict
    site-ID shape — handles both one site per line ('LG2330') and several
    comma-joined on one line ('AD0047,AD0570'). Naturally skips every other
    field (Vendor/Domain/Region/description/work-order lines like
    'WO-20260729-00000002') without needing to know their exact labels,
    since none of those are shaped like a bare site ID."""
    sites: set[str] = set()
    for line in lines:
        for token in line.split(","):
            if m := _SITE_LINE_RE.match(token):
                sites.add(m.group(1))
    return sites


def _flatten_lines(rows: list) -> list[str]:
    """Column-A cell values flattened to one logical line per entry —
    handles both a single multi-line blob per cell (older export format,
    fields joined by embedded newlines within one cell) and one field per
    row (format seen from 2026-07-29 on) the same way, since after
    flattening both look like an identical line-stream to the block scanner
    in parse_cr_file below."""
    lines = []
    for row in rows:
        val = row[0] if row else None
        if isinstance(val, str):
            lines.extend(re.split(r'\r\n|\r|\n', val))
    return lines


def _lines_from_xlsx(path: Path) -> list[str]:
    wb = CalamineWorkbook.from_path(str(path))
    rows = wb.get_sheet_by_name(wb.sheet_names[0]).to_python(skip_empty_area=False)
    return _flatten_lines(rows)


def _lines_from_docx(path: Path) -> list[str]:
    """Every paragraph's text, one per line — same one-field-per-line shape
    as the current .xlsx format, just from a Word doc (seen 2026-08-02: CR
    exclusion files started arriving as .docx too, no advance notice)."""
    return [p.text for p in docx.Document(str(path)).paragraphs]


def _lines_from_txt(path: Path) -> list[str]:
    """Plain text, one line per line — same one-field-per-line shape as
    .docx/current .xlsx, just a .txt file this time (seen 2026-08-05, no
    advance notice, same as the .docx switch). Universal newlines handles
    the file's \\r\\n endings automatically."""
    return path.read_text(encoding="utf-8").splitlines()


_LINE_READERS = {".docx": _lines_from_docx, ".txt": _lines_from_txt}


def parse_cr_file(path: Path, target_date: dt.date) -> list[dict]:
    """One dict per CR entry: {cr_id, start, end, sites}. A CR entry spans
    from its 'CR-<...>' line to the next 'Implementer:' line (or the next
    CR-ID line, defensively, if 'Implementer:' is missing) — this is what
    lets the same scan handle a 1-site CR (~20 lines) and a 2012-site CR
    (~2000 lines, one site ID per line) identically. Entries whose
    Implementation Time date doesn't match target_date are dropped
    (defensive — every entry seen so far matches the file's own date, but
    free text shouldn't be trusted blindly). Cross-midnight windows
    (end <= start) aren't supported — skipped with a warning. Same goes for
    an open-ended window with no end time at all (seen 2026-08-05: "...and
    still Lock") — _IMPL_TIME_RE simply won't match, logged and skipped
    rather than guessed at."""
    lines = _LINE_READERS.get(path.suffix.lower(), _lines_from_xlsx)(path)

    entries = []
    i = 0
    while i < len(lines):
        cr_id_m = _CR_ID_RE.search(lines[i])
        if not cr_id_m:
            i += 1
            continue
        cr_id = cr_id_m.group(0)

        block = []
        j = i + 1
        while j < len(lines) and "Implementer:" not in lines[j] and not _CR_ID_RE.search(lines[j]):
            block.append(lines[j])
            j += 1
        if j < len(lines) and "Implementer:" in lines[j]:
            j += 1  # consume the Implementer line too, so it isn't rescanned as the next block's start

        time_m = _IMPL_TIME_RE.search("\n".join(block))
        if not time_m:
            log.warning(f"  {cr_id}: no parseable Implementation Time — skipping.")
            i = j
            continue

        cr_date = dt.datetime.strptime(time_m.group(1), "%Y-%m-%d").date()
        if cr_date != target_date:
            log.warning(f"  {cr_id}: Implementation Time date {cr_date} != target "
                        f"{target_date} — skipping.")
            i = j
            continue

        start_t = dt.datetime.strptime(time_m.group(2), "%H:%M:%S").time()
        end_t = dt.datetime.strptime(time_m.group(3), "%H:%M:%S").time()
        start_dt = dt.datetime.combine(cr_date, start_t)
        end_dt = dt.datetime.combine(cr_date, end_t)
        if end_dt <= start_dt:
            log.warning(f"  {cr_id}: end time <= start time ({start_t}-{end_t}) — "
                        f"skipping (cross-midnight windows not supported).")
            i = j
            continue

        sites = _extract_sites(block)
        entries.append({"cr_id": cr_id, "start": start_dt, "end": end_dt, "sites": sites})
        log.info(f"  {cr_id}: {len(sites)} site(s), {start_t}-{end_t}")
        i = j

    return entries


def excluded_hours_by_site(entries: list[dict], target_date: dt.date) -> dict[str, set[int]]:
    """{site_id: {hour indices 0-23 inside a CR window}}, unioned across
    every CR that hits that site. An hour is "in the window" if the CR's
    implementation window overlaps that hour's [h:00, h+1:00) interval at
    all (partial overlap counts) — this only marks eligibility for
    exclusion, it doesn't mean the hour is dropped; compute_overrides only
    excludes a window hour if its actual value is < 100."""
    result: dict[str, set[int]] = {}
    for entry in entries:
        hours = {
            h for h in range(24)
            if entry["start"] < dt.datetime.combine(target_date, dt.time(h)) + dt.timedelta(hours=1)
            and entry["end"] > dt.datetime.combine(target_date, dt.time(h))
        }
        for site in entry["sites"]:
            result.setdefault(site, set()).update(hours)
    return result


def compute_overrides(hourly_path: Path, window_hours_by_site: dict[str, set[int]],
                      technologies: tuple[str, ...] = ("2G", "3G", "4G", "5G")) -> dict[str, float]:
    """{cell_id: corrected daily AVAILABILITY} for every cell belonging to
    a CR-windowed site, across `technologies` (all 4 sheets by default).

    window_hours_by_site marks which hours fall inside a CR's implementation
    window — it does NOT mean those hours are automatically dropped. Per
    project team decision (2026-07-28): within the window, only hours whose
    value is < 100 are excluded from the average; an hour reading exactly
    100 still counts normally, same as any hour outside the window. This
    avoids discarding perfectly fine readings just because they happened to
    fall inside an approved-downtime window. Excluded hours are dropped from
    the mean entirely (not zeroed) — same semantics as the band-average
    logic in pipeline.py::_parse_tca_sheet.

    The caller (pipeline.py) is responsible for flooring this result against
    the cell's original raw-workbook value — this function only returns the
    windowed average, not the final floored value."""
    overrides: dict[str, float] = {}
    if not window_hours_by_site:
        return overrides

    wb = CalamineWorkbook.from_path(str(hourly_path))
    no_data_cells = []
    for sheet_name in technologies:
        if sheet_name not in wb.sheet_names:
            continue
        rows = wb.get_sheet_by_name(sheet_name).to_python(skip_empty_area=False)
        for row in rows[1:]:
            if not row or not row[0]:
                continue
            cell_id = str(row[0]).strip()
            window_hours = window_hours_by_site.get(derive_site_id(cell_id))
            if not window_hours:
                continue

            hourly = row[1:25]
            kept = [
                float(v) for h, v in enumerate(hourly)
                if isinstance(v, (int, float)) and (h not in window_hours or float(v) >= 100)
            ]
            if kept:
                overrides[cell_id] = round(sum(kept) / len(kept), 4)
            else:
                no_data_cells.append(cell_id)

    if no_data_cells:
        log.warning(f"  {len(no_data_cells)} cell(s) had every hour excluded (all window hours "
                    f"< 100, nothing outside the window) — no override applied, raw daily value "
                    f"kept: {no_data_cells[:10]}{' ...' if len(no_data_cells) > 10 else ''}")
    return overrides


def load_cr_overrides(cfg: dict, target_date: dt.date,
                      technologies: tuple[str, ...] = ("2G", "3G", "4G", "5G")) -> dict[str, float]:
    """Top-level entry point for pipeline.py. Returns {} (no-op) if no CR
    files exist for target_date — CR exclusion is optional per day.
    `technologies` restricts which tech sheets get overrides computed — all
    4 by default; pass e.g. ("4G",) for a one-off restricted run without
    changing any other caller's behavior."""
    cr_dir = Path(cfg["paths"]["cr_dir"])
    xlsx, xlsb = find_cr_files(cr_dir, target_date)
    if not xlsx or not xlsb:
        log.info(f"  No CR exclusion files found for {target_date} in {cr_dir} — skipping.")
        return {}

    log.info(f"  CR exclusion file: {xlsx.name}")
    log.info(f"  Hourly RNA file:   {xlsb.name}")

    entries = parse_cr_file(xlsx, target_date)
    if not entries:
        log.info("  No valid CR entries parsed — skipping.")
        return {}

    excluded = excluded_hours_by_site(entries, target_date)
    overrides = compute_overrides(xlsb, excluded, technologies)
    log.info(f"  CR exclusion: {len(entries)} CR(s), {len(excluded)} site(s), "
             f"{len(overrides):,} cell(s) overridden with excluded-hour daily averages.")
    return overrides


# ── Standalone CLI ────────────────────────────────────────────────────────────
def main() -> None:
    logging.basicConfig(
        level=logging.INFO,
        format="%(asctime)s [%(levelname)s] %(message)s",
        handlers=[logging.StreamHandler(sys.stdout)],
    )
    parser = argparse.ArgumentParser(description="GENERIC MNO RNA CR exclusion (standalone preview — read-only)")
    parser.add_argument(
        "--config", type=Path, default=Path(__file__).resolve().parents[2] / "config" / "config.yaml",
        help="Path to config.yaml (default: <repo root>/config/config.yaml)",
    )
    parser.add_argument("--date", type=str, required=True, help="Target date YYYY-MM-DD")
    args = parser.parse_args()

    cfg = load_config(args.config)
    target_date = dt.datetime.strptime(args.date, "%Y-%m-%d").date()

    overrides = load_cr_overrides(cfg, target_date)
    if not overrides:
        log.info("No overrides computed.")
        return

    log.info(f"\n{len(overrides)} cell override(s):")
    for cell_id, val in sorted(overrides.items())[:50]:
        log.info(f"  {cell_id}: {val}")
    if len(overrides) > 50:
        log.info(f"  ... and {len(overrides) - 50} more")


if __name__ == "__main__":
    main()
