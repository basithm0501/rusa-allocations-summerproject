#!/usr/bin/env python3
"""Update shared cut ratios across all final category capsheets.

Prerequisite: category workbooks in output/final have been opened and saved in
Excel so pre-cut allocated totals (B155 / B159 / B163 / B167 / B171) are cached.

For each pool:
  cut_ratio = 1.0 if funded <= pool else pool / funded

Writes the same cut ratios into every workbook SUPPLEMENTAL sheet (and the
Capsheet Template) so post-cut totals stay within pool budgets.
"""

from __future__ import annotations

import argparse
import sys
from pathlib import Path
from typing import Any

from openpyxl import load_workbook

PROJECT_ROOT = Path(__file__).resolve().parents[1]
if str(PROJECT_ROOT) not in sys.path:
    sys.path.insert(0, str(PROJECT_ROOT))

from supplemental import TRAVEL_SUBCATEGORIES, compute_cut_ratios

DEFAULT_FINAL_DIR = PROJECT_ROOT / "output" / "final"
DEFAULT_TEMPLATE = PROJECT_ROOT / "Capsheet Template.xlsx"

SKIP_SHEETS = {"MASTER", "TEMPLATE", "SUPPLEMENTAL", "IMPACT"}
SKIP_WORKBOOK_NAMES = {"ultimatemaster.xlsx"}

# Pre-cut allocated totals on each club sheet (before * cut ratio).
PRE_CUT_CELLS = {
    "om": "B155",
    "capital": "B159",
    "event_programming": "B163",
    "travel": "B167",
    "publications": "B171",
}

CUT_RATIO_KEYS = [
    "cut_ratio_om",
    "cut_ratio_event_programming",
    "cut_ratio_capital",
    "cut_ratio_travel",
    "cut_ratio_publications",
]


def list_category_workbooks(final_dir: Path) -> list[Path]:
    workbooks: list[Path] = []
    for path in sorted(final_dir.glob("*.xlsx")):
        if path.name.startswith("~$"):
            continue
        if path.name.casefold() in SKIP_WORKBOOK_NAMES:
            continue
        workbooks.append(path)
    return workbooks


def read_supplemental_map(path: Path) -> dict[str, float]:
    """Read SUPPLEMENTAL variable → numeric value (formula workbook, not data_only)."""
    wb = load_workbook(path, data_only=False)
    try:
        if "SUPPLEMENTAL" not in wb.sheetnames:
            raise ValueError(f"No SUPPLEMENTAL sheet in {path.name}")
        ws = wb["SUPPLEMENTAL"]
        values: dict[str, float] = {}
        for row in range(2, ws.max_row + 1):
            name = ws.cell(row=row, column=1).value
            if not name:
                continue
            raw = ws.cell(row=row, column=2).value
            if raw is None or isinstance(raw, str):
                continue
            values[str(name).strip()] = float(raw)
        return values
    finally:
        wb.close()


def pool_budgets_from_supplemental(supp: dict[str, float]) -> dict[str, float]:
    travel_total = sum(
        float(supp.get(f"{subcategory}_pool", 0.0) or 0.0)
        for subcategory in TRAVEL_SUBCATEGORIES
    )
    return {
        "om": float(supp.get("om_pool", 0.0) or 0.0),
        "capital": float(supp.get("capital_pool", 0.0) or 0.0),
        "event_programming": float(supp.get("standalone_pool", 0.0) or 0.0)
        + float(supp.get("series_pool", 0.0) or 0.0),
        "travel": travel_total,
        "publications": float(supp.get("publications_pool", 0.0) or 0.0),
    }


def _as_number(value: Any) -> float | None:
    if value is None:
        return None
    if isinstance(value, bool):
        return None
    if isinstance(value, (int, float)):
        return float(value)
    return None


def sum_pre_cut_allocated(
    workbooks: list[Path],
) -> tuple[dict[str, float], dict[str, int], int]:
    """Sum cached pre-cut allocated totals across all club sheets.

    Returns (funded_by_pool, none_counts_by_pool, club_sheet_count).
    """
    funded = {key: 0.0 for key in PRE_CUT_CELLS}
    none_counts = {key: 0 for key in PRE_CUT_CELLS}
    club_sheets = 0

    for path in workbooks:
        wb = load_workbook(path, data_only=True, read_only=True)
        try:
            for sheet_name in wb.sheetnames:
                if sheet_name in SKIP_SHEETS:
                    continue
                club_sheets += 1
                ws = wb[sheet_name]
                for pool_key, cell in PRE_CUT_CELLS.items():
                    number = _as_number(ws[cell].value)
                    if number is None:
                        none_counts[pool_key] += 1
                    else:
                        funded[pool_key] += number
        finally:
            wb.close()

    return funded, none_counts, club_sheets


def write_cut_ratios_to_workbook(
    path: Path,
    cut_ratios: dict[str, float],
) -> int:
    """Write cut ratio values into all matching SUPPLEMENTAL rows. Returns cells updated."""
    wb = load_workbook(path, data_only=False)
    try:
        if "SUPPLEMENTAL" not in wb.sheetnames:
            raise ValueError(f"No SUPPLEMENTAL sheet in {path.name}")
        ws = wb["SUPPLEMENTAL"]
        updated = 0
        for row in range(2, ws.max_row + 1):
            name = ws.cell(row=row, column=1).value
            if not name:
                continue
            key = str(name).strip()
            if key not in cut_ratios:
                continue
            ws.cell(row=row, column=2).value = float(cut_ratios[key])
            updated += 1
        wb.save(path)
        return updated
    finally:
        wb.close()


def print_summary(
    pools: dict[str, float],
    funded: dict[str, float],
    cut_ratios: dict[str, float],
    club_sheets: int,
    none_counts: dict[str, int],
) -> None:
    print()
    print(f"Club sheets scanned: {club_sheets}")
    print(
        f"{'pool':<22} {'funded (pre-cut)':>18} {'pool $':>14} {'cut ratio':>12} {'uncached':>10}"
    )
    print("-" * 80)
    labels = {
        "om": "om",
        "event_programming": "event_programming",
        "capital": "capital",
        "travel": "travel",
        "publications": "publications / media",
    }
    for key in ("om", "event_programming", "capital", "travel", "publications"):
        ratio_key = f"cut_ratio_{key}"
        print(
            f"{labels[key]:<22} "
            f"${funded[key]:>16,.2f} "
            f"${pools[key]:>12,.2f} "
            f"{cut_ratios[ratio_key]:>12.6f} "
            f"{none_counts[key]:>10}"
        )
    print("-" * 80)


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument(
        "--final-dir",
        type=Path,
        default=DEFAULT_FINAL_DIR,
        help="Folder of category capsheet workbooks",
    )
    parser.add_argument(
        "--template",
        type=Path,
        default=DEFAULT_TEMPLATE,
        help="Also update Capsheet Template SUPPLEMENTAL",
    )
    parser.add_argument(
        "--no-template",
        action="store_true",
        help="Skip updating Capsheet Template.xlsx",
    )
    parser.add_argument(
        "--dry-run",
        action="store_true",
        help="Print cut ratios without writing any workbooks",
    )
    parser.add_argument(
        "--allow-uncached",
        action="store_true",
        help="Do not fail when many pre-cut cells lack Excel-cached values",
    )
    parser.add_argument(
        "--uncached-fail-fraction",
        type=float,
        default=0.5,
        help="Fail if more than this fraction of club cells are uncached (default 0.5)",
    )
    args = parser.parse_args()

    if not args.final_dir.exists():
        parser.error(f"Final dir not found: {args.final_dir}")

    workbooks = list_category_workbooks(args.final_dir)
    if not workbooks:
        parser.error(f"No category workbooks found in {args.final_dir}")

    print(f"Reading pool budgets from {workbooks[0].name} ...")
    supp = read_supplemental_map(workbooks[0])
    pools = pool_budgets_from_supplemental(supp)

    print(f"Summing pre-cut allocated totals across {len(workbooks)} workbook(s) ...")
    funded, none_counts, club_sheets = sum_pre_cut_allocated(workbooks)

    if club_sheets == 0:
        parser.error("No club sheets found.")

    # Detect missing Excel cache (formulas never calculated/saved).
    worst_none = max(none_counts.values()) if none_counts else 0
    none_fraction = worst_none / club_sheets
    if none_fraction > args.uncached_fail_fraction and not args.allow_uncached:
        print(
            f"ERROR: {worst_none}/{club_sheets} club sheets "
            f"({none_fraction:.0%}) have no Excel-cached pre-cut totals.\n"
            "Open each category workbook in Excel, let it calculate, Save, Close,\n"
            "then re-run this script.\n"
            "Or pass --allow-uncached to treat missing cells as $0 (usually wrong)."
        )
        sys.exit(1)

    cut_ratios = compute_cut_ratios(funded, pools)
    # Ensure all expected keys present / travel duplicates use same value
    for key in CUT_RATIO_KEYS:
        cut_ratios.setdefault(key, 1.0)

    print_summary(pools, funded, cut_ratios, club_sheets, none_counts)

    if args.dry_run:
        print("\nDry run — no files written.")
        return

    targets = list(workbooks)
    if not args.no_template and args.template.exists():
        targets.append(args.template)

    print()
    for path in targets:
        updated = write_cut_ratios_to_workbook(path, cut_ratios)
        print(f"  Updated {updated} cut-ratio cell(s) in {path.name}")

    print(f"\nWrote shared cut ratios to {len(targets)} workbook(s).")


if __name__ == "__main__":
    main()
