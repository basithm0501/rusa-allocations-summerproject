#!/usr/bin/env python3
"""Compute semester supplemental constants and write supplemental_output.xlsx."""

from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path
from typing import Any

PROJECT_ROOT = Path(__file__).resolve().parents[1]
if str(PROJECT_ROOT) not in sys.path:
    sys.path.insert(0, str(PROJECT_ROOT))

from aggregation import aggregate_from_json_dir, load_club_json_dir
from supplemental import (
    SUPPLEMENTAL_VARIABLE_ORDER,
    compute_cut_ratios,
    compute_subpool_budgets,
    compute_supplemental_values,
    explain_pool_split,
    write_pool_split_pdf,
    write_supplemental_output,
    write_supplemental_to_capsheet,
    write_supplemental_to_final_dir,
)

DEFAULT_JSON_DIR = PROJECT_ROOT / "output" / "json"
DEFAULT_OUTPUT = PROJECT_ROOT / "output" / "supplemental_output.xlsx"
DEFAULT_PDF = PROJECT_ROOT / "output" / "pool_split_explanation.pdf"
DEFAULT_SPLITS = PROJECT_ROOT / "input_data" / "subpool_splits.json"
DEFAULT_CAPSHEET = PROJECT_ROOT / "Capsheet Template.xlsx"
DEFAULT_FINAL_DIR = PROJECT_ROOT / "output" / "final"


def load_semester_config(path: Path) -> dict[str, Any]:
    data = json.loads(path.read_text(encoding="utf-8"))
    return {
        "total_pool": data.get("total_pool"),
        "om_pool": data.get("om_pool"),
        "board_shares": data.get("board_shares"),
        "blend_weight": float(data.get("blend_weight", 0.0)),
    }


def print_pool_table(rows: list[dict[str, float | str]], total_pool: float, blend_weight: float) -> None:
    print()
    print(
        f"{'pool':<20} {'requested':>14} {'demand%':>8} {'demand$':>12} "
        f"{'board%':>8} {'board$':>12} {'final%':>8} {'final$':>12}"
    )
    print("-" * 102)
    for row in rows:
        om_locked = bool(row.get("om_locked"))
        key = str(row["pool"])
        if om_locked and key == "om":
            board_pct = "  locked"
            board_dollars = f"${float(row['final_dollars']):>11,.0f}"
            demand_pct = f"{float(row['demand_share']) * 100:7.1f}%"
            demand_dollars = f"${float(row['demand_dollars']):>11,.0f}"
        elif om_locked and "program_demand_share" in row:
            demand_pct = f"{float(row['program_demand_share']) * 100:7.1f}%"
            demand_dollars = f"${float(row['program_demand_dollars']):>11,.0f}"
            board_pct = f"{float(row['program_board_share']) * 100:7.1f}%"
            board_dollars = f"${float(row['program_board_dollars']):>11,.0f}"
        else:
            demand_pct = f"{float(row['demand_share']) * 100:7.1f}%"
            demand_dollars = f"${float(row['demand_dollars']):>11,.0f}"
            board_pct = (
                f"{float(row['board_share']) * 100:7.1f}%" if "board_share" in row else "     —"
            )
            board_dollars = (
                f"${float(row['board_dollars']):>11,.0f}" if "board_dollars" in row else "           —"
            )
        print(
            f"{key:<20} "
            f"${float(row['requested']):>13,.0f} "
            f"{demand_pct} "
            f"{demand_dollars} "
            f"{board_pct} "
            f"{board_dollars} "
            f"{float(row['final_share']) * 100:7.1f}% "
            f"${float(row['final_dollars']):>11,.0f}"
        )
    print("-" * 102)
    print(f"{'TOTAL':<20} {'':>14} {'':>8} {'':>12} {'':>8} {'':>12} {'100.0%':>8} ${total_pool:>11,.0f}")
    print(f"  blend_weight={blend_weight:.2f}  (0=pure demand, 1=pure board)")


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument(
        "--total-pool",
        type=float,
        help="Total semester budget (overrides value in --splits file)",
    )
    parser.add_argument(
        "--om-pool",
        type=float,
        help="Optional fixed OM pool (overrides config; locks OM, blends programs only)",
    )
    parser.add_argument(
        "--blend-weight",
        type=float,
        help="0=pure demand, 1=pure board (overrides config)",
    )
    parser.add_argument(
        "--splits",
        type=Path,
        default=DEFAULT_SPLITS,
        help="JSON with total_pool, board_shares, blend_weight (optional om_pool)",
    )
    parser.add_argument(
        "--json-dir",
        type=Path,
        default=DEFAULT_JSON_DIR,
        help="Directory of standardized club JSON files",
    )
    parser.add_argument(
        "--output",
        type=Path,
        default=DEFAULT_OUTPUT,
        help="Output Excel path",
    )
    parser.add_argument(
        "--pdf",
        type=Path,
        default=DEFAULT_PDF,
        help="Short PDF explaining the pool split",
    )
    parser.add_argument(
        "--no-pdf",
        action="store_true",
        help="Skip writing the explanation PDF",
    )
    parser.add_argument(
        "--capsheet",
        type=Path,
        default=DEFAULT_CAPSHEET,
        help="Capsheet workbook whose SUPPLEMENTAL sheet will be updated",
    )
    parser.add_argument(
        "--no-capsheet",
        action="store_true",
        help="Skip writing values into the Capsheet SUPPLEMENTAL sheet",
    )
    parser.add_argument(
        "--final-dir",
        type=Path,
        default=DEFAULT_FINAL_DIR,
        help="Patch SUPPLEMENTAL on all workbooks in this folder (default: output/final)",
    )
    parser.add_argument(
        "--no-final",
        action="store_true",
        help="Skip patching SUPPLEMENTAL sheets in --final-dir",
    )
    parser.add_argument(
        "--suggested-amounts",
        type=Path,
        help="Optional JSON mapping pool name to suggested totals for cut ratios",
    )
    args = parser.parse_args()

    if not args.json_dir.exists():
        parser.error(
            f"JSON directory not found: {args.json_dir}. "
            "Run scripts/create_club_request_json.py --all first."
        )

    config = load_semester_config(args.splits)
    total_pool = args.total_pool if args.total_pool is not None else config["total_pool"]
    om_pool = args.om_pool if args.om_pool is not None else config["om_pool"]
    board_shares = config["board_shares"]
    blend_weight = (
        args.blend_weight if args.blend_weight is not None else config["blend_weight"]
    )

    if total_pool is None:
        parser.error("Provide --total-pool or set total_pool in the config file.")
    if board_shares is None and om_pool is None:
        parser.error(
            "Provide board_shares in the config file, or set --om-pool / om_pool "
            "for the legacy fixed-OM mode."
        )

    clubs = load_club_json_dir(args.json_dir)
    aggregated = aggregate_from_json_dir(args.json_dir)
    supplemental_values, supplemental_flags = compute_supplemental_values(
        total_pool,
        clubs,
        om_pool=om_pool,
        board_shares=board_shares,
        blend_weight=blend_weight,
    )

    budgets = compute_subpool_budgets(
        total_pool,
        aggregated,
        om_pool=om_pool,
        board_shares=board_shares,
        blend_weight=blend_weight,
    )

    if args.suggested_amounts:
        suggested = json.loads(args.suggested_amounts.read_text(encoding="utf-8"))
        supplemental_values.update(compute_cut_ratios(suggested, budgets))
        for key in (
            "cut_ratio_om",
            "cut_ratio_event_programming",
            "cut_ratio_capital",
            "cut_ratio_travel",
            "cut_ratio_publications",
        ):
            supplemental_flags[key] = "computed"

    write_supplemental_output(supplemental_values, args.output)

    if not args.no_capsheet:
        if not args.capsheet.exists():
            parser.error(f"Capsheet not found: {args.capsheet}")
        updated = write_supplemental_to_capsheet(supplemental_values, args.capsheet)
    else:
        updated = 0

    final_updates: list[tuple[Path, int]] = []
    if not args.no_final and args.final_dir.exists():
        final_updates = write_supplemental_to_final_dir(
            supplemental_values, args.final_dir
        )

    rows = explain_pool_split(
        total_pool,
        aggregated,
        budgets,
        board_shares=board_shares,
        blend_weight=blend_weight,
        om_locked=om_pool is not None,
    )

    if not args.no_pdf:
        write_pool_split_pdf(
            args.pdf,
            total_pool=total_pool,
            club_count=len(clubs),
            budgets=budgets,
            rows=rows,
            board_shares=board_shares,
            blend_weight=blend_weight,
            om_pool=om_pool,
        )

    computed_caps = sum(
        1
        for name, value in supplemental_values.items()
        if value is not None and "cap_" in name
    )
    print(
        f"Wrote {len(SUPPLEMENTAL_VARIABLE_ORDER)} supplemental rows "
        f"to {args.output}"
    )
    if not args.no_capsheet:
        print(f"Updated {updated} values on {args.capsheet.name}!SUPPLEMENTAL")
    if final_updates:
        print(
            f"Patched SUPPLEMENTAL on {len(final_updates)} workbook(s) in {args.final_dir}"
        )
    if not args.no_pdf:
        print(f"Wrote pool explanation PDF to {args.pdf}")
    print(f"  Clubs aggregated: {len(clubs)}")
    print(f"  Total pool: ${total_pool:,.2f}")
    if om_pool is not None:
        print(f"  OM locked at: ${om_pool:,.2f}")
        print(f"  Programs pool: ${budgets['programs_pool']:,.2f}")
    print_pool_table(rows, total_pool, blend_weight)
    print(f"  Computed cap variables: {computed_caps}")
    print(f"  Deferred cut ratios: 5 (default 1.0 unless --suggested-amounts provided)")


if __name__ == "__main__":
    main()
