#!/usr/bin/env python3
"""Build final category capsheet workbooks with filled club sheets + MASTER formulas.

For each governing council / RUSA category:
  - copy Capsheet Template.xlsx
  - for every club, duplicate TEMPLATE, rename, fill request data
  - wire MASTER cross-sheet formulas so funding edits auto-update MASTER
  - write to output/final/{EGC|RUSA.Faith|...}.xlsx
"""

from __future__ import annotations

import argparse
import re
import sys
from collections import defaultdict
from pathlib import Path
from typing import Any

from openpyxl import load_workbook
from openpyxl.workbook.workbook import Workbook
from openpyxl.worksheet.worksheet import Worksheet

PROJECT_ROOT = Path(__file__).resolve().parents[1]
SCRIPTS_DIR = Path(__file__).resolve().parent
if str(SCRIPTS_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPTS_DIR))
if str(PROJECT_ROOT) not in sys.path:
    sys.path.insert(0, str(PROJECT_ROOT))

import create_club_capsheet as capsheet

DEFAULT_TEMPLATE = PROJECT_ROOT / "Capsheet Template.xlsx"
DEFAULT_MAPPINGS = PROJECT_ROOT / "output" / "capsheet_json_mappings.json"
DEFAULT_JSON_DIR = PROJECT_ROOT / "output" / "json"
DEFAULT_OUTPUT_DIR = PROJECT_ROOT / "output" / "final"

MASTER_SHEET = "MASTER"
TEMPLATE_SHEET = "TEMPLATE"
MASTER_BLOCK_START = 2
MASTER_BLOCK_STRIDE = 3

# Club sheet → MASTER totals
MASTER_LINKS = {
    "name": "B2",
    "sabo": "B3",
    "om_request": "B154",
    "om_allocated": "B156",
    "program_request": "B174",
    "program_allocated": "B175",
}

COUNCIL_WORKBOOK_NAMES = {
    "egc": "EGC",
    "rbga": "RBGA",
    "sebs": "SEBS",
    "pharmacy": "Pharmacy",
    "mgsga": "MGSGA",
}


def workbook_name_for_path(path: Path, json_dir: Path) -> str:
    rel = path.relative_to(json_dir)
    council = rel.parts[0].casefold()
    if council == "rusa":
        if len(rel.parts) < 3:
            return "RUSA.Uncategorized"
        return f"RUSA.{rel.parts[1].capitalize()}"
    return COUNCIL_WORKBOOK_NAMES.get(council, council.upper())


def master_heading(workbook_name: str) -> str:
    label = workbook_name.split(".", 1)[-1]
    return f"MASTER - {label}"


def sanitize_sheet_name(org_name: str, sabo: str, used: set[str]) -> str:
    """Club name, spaces removed, max 20 chars; append SABO on collision."""
    cleaned = re.sub(r"\s+", "", str(org_name))
    cleaned = re.sub(r"[:\\/?*\[\]]+", "", cleaned)
    cleaned = cleaned.strip("'") or f"SABO{sabo}"
    base = cleaned[:20]
    if base not in used:
        return base

    suffix = re.sub(r"[:\\/?*\[\]]+", "", str(sabo)) or "X"
    room = max(0, 20 - len(suffix))
    candidate = f"{cleaned[:room]}{suffix}"[:20]
    n = 2
    while candidate in used:
        extra = f"{suffix}{n}"
        room = max(0, 20 - len(extra))
        candidate = f"{cleaned[:room]}{extra}"[:20]
        n += 1
    return candidate


def quote_sheet_ref(sheet_name: str) -> str:
    escaped = sheet_name.replace("'", "''")
    return f"'{escaped}'"


def sheet_formula(sheet_name: str, cell: str) -> str:
    return f"={quote_sheet_ref(sheet_name)}!{cell}"


def discover_clubs_by_workbook(json_dir: Path) -> dict[str, list[dict[str, Any]]]:
    grouped: dict[str, list[dict[str, Any]]] = defaultdict(list)
    for path in sorted(json_dir.rglob("*.json"), key=lambda p: p.as_posix()):
        data = capsheet.load_json(path)
        organization = data.get("organization", {})
        name = str(organization.get("name") or "Unknown Organization")
        sabo = str(organization.get("sabo") or path.stem)
        grouped[workbook_name_for_path(path, json_dir)].append(
            {
                "path": path,
                "data": data,
                "name": name,
                "sabo": sabo,
            }
        )
    for clubs in grouped.values():
        clubs.sort(key=lambda c: (capsheet.normalize_text(c["name"]), c["sabo"]))
    return dict(sorted(grouped.items()))


def wire_master_block(master: Worksheet, block_index: int, sheet_name: str) -> None:
    """Fill one MASTER org block (3 rows) with formulas pointing at ``sheet_name``."""
    row = MASTER_BLOCK_START + block_index * MASTER_BLOCK_STRIDE
    master.cell(row=row, column=1).value = block_index + 1
    master.cell(row=row, column=3).value = sheet_formula(sheet_name, MASTER_LINKS["name"])
    master.cell(row=row, column=5).value = sheet_formula(
        sheet_name, MASTER_LINKS["om_request"]
    )
    master.cell(row=row, column=7).value = sheet_formula(
        sheet_name, MASTER_LINKS["program_request"]
    )
    master.cell(row=row + 1, column=3).value = sheet_formula(
        sheet_name, MASTER_LINKS["sabo"]
    )
    master.cell(row=row + 1, column=5).value = sheet_formula(
        sheet_name, MASTER_LINKS["om_allocated"]
    )
    master.cell(row=row + 1, column=7).value = sheet_formula(
        sheet_name, MASTER_LINKS["program_allocated"]
    )


def clear_unused_master_blocks(master: Worksheet, used_blocks: int) -> None:
    """Blank value cells for MASTER slots past the clubs in this workbook."""
    max_blocks = 0
    row = MASTER_BLOCK_START
    while row <= master.max_row:
        if master.cell(row=row, column=2).value == "Organization Name:":
            max_blocks += 1
            row += MASTER_BLOCK_STRIDE
        else:
            row += 1

    for index in range(used_blocks, max_blocks):
        r = MASTER_BLOCK_START + index * MASTER_BLOCK_STRIDE
        for col in (3, 5, 7):
            master.cell(row=r, column=col).value = None
            master.cell(row=r + 1, column=col).value = None


def fill_club_sheet(
    worksheet: Worksheet,
    club: dict[str, Any],
    mapping: dict[str, Any],
) -> tuple[int, list[str], list[str]]:
    org_writes, unavailable = capsheet.fill_organization(worksheet, club["data"], mapping)
    request_writes, warnings = capsheet.fill_requests(worksheet, club["data"], mapping)
    return org_writes + request_writes, warnings, unavailable


def build_category_workbook(
    workbook_name: str,
    clubs: list[dict[str, Any]],
    template_path: Path,
    mapping: dict[str, Any],
    output_path: Path,
) -> dict[str, Any]:
    workbook: Workbook = load_workbook(template_path)
    if TEMPLATE_SHEET not in workbook.sheetnames:
        raise ValueError(f"Template missing {TEMPLATE_SHEET!r} sheet")
    if MASTER_SHEET not in workbook.sheetnames:
        raise ValueError(f"Template missing {MASTER_SHEET!r} sheet")

    master = workbook[MASTER_SHEET]
    master["A1"] = master_heading(workbook_name)
    template = workbook[TEMPLATE_SHEET]

    used_names: set[str] = set(workbook.sheetnames)
    sheet_names: list[str] = []
    total_writes = 0
    all_warnings: list[str] = []

    max_blocks = 0
    row = MASTER_BLOCK_START
    while row <= master.max_row:
        if master.cell(row=row, column=2).value == "Organization Name:":
            max_blocks += 1
            row += MASTER_BLOCK_STRIDE
        else:
            row += 1
    if len(clubs) > max_blocks:
        raise ValueError(
            f"{workbook_name}: {len(clubs)} clubs but MASTER only has "
            f"{max_blocks} slots"
        )

    for index, club in enumerate(clubs):
        sheet_name = sanitize_sheet_name(club["name"], club["sabo"], used_names)
        used_names.add(sheet_name)
        sheet_names.append(sheet_name)

        new_sheet = workbook.copy_worksheet(template)
        new_sheet.title = sheet_name

        writes, warnings, _unavailable = fill_club_sheet(new_sheet, club, mapping)
        total_writes += writes
        for warning in warnings:
            all_warnings.append(f"{club['sabo']} ({sheet_name}): {warning}")

        wire_master_block(master, index, sheet_name)

    clear_unused_master_blocks(master, len(clubs))

    output_path.parent.mkdir(parents=True, exist_ok=True)
    workbook.save(output_path)
    workbook.close()

    return {
        "workbook": workbook_name,
        "clubs": len(clubs),
        "sheets": sheet_names,
        "writes": total_writes,
        "warnings": all_warnings,
        "output": output_path,
    }


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--template", type=Path, default=DEFAULT_TEMPLATE)
    parser.add_argument("--mappings", type=Path, default=DEFAULT_MAPPINGS)
    parser.add_argument("--json-dir", type=Path, default=DEFAULT_JSON_DIR)
    parser.add_argument("--output-dir", type=Path, default=DEFAULT_OUTPUT_DIR)
    parser.add_argument(
        "--only",
        action="append",
        help="Only build this workbook name (repeatable), e.g. RUSA.Faith or EGC",
    )
    args = parser.parse_args()

    for required, label in (
        (args.template, "template"),
        (args.mappings, "mappings"),
        (args.json_dir, "JSON directory"),
    ):
        if not required.exists():
            parser.error(f"{label} not found: {required}")

    mapping = capsheet.load_json(args.mappings)
    grouped = discover_clubs_by_workbook(args.json_dir)
    if not grouped:
        parser.error(f"No club JSON files found in {args.json_dir}")

    if args.only:
        wanted = {name.strip() for name in args.only}
        missing = wanted - set(grouped)
        if missing:
            parser.error(f"Unknown workbook(s): {', '.join(sorted(missing))}")
        grouped = {key: grouped[key] for key in sorted(wanted)}

    print(f"Building {len(grouped)} workbook(s) → {args.output_dir}")
    results = []
    for workbook_name, clubs in grouped.items():
        output_path = args.output_dir / f"{workbook_name}.xlsx"
        print(f"  {workbook_name}: {len(clubs)} clubs → {output_path.name} ...", flush=True)
        result = build_category_workbook(
            workbook_name,
            clubs,
            args.template,
            mapping,
            output_path,
        )
        results.append(result)
        warn_n = len(result["warnings"])
        print(
            f"    done ({result['writes']} cells filled"
            + (f", {warn_n} warnings" if warn_n else "")
            + ")"
        )

    print()
    print(f"Wrote {len(results)} workbooks to {args.output_dir}")
    for result in results:
        print(f"  {result['workbook']}: {result['clubs']} clubs")
    total_warnings = sum(len(r["warnings"]) for r in results)
    if total_warnings:
        print(f"\n{total_warnings} warning(s):")
        for result in results:
            for warning in result["warnings"][:20]:
                print(f"  - {warning}")
            if len(result["warnings"]) > 20:
                print(f"  - ...and {len(result['warnings']) - 20} more in {result['workbook']}")


if __name__ == "__main__":
    main()
