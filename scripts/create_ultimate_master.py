#!/usr/bin/env python3
"""Build UltimateMaster.xlsx linking every club sheet across output/final workbooks.

Creates one row per club with cross-workbook Excel formulas:

  ORG NAME | SABO | OM REQUESTED | OM FUNDED | PROGRAM REQUESTED | PROGRAM FUNDED

Pointing at each club sheet's totals block (B2 / B3 / B154 / B156 / B174 / B175).

Funded cells will show 0 or link/calc errors until FUND? decisions are made and
Excel can resolve the external workbook links (open UltimateMaster from output/final).
"""

from __future__ import annotations

import argparse
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font

PROJECT_ROOT = Path(__file__).resolve().parents[1]
DEFAULT_FINAL_DIR = PROJECT_ROOT / "output" / "final"
DEFAULT_OUTPUT = DEFAULT_FINAL_DIR / "UltimateMaster.xlsx"

SKIP_SHEETS = {"MASTER", "TEMPLATE", "SUPPLEMENTAL", "IMPACT"}
SKIP_WORKBOOK_PREFIXES = ("~$",)
SKIP_WORKBOOK_NAMES = {"ultimatemaster.xlsx"}

# Club sheet cells (same as MASTER wiring in create_final_capsheets.py)
CELL_ORG_NAME = "B2"
CELL_SABO = "B3"
CELL_OM_REQUESTED = "B154"
CELL_OM_FUNDED = "B156"
CELL_PROGRAM_REQUESTED = "B174"
CELL_PROGRAM_FUNDED = "B175"

HEADERS = [
    "ORG NAME",
    "SABO",
    "OM REQUESTED",
    "OM FUNDED",
    "PROGRAM REQUESTED",
    "PROGRAM FUNDED",
]


def external_formula(workbook_name: str, sheet_name: str, cell: str) -> str:
    """Excel external reference into a workbook sitting next to UltimateMaster."""
    sheet = sheet_name.replace("'", "''")
    return f"='[{workbook_name}]{sheet}'!{cell}"


def list_category_workbooks(final_dir: Path) -> list[Path]:
    workbooks: list[Path] = []
    for path in sorted(final_dir.glob("*.xlsx")):
        if path.name.startswith(SKIP_WORKBOOK_PREFIXES):
            continue
        if path.name.casefold() in SKIP_WORKBOOK_NAMES:
            continue
        workbooks.append(path)
    return workbooks


def discover_clubs(final_dir: Path) -> list[dict[str, str]]:
    """Return club rows sorted by workbook name, then sheet name."""
    clubs: list[dict[str, str]] = []
    for path in list_category_workbooks(final_dir):
        wb = load_workbook(path, read_only=True, data_only=False)
        try:
            for sheet_name in wb.sheetnames:
                if sheet_name in SKIP_SHEETS:
                    continue
                clubs.append(
                    {
                        "workbook": path.name,
                        "sheet": sheet_name,
                    }
                )
        finally:
            wb.close()
    clubs.sort(key=lambda row: (row["workbook"].casefold(), row["sheet"].casefold()))
    return clubs


def build_ultimate_master(final_dir: Path, output_path: Path) -> int:
    clubs = discover_clubs(final_dir)
    wb = Workbook()
    ws = wb.active
    ws.title = "MASTER"

    ws["A1"] = "ULTIMATE MASTER — all clubs"
    ws["A1"].font = Font(bold=True, size=14)
    ws.merge_cells("A1:F1")

    ws["A2"] = (
        "Values are live formulas into category workbooks in this folder. "
        "Open this file from output/final so Excel can resolve links. "
        "OM/PROGRAM FUNDED use cut-applied totals (B156 / B175)."
    )
    ws["A2"].alignment = Alignment(wrap_text=True)
    ws.merge_cells("A2:F2")
    ws.row_dimensions[2].height = 36

    for col, header in enumerate(HEADERS, start=1):
        cell = ws.cell(row=4, column=col, value=header)
        cell.font = Font(bold=True)

    for index, club in enumerate(clubs):
        row = 5 + index
        book = club["workbook"]
        sheet = club["sheet"]
        ws.cell(row=row, column=1, value=external_formula(book, sheet, CELL_ORG_NAME))
        ws.cell(row=row, column=2, value=external_formula(book, sheet, CELL_SABO))
        ws.cell(row=row, column=3, value=external_formula(book, sheet, CELL_OM_REQUESTED))
        ws.cell(row=row, column=4, value=external_formula(book, sheet, CELL_OM_FUNDED))
        ws.cell(row=row, column=5, value=external_formula(book, sheet, CELL_PROGRAM_REQUESTED))
        ws.cell(row=row, column=6, value=external_formula(book, sheet, CELL_PROGRAM_FUNDED))

    # Totals row
    if clubs:
        last = 4 + len(clubs)
        total_row = last + 1
        ws.cell(row=total_row, column=1, value="TOTAL").font = Font(bold=True)
        for col, letter in enumerate("CDEF", start=3):
            ws.cell(
                row=total_row,
                column=col,
                value=f"=SUM({letter}5:{letter}{last})",
            ).font = Font(bold=True)

    ws.column_dimensions["A"].width = 40
    ws.column_dimensions["B"].width = 12
    for letter in "CDEF":
        ws.column_dimensions[letter].width = 18

    # Helper index of source workbooks
    index = wb.create_sheet("SOURCES")
    index["A1"] = "Source workbooks"
    index["A1"].font = Font(bold=True)
    index["A2"] = "Workbook"
    index["B2"] = "Club sheets"
    index["A2"].font = Font(bold=True)
    index["B2"].font = Font(bold=True)
    counts: dict[str, int] = {}
    for club in clubs:
        counts[club["workbook"]] = counts.get(club["workbook"], 0) + 1
    for i, (name, count) in enumerate(sorted(counts.items()), start=3):
        index.cell(row=i, column=1, value=name)
        index.cell(row=i, column=2, value=count)
    index.column_dimensions["A"].width = 28
    index.column_dimensions["B"].width = 14

    output_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(output_path)
    wb.close()
    return len(clubs)


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument(
        "--final-dir",
        type=Path,
        default=DEFAULT_FINAL_DIR,
        help="Folder of category capsheet workbooks",
    )
    parser.add_argument(
        "--output",
        type=Path,
        default=DEFAULT_OUTPUT,
        help="Ultimate master workbook path",
    )
    args = parser.parse_args()

    if not args.final_dir.exists():
        parser.error(f"Final dir not found: {args.final_dir}")

    print(f"Scanning {args.final_dir} ...")
    count = build_ultimate_master(args.final_dir, args.output)
    print(f"Wrote {count} club rows → {args.output}")
    print(
        "Open UltimateMaster.xlsx from that folder in Excel and enable external links "
        "when prompted so formulas resolve."
    )


if __name__ == "__main__":
    main()
