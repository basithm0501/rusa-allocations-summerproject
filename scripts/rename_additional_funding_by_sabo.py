#!/usr/bin/env python3
"""Rename Additional Funding Request files to their SABO number."""

from __future__ import annotations

import argparse
import csv
import re
from collections import defaultdict
from pathlib import Path

import openpyxl
import pdfplumber

FOLDER = Path(__file__).resolve().parents[1] / "input_data" / "AdditionalFundingRequests"
SABO_PATTERN = re.compile(r"SABO\s*#?\s*:?\s*(\d+)", re.IGNORECASE)
SKIP_SHEETS = {"example", "examples"}


def _normalize_sabo(val) -> str | None:
    if val is None:
        return None
    if isinstance(val, (int, float)) and not isinstance(val, bool):
        return str(int(val))
    match = re.search(r"(\d+)", str(val).strip())
    return str(int(match.group(1))) if match else None


def _is_filled(val) -> bool:
    if val is None:
        return False
    if isinstance(val, str) and not val.strip():
        return False
    return True


def extract_sabo_from_excel(path: Path) -> str | None:
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    try:
        sheets = [s for s in wb.sheetnames if s.strip().lower() not in SKIP_SHEETS]
        if not sheets:
            sheets = wb.sheetnames[:1]

        for sheet_name in sheets:
            ws = wb[sheet_name]
            rows = list(ws.iter_rows(min_row=1, max_row=40, values_only=True))
            for r_idx, row in enumerate(rows):
                for i, cell in enumerate(row):
                    if cell is None:
                        continue
                    text = str(cell).strip()
                    if not re.match(r"SABO\s*#?\s*:?\s*$", text, re.IGNORECASE):
                        match = SABO_PATTERN.search(text)
                        if match and re.match(r"SABO", text, re.IGNORECASE):
                            org = None
                            if r_idx > 0:
                                prev = rows[r_idx - 1]
                                if prev[0] and "ORGANIZATION" in str(prev[0]).upper():
                                    org = prev[1] if len(prev) > 1 else None
                            if org is None or _is_filled(org):
                                return str(int(match.group(1)))
                        continue

                    sabo = _normalize_sabo(row[i + 1]) if i + 1 < len(row) else None
                    if not sabo:
                        continue
                    org = None
                    if r_idx > 0:
                        prev = rows[r_idx - 1]
                        if prev[0] and "ORGANIZATION" in str(prev[0]).upper():
                            org = prev[1] if len(prev) > 1 else None
                    if _is_filled(org):
                        return sabo
    finally:
        wb.close()
    return None


def extract_sabo_from_pdf(path: Path) -> str | None:
    text_parts = []
    with pdfplumber.open(path) as pdf:
        for page in pdf.pages[:3]:
            text_parts.append(page.extract_text() or "")
    text = "\n".join(text_parts)

    match = re.search(
        r"ORGANIZATION\s+NAME:\s*(.+?)\s*SABO\s*#?\s*(\d+)",
        text,
        re.IGNORECASE | re.DOTALL,
    )
    if match:
        org = match.group(1).strip()
        if org and org.lower() not in ("", "none"):
            return str(int(match.group(2)))

    match = SABO_PATTERN.search(text)
    if match:
        return str(int(match.group(1)))

    lines = text.splitlines()
    for i, line in enumerate(lines):
        if re.search(r"SABO", line, re.IGNORECASE):
            match = SABO_PATTERN.search(line)
            if match:
                return str(int(match.group(1)))
            if i + 1 < len(lines):
                match = re.search(r"(\d{2,5})", lines[i + 1])
                if match:
                    return str(int(match.group(1)))
    return None


def extract_sabo(path: Path) -> str | None:
    ext = path.suffix.lower()
    if ext in (".xlsx", ".xlsm", ".xls"):
        return extract_sabo_from_excel(path)
    if ext == ".pdf":
        return extract_sabo_from_pdf(path)
    return None


def target_name(sabo: str, ext: str, used_names: set[str]) -> str:
    base = f"{sabo}{ext}"
    if base not in used_names:
        return base
    n = 2
    while f"{sabo}_{n}{ext}" in used_names:
        n += 1
    return f"{sabo}_{n}{ext}"


def rename_files(dry_run: bool = False) -> list[dict]:
    used_names: set[str] = set()
    results: list[dict] = []

    for path in sorted(FOLDER.iterdir()):
        if not path.is_file() or path.name.startswith("."):
            continue

        sabo = None
        error = None
        try:
            sabo = extract_sabo(path)
        except Exception as exc:  # noqa: BLE001 - report and continue
            error = str(exc)

        if not sabo:
            results.append(
                {
                    "original_name": path.name,
                    "new_name": "",
                    "sabo": "",
                    "status": "skipped",
                    "error": error or "SABO not found",
                }
            )
            continue

        new_name = target_name(sabo, path.suffix.lower(), used_names)
        used_names.add(new_name)
        new_path = path.with_name(new_name)

        if path.name == new_name:
            status = "unchanged"
        elif dry_run:
            status = "would_rename"
        else:
            path.rename(new_path)
            status = "renamed"

        results.append(
            {
                "original_name": path.name,
                "new_name": new_name,
                "sabo": sabo,
                "status": status,
                "error": error or "",
            }
        )

    return results


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument(
        "--dry-run",
        action="store_true",
        help="Show planned renames without changing files",
    )
    parser.add_argument(
        "--log",
        type=Path,
        default=FOLDER / "sabo_rename_log.csv",
        help="CSV log path",
    )
    args = parser.parse_args()

    results = rename_files(dry_run=args.dry_run)
    args.log.parent.mkdir(parents=True, exist_ok=True)
    with args.log.open("w", newline="", encoding="utf-8") as fh:
        writer = csv.DictWriter(
            fh,
            fieldnames=["original_name", "new_name", "sabo", "status", "error"],
        )
        writer.writeheader()
        writer.writerows(results)

    counts = defaultdict(int)
    for row in results:
        counts[row["status"]] += 1

    print(f"Log written to: {args.log}")
    for status, count in sorted(counts.items()):
        print(f"  {status}: {count}")


if __name__ == "__main__":
    main()
