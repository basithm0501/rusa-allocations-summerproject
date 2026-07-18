#!/usr/bin/env python3
"""Create a filled Capsheet workbook for one standardized club JSON file."""

from __future__ import annotations

import argparse
import json
import re
import sys
from collections import defaultdict
from pathlib import Path
from typing import Any

from openpyxl import load_workbook
from openpyxl.utils import get_column_letter

PROJECT_ROOT = Path(__file__).resolve().parents[1]
DEFAULT_TEMPLATE = PROJECT_ROOT / "Capsheet Template.xlsx"
DEFAULT_MAPPINGS = PROJECT_ROOT / "output" / "capsheet_json_mappings.json"
DEFAULT_JSON_DIR = PROJECT_ROOT / "output" / "json"
DEFAULT_OUTPUT_DIR = PROJECT_ROOT / "output" / "capsheets"


def load_json(path: Path) -> dict[str, Any]:
    return json.loads(path.read_text(encoding="utf-8"))


def normalize_text(value: Any) -> str:
    return re.sub(r"\s+", " ", str(value).strip()).casefold()


def get_json_path(data: dict[str, Any], path: str) -> Any:
    """Resolve mapping paths such as details.location or organization.sabo."""
    if not path:
        return None
    if "." not in path:
        return data.get(path)
    root, key = path.split(".", 1)
    nested = data.get(root)
    return nested.get(key) if isinstance(nested, dict) else None


def first_value(data: dict[str, Any], paths: list[str]) -> Any:
    for path in paths:
        value = get_json_path(data, path)
        if value is not None and str(value).strip() != "":
            return value
    return None


def truthy_checkbox(value: Any) -> bool | None:
    if value is None or str(value).strip() == "":
        return None
    if isinstance(value, bool):
        return value
    normalized = normalize_text(value)
    if normalized in {"yes", "true", "1", "checked", "x"}:
        return True
    if normalized in {"no", "false", "0", "unchecked"}:
        return False
    return True


def transform_value(value: Any, transform: str | None) -> Any:
    if transform in {"truthy_to_checkbox", "competition_flag"}:
        return truthy_checkbox(value)
    return value


def build_category_aliases(mapping: dict[str, Any]) -> dict[str, set[str]]:
    aliases: dict[str, set[str]] = {}
    for canonical, values in mapping.get("line_item_aliases", {}).items():
        aliases[normalize_text(canonical)] = {
            normalize_text(canonical),
            *(normalize_text(value) for value in values),
        }
    return aliases


def expand_category_keys(
    category_keys: list[str],
    aliases: dict[str, set[str]],
) -> set[str]:
    expanded: set[str] = set()
    for key in category_keys:
        normalized = normalize_text(key)
        expanded.add(normalized)
        expanded.update(aliases.get(normalized, set()))
    return expanded


def matching_line_items(
    request: dict[str, Any],
    category_keys: list[str],
    aliases: dict[str, set[str]],
) -> list[dict[str, Any]]:
    expanded = expand_category_keys(category_keys, aliases)
    return [
        item
        for item in request.get("line_items", [])
        if normalize_text(item.get("category", "")) in expanded
    ]


def aggregate_line_items(items: list[dict[str, Any]]) -> tuple[float, str | None]:
    amount = round(sum(float(item.get("amount") or 0) for item in items), 2)
    descriptions: list[str] = []
    for item in items:
        description = item.get("description")
        if description is None or str(description).strip() == "":
            continue
        text = str(description).strip()
        if text not in descriptions:
            descriptions.append(text)
    return amount, "\n\n".join(descriptions) if descriptions else None


def write_if_present(worksheet, cell: str, value: Any) -> bool:
    if value is None or (isinstance(value, str) and not value.strip()):
        return False
    target = cell
    for merged_range in worksheet.merged_cells.ranges:
        if cell in merged_range:
            target = f"{get_column_letter(merged_range.min_col)}{merged_range.min_row}"
            break
    worksheet[target] = value
    return True


def fill_organization(
    worksheet,
    club: dict[str, Any],
    mapping: dict[str, Any],
) -> tuple[int, list[str]]:
    writes = 0
    missing: list[str] = []
    for field in mapping["organization"]["fields"]:
        value = get_json_path(club, field["json_path"])
        if value is None:
            if field.get("status") == "not_in_current_json":
                missing.append(field["json_path"])
            continue
        writes += int(write_if_present(worksheet, field["excel_cell"], value))
    return writes, missing


def fill_detail_fields(
    worksheet,
    request: dict[str, Any],
    slot: dict[str, Any],
) -> int:
    writes = 0
    for field in slot.get("fields", []):
        value = first_value(request, field.get("json_paths", []))
        value = transform_value(value, field.get("transform"))
        writes += int(write_if_present(worksheet, field["excel_cell"], value))
    return writes


def fill_line_items(
    worksheet,
    request: dict[str, Any],
    slot: dict[str, Any],
    aliases: dict[str, set[str]],
) -> int:
    writes = 0
    for target in slot.get("line_items", []):
        if target.get("mode") == "detail":
            value = first_value(request, target.get("json_paths", []))
            if value is None:
                fallback = matching_line_items(
                    request,
                    target.get("line_item_fallback_categories", []),
                    aliases,
                )
                value = fallback[0].get("amount") if fallback else None
            writes += int(write_if_present(worksheet, target["amount_cell"], value))
            continue

        items = matching_line_items(
            request,
            target.get("category_keys", []),
            aliases,
        )
        if not items:
            continue
        amount, description = aggregate_line_items(items)
        worksheet[target["amount_cell"]] = amount
        writes += 1
        writes += int(
            write_if_present(worksheet, target["description_cell"], description)
        )
    return writes


def fill_request_slot(
    worksheet,
    request: dict[str, Any],
    slot: dict[str, Any],
    aliases: dict[str, set[str]],
) -> int:
    writes = fill_detail_fields(worksheet, request, slot)
    writes += fill_line_items(worksheet, request, slot, aliases)
    total = slot.get("total")
    if total:
        writes += int(
            write_if_present(
                worksheet,
                total["excel_cell"],
                request.get("total_requested"),
            )
        )
    return writes


def request_total(request: dict[str, Any]) -> float:
    try:
        return float(request.get("total_requested") or 0)
    except (TypeError, ValueError):
        return 0.0


def fill_requests(
    worksheet,
    club: dict[str, Any],
    mapping: dict[str, Any],
) -> tuple[int, list[str]]:
    aliases = build_category_aliases(mapping)
    requests_by_type: dict[str, list[dict[str, Any]]] = defaultdict(list)
    for request in club.get("requests", []):
        requests_by_type[str(request.get("request_type"))].append(request)

    writes = 0
    warnings: list[str] = []
    for request_type in mapping["selection"]["request_order"]:
        section = mapping["request_types"][request_type]
        # Highest total goes leftmost (slot 1), then descending.
        requests = sorted(
            requests_by_type.get(request_type, []),
            key=request_total,
            reverse=True,
        )

        if request_type == "OM":
            if not requests:
                continue
            request = requests[0]
            writes += fill_line_items(worksheet, request, section, aliases)
            writes += int(
                write_if_present(
                    worksheet,
                    section["total"]["excel_cell"],
                    request.get("total_requested"),
                )
            )
            if len(requests) > 1:
                warnings.append(
                    f"{len(requests) - 1} additional OM request(s) did not fit "
                    "the single OM block."
                )
            continue

        slots = section.get("slots", [])
        for request, slot in zip(requests, slots):
            writes += fill_request_slot(worksheet, request, slot, aliases)

        if len(requests) > len(slots):
            warnings.append(
                f"{request_type}: {len(requests)} requests but only "
                f"{len(slots)} template slots; {len(requests) - len(slots)} omitted."
            )
    return writes, warnings


def discover_clubs(json_dir: Path) -> list[dict[str, Any]]:
    clubs: list[dict[str, Any]] = []
    for path in sorted(json_dir.rglob("*.json"), key=lambda item: item.stem):
        data = load_json(path)
        organization = data.get("organization", {})
        clubs.append(
            {
                "path": path,
                "sabo": str(organization.get("sabo", path.stem)),
                "name": str(organization.get("name", "Unknown Organization")),
                "governing_council": organization.get("governing_council"),
            }
        )
    return clubs


def find_club(
    clubs: list[dict[str, Any]],
    query: str,
) -> tuple[dict[str, Any] | None, list[dict[str, Any]]]:
    normalized = normalize_text(query)
    exact_sabo = [club for club in clubs if normalize_text(club["sabo"]) == normalized]
    if len(exact_sabo) == 1:
        return exact_sabo[0], exact_sabo

    exact_name = [club for club in clubs if normalize_text(club["name"]) == normalized]
    if len(exact_name) == 1:
        return exact_name[0], exact_name

    partial = [
        club
        for club in clubs
        if normalized in normalize_text(club["name"])
        or normalized in normalize_text(club["sabo"])
    ]
    return (partial[0], partial) if len(partial) == 1 else (None, partial)


def print_matches(matches: list[dict[str, Any]], limit: int = 25) -> None:
    if not matches:
        print("No matching clubs.")
        return
    print(f"Found {len(matches)} matching clubs:")
    for club in matches[:limit]:
        print(f"  SABO {club['sabo']}: {club['name']}")
    if len(matches) > limit:
        print(f"  ...and {len(matches) - limit} more. Enter a more specific search.")


def prompt_for_club(clubs: list[dict[str, Any]]) -> dict[str, Any]:
    print(f"Loaded {len(clubs)} clubs.")
    while True:
        query = input("Enter a SABO number or organization name: ").strip()
        if not query:
            print("Please enter a SABO number or organization name.")
            continue
        selected, matches = find_club(clubs, query)
        if selected:
            return selected
        print_matches(matches)


def safe_filename(value: str) -> str:
    cleaned = re.sub(r"[^A-Za-z0-9._-]+", "_", value.strip())
    return cleaned.strip("._") or "club"


def create_capsheet(
    club_path: Path,
    template_path: Path,
    mapping_path: Path,
    output_path: Path,
) -> tuple[int, list[str], list[str]]:
    club = load_json(club_path)
    mapping = load_json(mapping_path)
    sheet_name = mapping["template"]["sheet"]

    workbook = load_workbook(template_path)
    if sheet_name not in workbook.sheetnames:
        raise ValueError(
            f"Mapping expects worksheet {sheet_name!r}; template has "
            f"{workbook.sheetnames}."
        )
    worksheet = workbook[sheet_name]

    org_writes, unavailable_org_fields = fill_organization(
        worksheet,
        club,
        mapping,
    )
    request_writes, warnings = fill_requests(worksheet, club, mapping)

    sabo = str(club.get("organization", {}).get("sabo", club_path.stem))
    worksheet.title = f"SABO {sabo}"[:31]
    output_path.parent.mkdir(parents=True, exist_ok=True)
    workbook.save(output_path)
    return org_writes + request_writes, warnings, unavailable_org_fields


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument(
        "--club",
        help="SABO number or unique organization name. Prompts if omitted.",
    )
    parser.add_argument("--template", type=Path, default=DEFAULT_TEMPLATE)
    parser.add_argument("--mappings", type=Path, default=DEFAULT_MAPPINGS)
    parser.add_argument("--json-dir", type=Path, default=DEFAULT_JSON_DIR)
    parser.add_argument("--output", type=Path, help="Override output .xlsx path")
    parser.add_argument(
        "--list",
        action="store_true",
        help="List all available clubs and exit.",
    )
    args = parser.parse_args()

    for required_path, label in (
        (args.template, "template"),
        (args.mappings, "mapping JSON"),
        (args.json_dir, "club JSON directory"),
    ):
        if not required_path.exists():
            parser.error(f"{label} not found: {required_path}")

    clubs = discover_clubs(args.json_dir)
    if not clubs:
        parser.error(f"No club JSON files found in {args.json_dir}")

    if args.list:
        print_matches(clubs, limit=len(clubs))
        return

    if args.club:
        selected, matches = find_club(clubs, args.club)
        if not selected:
            print_matches(matches)
            parser.error("--club must match exactly one club")
    elif sys.stdin.isatty():
        selected = prompt_for_club(clubs)
    else:
        parser.error("--club is required when running non-interactively")

    sabo = selected["sabo"]
    output_path = args.output or (
        DEFAULT_OUTPUT_DIR / f"{safe_filename(sabo)}_Capsheet.xlsx"
    )
    writes, warnings, unavailable = create_capsheet(
        selected["path"],
        args.template,
        args.mappings,
        output_path,
    )

    print(f"Created capsheet for SABO {sabo}: {selected['name']}")
    print(f"  Output: {output_path}")
    print(f"  Cells filled: {writes}")
    if unavailable:
        print(
            "  Not available in current club JSON: "
            + ", ".join(sorted(set(unavailable)))
        )
    for warning in warnings:
        print(f"  WARNING: {warning}")


if __name__ == "__main__":
    main()
