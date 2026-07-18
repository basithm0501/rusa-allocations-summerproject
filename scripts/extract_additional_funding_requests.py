#!/usr/bin/env python3
"""Extract Additional Funding Request forms into a single CSV."""

from __future__ import annotations

import argparse
import csv
import re
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any

import openpyxl
import pdfplumber

FOLDER = Path(__file__).resolve().parents[1] / "input_data" / "AdditionalFundingRequests"
OUTPUT_CSV = FOLDER / "AdditionalFundingRequests.csv"
SKIP_LOG = FOLDER / "additional_funding_skipped.csv"

SKIP_SHEETS = {"example", "examples"}

TYPE_ORDER = ["capital", "standalone", "media", "competition", "series", "trip"]

TYPE_PREFIX = {
    "capital": "CAPITAL",
    "standalone": "STANDALONE",
    "media": "MEDIA",
    "competition": "COMPETITION",
    "series": "SERIES",
    "trip": "TRIP",
}

SECTION_PATTERNS = {
    "capital": re.compile(r"^CAPITAL\s*&\s*PROJECT\s*BASED\s*FUNDING\s*REQUEST", re.I),
    "standalone": re.compile(r"^STAND-ALONE\s*PROGRAM", re.I),
    "media": re.compile(r"^MEDIA\s*REQUEST", re.I),
    "competition": re.compile(r"^COMPETITION/CONFERENCE\s*REQUEST", re.I),
    "series": re.compile(r"^SERIES\s*PROGRAM\s*REQUEST", re.I),
    "trip": re.compile(r"^TRIP\s*REQUEST", re.I),
}

REQUEST_SCHEMAS: dict[str, dict[str, list[str]]] = {
    "capital": {
        "fields": [
            "project name",
            "project description",
            "active member count",
            "stage (new build, iteration, maintenance, etc.)",
            "expected outcome (competition, prototype, research, etc)",
            "Will this purchase be used in future years? (SELECT IF \"YES\", if \"no\", leave blank)",
        ],
        "line_items": [
            "equipment & materials",
            "tools & machinery",
            "safety & compliance",
            "maintenance & repairs",
            "external services",
            "other",
        ],
    },
    "standalone": {
        "fields": [
            "event name",
            "event description",
            "location",
            "admission fee",
            "attendance",
        ],
        "line_items": [
            "Room Rental & Equipment",
            "Advertising",
            "Food",
            "Supplies/Duplications",
            "Contract: Film Rights/Royalties",
            "Contract: Speaker fee",
            "Contract: Accompanist",
            "Contract: DJ",
            "Contract: Live Music/performance",
            "Contract: Other",
            "Other",
        ],
    },
    "media": {
        "fields": [
            "publication name",
            "publication description",
            "publication type (newspaper, magazine, journal, etc.)",
        ],
        "line_items": [
            "Number Of Issues",
            "Number of Copies Per Issue",
            "Number of Pages Per Issue",
            "Total Printing Cost",
            "Total Delivery Cost",
            "Other",
        ],
    },
    "competition": {
        "fields": [
            "Name of Competition/Conference",
            "Description of Competition/Conference",
            "SELECT IF THIS IS A COMPETITION",
            "Number of installments",
            "Location",
            "Date(s)",
            "Attendance",
        ],
        "line_items": [
            "Transportation **Per Trip if Series",
            "Parking **Per Trip if Series",
            "Food **Per Trip if Series",
            "Lodging",
            "Registration Fees",
            "Other",
        ],
    },
    "series": {
        "fields": [
            "event name",
            "event description",
            "Number of installments",
            "location",
            "admission fee",
            "attendance",
            "Dates",
        ],
        "line_items": [
            "Room Rental and Equipment",
            "Advertising",
            "Food",
            "Supplies/Duplications",
            "Contracts",
            "Other",
        ],
    },
    "trip": {
        "fields": [
            "Name of Trip",
            "Description of Trip",
            "Number of installments (1 if it is not a series)",
            "Location",
            "Date(s)",
            "Attendance",
        ],
        "line_items": [
            "Advertising",
            "Transportation/Parking/Tolls",
            "Admission/Registration Fees",
            "Food",
            "Other",
        ],
    },
}


def normalize_key(text: Any) -> str:
    if text is None:
        return ""
    s = str(text).strip().lower()
    s = re.sub(r"\s+", " ", s)
    s = s.rstrip(": ")
    s = re.sub(r"\*+", "", s)
    return s


def normalize_line_item_key(text: Any) -> str:
    key = normalize_key(text)
    key = key.replace("room rental and equipment", "room rental & equipment")
    key = key.replace("food **per trip if series", "food")
    key = key.replace("parking **per trip if series", "parking")
    key = key.replace("transportation **per trip if series", "transportation")
    return key


def schema_line_item_lookup(rtype: str) -> dict[str, str]:
    lookup: dict[str, str] = {}
    for item in REQUEST_SCHEMAS[rtype]["line_items"]:
        lookup[normalize_line_item_key(item)] = item
    return lookup


def schema_field_lookup(rtype: str) -> dict[str, str]:
    lookup: dict[str, str] = {}
    for item in REQUEST_SCHEMAS[rtype]["fields"]:
        lookup[normalize_key(item)] = item
    return lookup


def detect_section_type(text: Any) -> str | None:
    if text is None:
        return None
    s = str(text).strip()
    for rtype, pattern in SECTION_PATTERNS.items():
        if pattern.search(s):
            return rtype
    return None


def parse_amount(val: Any) -> float | None:
    if val is None:
        return None
    if isinstance(val, bool):
        return None
    if isinstance(val, (int, float)):
        return float(val)
    s = str(val).strip()
    if not s:
        return None
    s = s.replace("$", "").replace(",", "")
    match = re.search(r"-?\d+(?:\.\d+)?", s)
    return float(match.group(0)) if match else None


def format_cell_value(val: Any) -> str:
    if val is None:
        return ""
    if isinstance(val, bool):
        return "YES" if val else ""
    if isinstance(val, float) and val.is_integer():
        return str(int(val))
    return str(val).strip()


NAME_DESCRIPTION_PAIRS = {
    "event name": "event description",
    "project name": "project description",
    "publication name": "publication description",
    "name of competition/conference": "description of competition/conference",
    "name of trip": "description of trip",
}


def is_description_field(field_name: str) -> bool:
    return normalize_key(field_name) in {normalize_key(v) for v in NAME_DESCRIPTION_PAIRS.values()}


def is_name_field(field_name: str) -> bool:
    return normalize_key(field_name) in NAME_DESCRIPTION_PAIRS


def looks_like_field_label(val: Any) -> bool:
    text = normalize_key(val)
    if not text:
        return False
    if text.endswith(":"):
        return True
    if "funding categories" in text:
        return True
    if "amount ($)" in text:
        return True
    label_fragments = (
        "project name",
        "project description",
        "active member count",
        "expected outcome",
        "event name",
        "event description",
        "publication name",
        "publication description",
        "publication type",
        "name of competition",
        "description of competition",
        "select if this is a competition",
        "number of installments",
        "name of trip",
        "description of trip",
        "admission fee",
        "attendance",
        "location",
        "date(s)",
        "dates",
        "leave blank if it is a conference",
        "will this purchase be used in future years",
        "stage (new build",
        "transportation/parking/tolls",
        "admission/registration fees",
        "room rental",
        "supplies/duplications",
        "registration fees",
        "lodging",
        "advertising",
        "food",
        "other",
        "parking",
        "transportation",
        "contracts",
    )
    if any(fragment in text for fragment in label_fragments):
        return True
    colon_count = text.count(":")
    return colon_count >= 2


@dataclass
class ParsedRequest:
    rtype: str
    fields: dict[str, Any] = field(default_factory=dict)
    line_items: dict[str, dict[str, Any]] = field(default_factory=dict)
    total: Any = None

    def is_filled(self) -> bool:
        for val in self.fields.values():
            text = format_cell_value(val)
            if text and not looks_like_field_label(text):
                return True
        for item in self.line_items.values():
            if parse_amount(item.get("amount")) not in (None, 0.0):
                return True
            desc = format_cell_value(item.get("description"))
            if desc and not looks_like_field_label(desc):
                return True
        total = parse_amount(self.total)
        return total not in (None, 0.0)


def new_request(rtype: str) -> ParsedRequest:
    return ParsedRequest(
        rtype=rtype,
        fields={f: None for f in REQUEST_SCHEMAS[rtype]["fields"]},
        line_items={
            item: {"amount": None, "description": None}
            for item in REQUEST_SCHEMAS[rtype]["line_items"]
        },
    )


def assign_field(req: ParsedRequest, label: Any, value: Any) -> None:
    lookup = schema_field_lookup(req.rtype)
    key = normalize_key(label)
    if key in lookup:
        req.fields[lookup[key]] = value


def assign_line_item(req: ParsedRequest, label: Any, amount: Any, description: Any) -> None:
    lookup = schema_line_item_lookup(req.rtype)
    key = normalize_line_item_key(label)
    if key in lookup:
        canonical = lookup[key]
        req.line_items[canonical]["amount"] = amount
        req.line_items[canonical]["description"] = description
        return

    other = "other" if req.rtype == "capital" else "Other"
    if other not in req.line_items:
        return
    existing_amt = parse_amount(req.line_items[other]["amount"]) or 0.0
    new_amt = parse_amount(amount) or 0.0
    req.line_items[other]["amount"] = existing_amt + new_amt if (existing_amt or new_amt) else None

    parts = []
    for part in (req.line_items[other]["description"], description, str(label).strip()):
        text = format_cell_value(part)
        if text:
            parts.append(text)
    req.line_items[other]["description"] = "; ".join(parts) if parts else None


def parse_rows(rows: list[tuple[Any, ...]]) -> list[ParsedRequest]:
    requests: list[ParsedRequest] = []
    current: ParsedRequest | None = None
    in_funding_table = False

    for row in rows:
        col_a = row[0] if len(row) > 0 else None
        col_b = row[1] if len(row) > 1 else None
        col_c = row[2] if len(row) > 2 else None

        section = detect_section_type(col_a)
        if section:
            if current and current.is_filled():
                requests.append(current)
            current = new_request(section)
            in_funding_table = False
            continue

        if current is None:
            continue

        label = normalize_key(col_a)
        if label == "funding categories":
            in_funding_table = True
            continue

        if label.startswith("total"):
            current.total = col_b
            in_funding_table = False
            continue

        if in_funding_table and col_a is not None:
            assign_line_item(current, col_a, col_b, col_c)
            continue

        if col_a is not None and not in_funding_table:
            lowered = str(col_a).strip().lower()
            if lowered.startswith("since this is a new category"):
                continue
            if lowered.startswith("explanation here please"):
                continue
            assign_field(current, col_a, col_b)

    if current and current.is_filled():
        requests.append(current)

    return requests


def load_excel_rows(path: Path) -> list[tuple[Any, ...]]:
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    all_rows: list[tuple[Any, ...]] = []
    try:
        sheets = [s for s in wb.sheetnames if s.strip().lower() not in SKIP_SHEETS]
        for sheet_name in sheets:
            ws = wb[sheet_name]
            for row in ws.iter_rows(values_only=True):
                all_rows.append(tuple(row))
    finally:
        wb.close()
    return all_rows


def split_pdf_sections(text: str) -> list[tuple[str, str]]:
    headers = [
        ("capital", r"CAPITAL\s*&\s*PROJECT\s*BASED\s*FUNDING\s*REQUEST"),
        ("standalone", r"STAND-ALONE\s*PROGRAM\w*\s*REQUEST"),
        ("media", r"MEDIA\s*REQUEST"),
        ("competition", r"COMPETITION/CONFERENCE\s*REQUEST"),
        ("series", r"SERIES\s*PROGRAM\s*REQUEST"),
        ("trip", r"TRIP\s*REQUEST:?"),
    ]
    matches: list[tuple[int, str, str]] = []
    for rtype, pattern in headers:
        for match in re.finditer(pattern, text, re.I):
            matches.append((match.start(), rtype, match.group(0)))

    matches.sort(key=lambda x: x[0])
    sections: list[tuple[str, str]] = []
    for idx, (start, rtype, _) in enumerate(matches):
        end = matches[idx + 1][0] if idx + 1 < len(matches) else len(text)
        sections.append((rtype, text[start:end]))
    return sections


def _pdf_field_lookup(rtype: str) -> dict[str, str]:
    lookup = schema_field_lookup(rtype)
    aliases = {
        "name of trip": "Name of Trip",
        "description of trip": "Description of Trip",
        "name of competition/conference": "Name of Competition/Conference",
        "description of competition/conference": "Description of Competition/Conference",
        "program name": "event name",
        "program description/goal": "event description",
        "select if this is a competition": "SELECT IF THIS IS A COMPETITION",
        "select if this is a competition (leave blank if it is a conference)": "SELECT IF THIS IS A COMPETITION",
        "number of installments (1 if it is not a series)": "Number of installments",
    }
    schema_fields = {normalize_key(f): f for f in REQUEST_SCHEMAS[rtype]["fields"]}
    for alias, target in aliases.items():
        if normalize_key(target) in schema_fields:
            lookup[alias] = schema_fields[normalize_key(target)]
    return lookup


def _is_pdf_field_line(line: str, field_lookup: dict[str, str]) -> bool:
    match = re.match(r"^(.+?):\s*(.*)$", line)
    if not match:
        return False
    return normalize_key(match.group(1)) in field_lookup


def _parse_pdf_funding_line(
    line: str, lines: list[str], index: int, rtype: str
) -> tuple[str | None, Any, str | None, int]:
    line_item_keys = set(schema_line_item_lookup(rtype).keys())

    match = re.match(r"^(.+?):\s*(?:\$\s*)?([\d,]+(?:\.\d+)?)?\s*(.*)$", line)
    if not match:
        match = re.match(r"^(.+?)\s+\$\s*([\d,]+(?:\.\d+)?)\s*(.*)$", line)
    if not match:
        return None, None, None, 1

    label, amount_str, desc = match.groups()
    label_key = normalize_line_item_key(label)
    if label_key not in line_item_keys and not label.lower().startswith("contract"):
        return None, None, None, 1

    extra_desc: list[str] = []
    consumed = 1
    next_index = index + 1
    while next_index < len(lines):
        nxt = lines[next_index].strip()
        if not nxt:
            consumed += 1
            next_index += 1
            continue
        upper = nxt.upper()
        if upper.startswith("TOTAL") or "FUNDING CATEGORIES" in upper or detect_section_type(nxt):
            break
        if _is_pdf_field_line(nxt, _pdf_field_lookup(rtype)):
            break
        if re.match(r"^.+:\s*(?:\$\s*)?[\d,]", nxt) or re.match(r"^.+\s+\$\s*[\d,]", nxt):
            break
        if re.match(r"^.+:\s*$", nxt):
            break
        extra_desc.append(nxt)
        consumed += 1
        next_index += 1

    full_desc = " ".join(part for part in [desc.strip(), *extra_desc] if part).strip() or None
    return label, parse_amount(amount_str) if amount_str else None, full_desc, consumed


def parse_pdf_section(rtype: str, section_text: str) -> ParsedRequest:
    req = new_request(rtype)
    field_lookup = _pdf_field_lookup(rtype)
    lines = section_text.splitlines()

    start = 0
    if lines and detect_section_type(lines[0]):
        start = 1

    in_funding = False
    current_field: str | None = None
    current_parts: list[str] = []
    pending_funding_desc: list[str] = []

    def flush_field() -> None:
        nonlocal current_field, current_parts
        if current_field and current_parts:
            value = " ".join(current_parts).strip()
            if value and not looks_like_field_label(value):
                req.fields[current_field] = value
        current_field = None
        current_parts = []

    index = start
    while index < len(lines):
        line = lines[index].strip()
        if not line:
            index += 1
            continue

        if detect_section_type(line):
            break

        upper = line.upper()
        if "FUNDING CATEGORIES" in upper:
            flush_field()
            in_funding = True
            index += 1
            continue

        if upper.startswith("TOTAL"):
            flush_field()
            total_match = re.search(r"([\d,]+(?:\.\d+)?)", line.replace("$", ""))
            if total_match:
                req.total = parse_amount(total_match.group(1))
            in_funding = False
            index += 1
            continue

        if in_funding:
            flush_field()
            label, amount, desc, consumed = _parse_pdf_funding_line(line, lines, index, rtype)
            if label:
                prefix = " ".join(pending_funding_desc).strip()
                if prefix:
                    desc = f"{prefix} {desc}".strip() if desc else prefix
                pending_funding_desc = []
                assign_line_item(req, label, amount, desc)
            else:
                pending_funding_desc.append(line)
            index += consumed if label else 1
            continue

        field_match = re.match(r"^(.+?):\s*(.*)$", line)
        if field_match:
            label_raw, value = field_match.groups()
            key = normalize_key(label_raw)
            if key in field_lookup:
                new_field = field_lookup[key]
                if is_description_field(new_field) and current_field and is_name_field(current_field):
                    name_value = current_parts[0] if current_parts else value
                    desc_parts = current_parts[1:]
                    req.fields[current_field] = name_value
                    current_field = new_field
                    current_parts = desc_parts + ([value.strip()] if value.strip() else [])
                else:
                    flush_field()
                    current_field = new_field
                    current_parts = [value.strip()] if value.strip() else []
            else:
                flush_field()
            index += 1
            continue

        if current_field and not looks_like_field_label(line):
            current_parts.append(line)
        index += 1

    flush_field()
    return req


def parse_pdf(path: Path) -> list[ParsedRequest]:
    text_parts: list[str] = []
    with pdfplumber.open(path) as pdf:
        for page in pdf.pages:
            text_parts.append(page.extract_text() or "")
    text = "\n".join(text_parts)
    # Drop example template content if present
    example_idx = text.find("ORGANIZATION NAME: Star Wars Alliance")
    if example_idx != -1:
        text = text[:example_idx]

    requests: list[ParsedRequest] = []
    for rtype, section_text in split_pdf_sections(text):
        req = parse_pdf_section(rtype, section_text)
        if req.is_filled():
            requests.append(req)
    return requests


def parse_file(path: Path) -> list[ParsedRequest]:
    ext = path.suffix.lower()
    if ext in (".xlsx", ".xlsm", ".xls"):
        rows = load_excel_rows(path)
        return parse_rows(rows)
    if ext == ".pdf":
        return parse_pdf(path)
    raise ValueError(f"Unsupported file type: {ext}")


def sabo_from_filename(path: Path) -> str:
    stem = path.stem
    if "_" in stem:
        return stem.split("_")[0]
    return stem


def build_columns(max_counts: dict[str, int]) -> list[str]:
    columns = ["SABO"]
    for rtype in TYPE_ORDER:
        count = max_counts.get(rtype, 0)
        prefix = TYPE_PREFIX[rtype]
        schema = REQUEST_SCHEMAS[rtype]
        for n in range(1, count + 1):
            for field_name in schema["fields"]:
                columns.append(f"{prefix} {n} - {field_name}")
            for item in schema["line_items"]:
                columns.append(f"{prefix} {n} - {item} amount")
                columns.append(f"{prefix} {n} - {item} description")
            columns.append(f"{prefix} {n} - TOTAL")
    return columns


def request_to_cells(req: ParsedRequest, prefix: str, index: int) -> dict[str, str]:
    cells: dict[str, str] = {}
    schema = REQUEST_SCHEMAS[req.rtype]
    for field_name in schema["fields"]:
        cells[f"{prefix} {index} - {field_name}"] = format_cell_value(req.fields.get(field_name))
    for item in schema["line_items"]:
        item_data = req.line_items.get(item, {})
        amount = item_data.get("amount")
        cells[f"{prefix} {index} - {item} amount"] = format_cell_value(amount)
        cells[f"{prefix} {index} - {item} description"] = format_cell_value(item_data.get("description"))
    cells[f"{prefix} {index} - TOTAL"] = format_cell_value(req.total)
    return cells


def group_requests(requests: list[ParsedRequest]) -> dict[str, list[ParsedRequest]]:
    grouped = {rtype: [] for rtype in TYPE_ORDER}
    for req in requests:
        grouped[req.rtype].append(req)
    return grouped


def build_row(sabo: str, grouped: dict[str, list[ParsedRequest]], columns: list[str]) -> dict[str, str]:
    row = {col: "" for col in columns}
    row["SABO"] = sabo
    for rtype in TYPE_ORDER:
        prefix = TYPE_PREFIX[rtype]
        for idx, req in enumerate(grouped[rtype], start=1):
            row.update(request_to_cells(req, prefix, idx))
    return row


def extract_all(folder: Path) -> tuple[list[dict[str, str]], list[dict[str, str]], list[str]]:
    parsed_files: list[tuple[str, list[ParsedRequest]]] = []
    skipped: list[dict[str, str]] = []

    files = sorted(
        p for p in folder.iterdir() if p.is_file() and p.suffix.lower() in {".xlsx", ".xlsm", ".xls", ".pdf"}
    )

    for path in files:
        sabo = sabo_from_filename(path)
        try:
            requests = parse_file(path)
            if not requests:
                skipped.append(
                    {
                        "file": path.name,
                        "sabo": sabo,
                        "reason": "No filled funding requests found",
                    }
                )
                continue
            parsed_files.append((sabo, requests))
        except Exception as exc:  # noqa: BLE001 - collect and continue
            skipped.append({"file": path.name, "sabo": sabo, "reason": str(exc)})

    max_counts = {rtype: 0 for rtype in TYPE_ORDER}
    for _, requests in parsed_files:
        grouped = group_requests(requests)
        for rtype in TYPE_ORDER:
            max_counts[rtype] = max(max_counts[rtype], len(grouped[rtype]))

    columns = build_columns(max_counts)
    rows: list[dict[str, str]] = []
    for sabo, requests in parsed_files:
        grouped = group_requests(requests)
        rows.append(build_row(sabo, grouped, columns))

    return rows, skipped, columns


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--folder", type=Path, default=FOLDER)
    parser.add_argument("--output", type=Path, default=OUTPUT_CSV)
    parser.add_argument("--skip-log", type=Path, default=SKIP_LOG)
    args = parser.parse_args()

    rows, skipped, columns = extract_all(args.folder)

    args.output.parent.mkdir(parents=True, exist_ok=True)
    with args.output.open("w", newline="", encoding="utf-8") as fh:
        writer = csv.DictWriter(fh, fieldnames=columns, extrasaction="ignore")
        writer.writeheader()
        writer.writerows(rows)

    with args.skip_log.open("w", newline="", encoding="utf-8") as fh:
        writer = csv.DictWriter(fh, fieldnames=["file", "sabo", "reason"])
        writer.writeheader()
        writer.writerows(skipped)

    print(f"Wrote {len(rows)} rows to {args.output}")
    print(f"Skipped {len(skipped)} files (see {args.skip_log})")
    print("Max request counts per type:")
    for rtype in TYPE_ORDER:
        prefix = TYPE_PREFIX[rtype]
        count = sum(1 for col in columns if col.startswith(f"{prefix} 1 -"))
        if count:
            max_n = max(
                int(col.split()[1]) for col in columns if col.startswith(prefix + " ") and " - " in col
            )
            print(f"  {prefix}: {max_n}")


if __name__ == "__main__":
    main()
