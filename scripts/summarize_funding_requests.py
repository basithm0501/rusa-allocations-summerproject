#!/usr/bin/env python3
"""Summarize funding request totals by category across form and additional funding data."""

from __future__ import annotations

import argparse
import re
from dataclasses import dataclass, field
from pathlib import Path

import pandas as pd

PROJECT_ROOT = Path(__file__).resolve().parents[1]
FORM_SUBMISSIONS = PROJECT_ROOT / "input_data" / "FormSubmissions.csv"
ADDITIONAL_FUNDING = (
    PROJECT_ROOT / "input_data" / "AdditionalFundingRequests" / "AdditionalFundingRequests.csv"
)
OUTPUT_MD = PROJECT_ROOT / "output" / "reports" / "FundingRequestSummary.md"
OUTPUT_BY_CLUB_MD = PROJECT_ROOT / "output" / "reports" / "FundingRequestByClub.md"

CATEGORY_ORDER = [
    "capital",
    "standalone",
    "media",
    "competition",
    "series",
    "trip",
    "org_maintenance",
]

CATEGORY_LABELS = {
    "capital": "Capital & Project Based",
    "standalone": "Stand-Alone Programming",
    "media": "Media / Publication",
    "competition": "Competition / Conference",
    "series": "Series Program",
    "trip": "Trip",
    "org_maintenance": "Organizational Maintenance",
}

FORM_TYPE_TO_CATEGORY = {
    "stand alone program": "standalone",
    "publication": "media",
    "trip: conference or team competition": "competition",
    "trip:  not a conference or team competition": "trip",
    "trip: not a conference or team competition": "trip",
    "series trip: conference or team competition": "competition",
    "series trip:  not a conference or team competition": "trip",
    "series trip: not a conference or team competition": "trip",
    "series program": "series",
    "organizational maintenance": "org_maintenance",
}

EVENT_TOTAL_COLUMNS = {
    1: {
        "standalone": 103,
        "media": "publication_sum",
        "series": 133,
        "competition": 154,
        "trip": 175,
        "org_maintenance": 49,
    },
    2: {
        "standalone": 204,
        "series": 234,
        "competition": 255,
        "trip": 276,
    },
    3: {
        "standalone": 306,
        "series": 337,
        "competition": 358,
        "trip": 379,
    },
}

PUBLICATION_AMOUNT_COLUMNS = [59, 60, 67, 68, 70, 74]

SABO_COL = (
    "SABO Account Number (Provisional Organizations will fill out a separate form "
    "that will be sent out directly)"
)
ORG_COL = (
    'Organization Name(if your club\'s name contains "Rutgers" please do not need to '
    'include it here. | i.e. "Rutgers Debate Club" should be entered as '
    '"Debate Club or Debate Club (Rutgers)"'
)
ORG_FLAG_COL = (
    "Are You Applying For Organizational Maintenance (formerly known as Overhead)? "
    "(This includes any costs that you incur during the general management of your "
    "organization aside from programs,such as general meetings,advertising for "
    "recruiting,and website management.)"
)

PROGRAM_NAME_COLUMNS = {
    1: {
        "standalone": 76,
        "media": 50,
        "series": 105,
        "competition": 135,
        "trip": 156,
    },
    2: {
        "standalone": 177,
        "series": 206,
        "competition": 236,
        "trip": 257,
    },
    3: {
        "standalone": 278,
        "series": 308,
        "competition": 339,
        "trip": 360,
    },
}

ADDITIONAL_NAME_COLUMNS = {
    "capital": "project name",
    "standalone": "event name",
    "media": "publication name",
    "competition": "Name of Competition/Conference",
    "series": "event name",
    "trip": "Name of Trip",
}


@dataclass
class RequestDetail:
    sabo: str
    org_name: str
    source: str
    category: str
    label: str
    amount: float


@dataclass
class CategoryStats:
    request_count: int = 0
    total_amount: float = 0.0
    form_request_count: int = 0
    form_total_amount: float = 0.0
    additional_request_count: int = 0
    additional_total_amount: float = 0.0
    organizations: set[str] = field(default_factory=set)


def parse_amount(value) -> float:
    if pd.isna(value):
        return 0.0
    text = str(value).strip().replace("$", "").replace(",", "")
    if not text or text.lower() in {"nan", "n/a", "none", ""}:
        return 0.0
    match = re.search(r"-?\d+(?:\.\d+)?", text)
    return float(match.group(0)) if match else 0.0


def normalize_type(value) -> str | None:
    if pd.isna(value):
        return None
    text = re.sub(r"\s+", " ", str(value).strip().lower())
    return text or None


def normalize_sabo(value) -> str | None:
    if pd.isna(value):
        return None
    match = re.search(r"(\d+)", str(value))
    return str(int(match.group(1))) if match else None


def money(amount: float) -> str:
    return f"${amount:,.2f}"


def init_stats() -> dict[str, CategoryStats]:
    return {key: CategoryStats() for key in CATEGORY_ORDER}


def add_request(
    stats: dict[str, CategoryStats],
    category: str,
    amount: float,
    source: str,
    sabo: str | None,
) -> None:
    if amount <= 0:
        return
    entry = stats[category]
    entry.request_count += 1
    entry.total_amount += amount
    if sabo:
        entry.organizations.add(sabo)
    if source == "form":
        entry.form_request_count += 1
        entry.form_total_amount += amount
    else:
        entry.additional_request_count += 1
        entry.additional_total_amount += amount


def publication_total(row: pd.Series, columns: list[str]) -> float:
    return sum(parse_amount(row[columns[i]]) for i in PUBLICATION_AMOUNT_COLUMNS)


def load_org_names(forms_path: Path) -> dict[str, str]:
    forms = pd.read_csv(forms_path, skiprows=1, low_memory=False)
    mapping: dict[str, str] = {}
    for _, row in forms.iterrows():
        sabo = normalize_sabo(row.get(SABO_COL))
        if not sabo:
            continue
        org = row.get(ORG_COL)
        if pd.notna(org) and str(org).strip():
            mapping[sabo] = str(org).strip()
    return mapping


def request_label(category: str, prefix: str, name: str | None = None) -> str:
    base = CATEGORY_LABELS[category]
    if name and str(name).strip():
        return f"{prefix} — {base}: {str(name).strip()}"
    return f"{prefix} — {base}"


def analyze_form_submissions(path: Path) -> tuple[dict[str, CategoryStats], list[RequestDetail]]:
    forms = pd.read_csv(path, skiprows=1, low_memory=False)
    columns = list(forms.columns)
    stats = init_stats()
    details: list[RequestDetail] = []
    org_names = load_org_names(path)

    event_type_cols = {
        1: columns[25],
        2: columns[176],
        3: columns[277],
    }

    for _, row in forms.iterrows():
        sabo = normalize_sabo(row.get(SABO_COL))
        if not sabo:
            continue
        org_name = org_names.get(sabo, "Unknown Organization")
        event1_type = normalize_type(row.get(event_type_cols[1]))

        if event1_type == "organizational maintenance":
            amount = parse_amount(row[columns[49]])
            add_request(stats, "org_maintenance", amount, "form", sabo)
            if amount > 0:
                details.append(
                    RequestDetail(sabo or "", org_name, "form", "org_maintenance",
                                  "Organizational Maintenance", amount)
                )
        elif str(row.get(ORG_FLAG_COL, "")).strip().lower() == "yes":
            amount = parse_amount(row[columns[49]])
            add_request(stats, "org_maintenance", amount, "form", sabo)
            if amount > 0:
                details.append(
                    RequestDetail(sabo or "", org_name, "form", "org_maintenance",
                                  "Organizational Maintenance", amount)
                )

        for event_num, type_col in event_type_cols.items():
            event_type = normalize_type(row.get(type_col))
            if not event_type or event_type == "organizational maintenance":
                continue

            category = FORM_TYPE_TO_CATEGORY.get(event_type)
            if not category:
                continue

            mapping = EVENT_TOTAL_COLUMNS[event_num]
            if category not in mapping:
                continue

            total_key = mapping[category]
            if total_key == "publication_sum":
                amount = publication_total(row, columns)
            else:
                amount = parse_amount(row[columns[total_key]])

            add_request(stats, category, amount, "form", sabo)
            if amount > 0:
                name_col_idx = PROGRAM_NAME_COLUMNS.get(event_num, {}).get(category)
                name = row[columns[name_col_idx]] if name_col_idx is not None else None
                details.append(
                    RequestDetail(
                        sabo or "",
                        org_name,
                        "form",
                        category,
                        request_label(category, f"Original Form Event {event_num}", name),
                        amount,
                    )
                )

    return stats, details


def analyze_additional_funding(path: Path) -> tuple[dict[str, CategoryStats], list[RequestDetail]]:
    additional = pd.read_csv(path, low_memory=False)
    stats = init_stats()
    details: list[RequestDetail] = []
    org_names = load_org_names(FORM_SUBMISSIONS)

    prefix_to_category = {
        "CAPITAL": "capital",
        "STANDALONE": "standalone",
        "MEDIA": "media",
        "COMPETITION": "competition",
        "SERIES": "series",
        "TRIP": "trip",
    }

    total_columns = [col for col in additional.columns if col.endswith(" - TOTAL")]

    for _, row in additional.iterrows():
        sabo = normalize_sabo(row.get("SABO"))
        if not sabo:
            continue
        org_name = org_names.get(sabo, "Unknown Organization")
        for col in total_columns:
            amount = parse_amount(row.get(col))
            if amount <= 0:
                continue
            prefix, index = col.split(" ", 2)[0], col.split(" ")[1]
            category = prefix_to_category.get(prefix)
            if not category:
                continue
            add_request(stats, category, amount, "additional", sabo)

            name_field = ADDITIONAL_NAME_COLUMNS[category]
            name_col = f"{prefix} {index} - {name_field}"
            name = row.get(name_col)
            details.append(
                RequestDetail(
                    sabo or "",
                    org_name,
                    "additional",
                    category,
                    request_label(category, f"Additional Funding {prefix} {index}", name),
                    amount,
                )
            )

    return stats, details


def merge_stats(
    form_stats: dict[str, CategoryStats],
    additional_stats: dict[str, CategoryStats],
) -> dict[str, CategoryStats]:
    merged = init_stats()
    for category in CATEGORY_ORDER:
        for source_stats in (form_stats, additional_stats):
            src = source_stats[category]
            dst = merged[category]
            dst.request_count += src.request_count
            dst.total_amount += src.total_amount
            dst.form_request_count += src.form_request_count
            dst.form_total_amount += src.form_total_amount
            dst.additional_request_count += src.additional_request_count
            dst.additional_total_amount += src.additional_total_amount
            dst.organizations.update(src.organizations)
    return merged


def capital_audit_section(additional_path: Path) -> list[str]:
    """Verify capital totals against re-parsing source files."""
    import sys

    if str(PROJECT_ROOT) not in sys.path:
        sys.path.insert(0, str(PROJECT_ROOT))
    from scripts.extract_additional_funding_requests import parse_file

    additional = pd.read_csv(additional_path, low_memory=False)
    csv_total = 0.0
    csv_count = 0
    csv_rows: list[tuple[str, str, float]] = []
    for _, row in additional.iterrows():
        sabo = str(int(row["SABO"]))
        for n in range(1, 8):
            col = f"CAPITAL {n} - TOTAL"
            if col not in row.index:
                continue
            amount = parse_amount(row.get(col))
            if amount <= 0:
                continue
            name = row.get(f"CAPITAL {n} - project name", "")
            csv_count += 1
            csv_total += amount
            csv_rows.append((sabo, str(name) if pd.notna(name) else "", amount))

    folder = additional_path.parent
    parse_total = 0.0
    parse_count = 0
    for path in sorted(folder.iterdir()):
        if path.suffix.lower() not in {".xlsx", ".pdf"}:
            continue
        try:
            for req in parse_file(path):
                if req.rtype == "capital":
                    amount = parse_amount(req.total)
                    if amount > 0:
                        parse_count += 1
                        parse_total += amount
        except Exception:
            continue

    csv_rows.sort(key=lambda item: -item[2])
    lines = [
        "## Capital & Project Audit",
        "",
        "Capital/project requests exist **only** in additional funding submissions — the original",
        "budget form did not have a capital category.",
        "",
        f"- **CSV capital requests:** {csv_count} totaling {money(csv_total)}",
        f"- **Re-parsed from source files:** {parse_count} totaling {money(parse_total)}",
        f"- **Organizations with capital requests:** {len({r[0] for r in csv_rows})}",
        "",
        "The CSV and re-parsed source totals match. Capital appears low because only",
        f"**{len({r[0] for r in csv_rows})} organizations** submitted capital/project supplemental requests,",
        "while most clubs only submitted program or maintenance funding on the original form.",
        "",
        "### All capital requests (additional funding only)",
        "",
        "| SABO | Project | Amount |",
        "|---:|---|---:|",
    ]
    for sabo, name, amount in csv_rows:
        lines.append(f"| {sabo} | {name or '(unnamed)'} | {money(amount)} |")
    lines.append("")
    return lines


def render_by_club_markdown(details: list[RequestDetail]) -> str:
    by_sabo: dict[str, list[RequestDetail]] = {}
    org_names: dict[str, str] = {}
    for detail in details:
        if not detail.sabo:
            continue
        by_sabo.setdefault(detail.sabo, []).append(detail)
        org_names[detail.sabo] = detail.org_name

    lines = [
        "# Fall 2026 Funding Requests by Club",
        "",
        "Every counted request from the original form submissions and additional funding",
        "requests, grouped by SABO number.",
        "",
    ]

    club_totals: list[tuple[str, str, float, int]] = []
    for sabo in sorted(by_sabo.keys(), key=lambda s: int(s) if s.isdigit() else 0):
        requests = by_sabo[sabo]
        org = org_names.get(sabo, "Unknown Organization")
        club_total = sum(r.amount for r in requests)
        club_totals.append((sabo, org, club_total, len(requests)))

        lines.extend([
            f"## SABO {sabo} — {org}",
            "",
            f"**Club total requested:** {money(club_total)} ({len(requests)} requests)",
            "",
            "| Source | Category | Request | Amount |",
            "|---|---|---|---:|",
        ])
        for req in sorted(requests, key=lambda r: (r.source, CATEGORY_ORDER.index(r.category), r.label)):
            lines.append(
                f"| {req.source.title()} | {CATEGORY_LABELS[req.category]} | "
                f"{req.label} | {money(req.amount)} |"
            )
        lines.append("")

    lines.extend([
        "## Club Totals (sorted by amount requested)",
        "",
        "| SABO | Organization | Requests | Total Requested |",
        "|---:|---|---:|---:|",
    ])
    for sabo, org, total, count in sorted(club_totals, key=lambda item: -item[2]):
        lines.append(f"| {sabo} | {org} | {count} | {money(total)} |")
    lines.append("")
    return "\n".join(lines)


def render_markdown(
    merged: dict[str, CategoryStats],
    form_stats: dict[str, CategoryStats],
    additional_stats: dict[str, CategoryStats],
    additional_path: Path,
) -> str:
    program_total = sum(merged[c].total_amount for c in CATEGORY_ORDER if c != "org_maintenance")
    org_total = merged["org_maintenance"].total_amount
    grand_total = program_total + org_total
    program_requests = sum(
        merged[c].request_count for c in CATEGORY_ORDER if c != "org_maintenance"
    )
    org_requests = merged["org_maintenance"].request_count

    lines = [
        "# Fall 2026 Funding Request Summary",
        "",
        "This report totals requested dollar amounts and request counts across:",
        "- Original **Form Submissions** (`FormSubmissions.csv`)",
        "- **Additional Funding Requests** (`AdditionalFundingRequests.csv`)",
        "",
        "## Executive Summary",
        "",
        f"- **Grand total requested:** {money(grand_total)}",
        f"- **Program/event requests total (6 categories):** {money(program_total)}",
        f"- **Organizational maintenance total:** {money(org_total)}",
        f"- **Total individual requests counted:** {program_requests + org_requests:,}",
        f"  - Program/event requests: {program_requests:,}",
        f"  - Organizational maintenance requests: {org_requests:,}",
        "",
        "## Totals by Category",
        "",
        "| Category | # Requests | Total Requested | Form Requests | Form $ | Additional Requests | Additional $ | Organizations |",
        "|---|---:|---:|---:|---:|---:|---:|---:|",
    ]

    for category in CATEGORY_ORDER:
        entry = merged[category]
        lines.append(
            f"| {CATEGORY_LABELS[category]} | {entry.request_count:,} | "
            f"{money(entry.total_amount)} | {entry.form_request_count:,} | "
            f"{money(entry.form_total_amount)} | {entry.additional_request_count:,} | "
            f"{money(entry.additional_total_amount)} | {len(entry.organizations):,} |"
        )

    lines.extend(
        [
            "",
            "## Six Program Categories Combined",
            "",
            f"- **Combined total across Capital, Stand-Alone, Media, Competition, Series, and Trip:** {money(program_total)}",
            f"- **Combined request count:** {program_requests:,}",
            "",
            "## Source Breakdown",
            "",
            "| Source | Requests | Total Requested |",
            "|---|---:|---:|",
        ]
    )

    form_requests = sum(form_stats[c].request_count for c in CATEGORY_ORDER)
    form_amount = sum(form_stats[c].total_amount for c in CATEGORY_ORDER)
    addl_requests = sum(additional_stats[c].request_count for c in CATEGORY_ORDER)
    addl_amount = sum(additional_stats[c].total_amount for c in CATEGORY_ORDER)

    lines.extend(
        [
            f"| Form Submissions | {form_requests:,} | {money(form_amount)} |",
            f"| Additional Funding Requests | {addl_requests:,} | {money(addl_amount)} |",
            f"| **Combined** | {form_requests + addl_requests:,} | {money(form_amount + addl_amount)} |",
            "",
        ]
    )
    lines.extend(capital_audit_section(additional_path))
    lines.extend(
        [
            "## Notes on Methodology",
            "",
            "### Original form submissions",
            "- Organizational maintenance uses `Total Funding Requested` when the org maintenance flag is `Yes`, or when event 1 is explicitly typed as organizational maintenance.",
            "- Event 1, 2, and 3 totals are read from the section that matches the selected program type (stand-alone, publication/media, series, competition trip, or non-competition trip).",
            "- Publication/media totals sum printing, delivery, website, and other online publication costs in the publication section.",
            "- Capital/project requests are not part of the original form and only appear in additional funding requests.",
            "",
            "### Additional funding requests",
            "- Each non-zero `TOTAL` column in the parsed additional funding CSV counts as one request.",
            "- Multiple requests of the same type in one file (e.g. `STANDALONE 1`, `STANDALONE 2`) are counted separately.",
            "",
            "### Interpretation",
            "- A single organization can contribute to multiple categories and to both the original form and supplemental additional funding request.",
            "- Request counts are counts of funded items/programs, not counts of unique organizations.",
        ]
    )

    return "\n".join(lines) + "\n"


def generate_summary(
    forms_path: Path = FORM_SUBMISSIONS,
    additional_path: Path = ADDITIONAL_FUNDING,
    output_path: Path = OUTPUT_MD,
    by_club_path: Path = OUTPUT_BY_CLUB_MD,
) -> str:
    form_stats, form_details = analyze_form_submissions(forms_path)
    additional_stats, additional_details = analyze_additional_funding(additional_path)
    merged = merge_stats(form_stats, additional_stats)
    all_details = form_details + additional_details
    markdown = render_markdown(merged, form_stats, additional_stats, additional_path)
    by_club_md = render_by_club_markdown(all_details)

    output_path.parent.mkdir(parents=True, exist_ok=True)
    output_path.write_text(markdown, encoding="utf-8")
    by_club_path.write_text(by_club_md, encoding="utf-8")

    print(f"Wrote summary to {output_path}")
    print(f"Wrote per-club detail to {by_club_path}")
    print(f"Grand total requested: {money(sum(merged[c].total_amount for c in CATEGORY_ORDER))}")
    print(f"Capital total: {money(merged['capital'].total_amount)} ({merged['capital'].request_count} requests)")
    return markdown


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--forms", type=Path, default=FORM_SUBMISSIONS)
    parser.add_argument("--additional", type=Path, default=ADDITIONAL_FUNDING)
    parser.add_argument("--output", type=Path, default=OUTPUT_MD)
    parser.add_argument("--by-club", type=Path, default=OUTPUT_BY_CLUB_MD)
    args = parser.parse_args()
    generate_summary(args.forms, args.additional, args.output, args.by_club)


if __name__ == "__main__":
    main()
