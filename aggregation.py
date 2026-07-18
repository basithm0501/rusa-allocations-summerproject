"""Aggregate standardized club requests for supplemental variable derivation."""

from __future__ import annotations

import json
import re
from collections import defaultdict
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any

LOCAL_LOCATION_KEYWORDS = (
    "new jersey",
    "new brunswick",
    "piscataway",
    "newark",
    "camden",
    "princeton",
    "jersey city",
    "hoboken",
    "new york",
    "nyc",
    "brooklyn",
    "manhattan",
    "queens",
    "bronx",
    "philadelphia",
    "pennsylvania",
    "connecticut",
    "tri-state",
    "tristate",
    "rockaway",
    "rutgers",
    "busch",
    "livingston",
    "college ave",
    "cook",
    "douglass",
)

COMPETITION_KEYWORDS = (
    "competition",
    "compete",
    "tournament",
    "championship",
    "olympiad",
    "hackathon",
    "case competition",
    "model un",
    "mun",
    "debate",
    "moot court",
    "bowl",
    "regatta",
    "match",
)

LINE_ITEM_ALIASES = {
    "room rental & equipment": "room_rental_and_equipment",
    "room rental and equipment": "room_rental_and_equipment",
    "food & beverage": "food",
    "food for general meetings": "food_for_general_meetings",
    "promotional giveaways": "promotional_giveaways",
    "software(for university-owned computers or accounts belonging to your organization)/website costs(hosting/domain fees)": "software_website",
    "supplies/decor/duplications": "supplies_decor_duplications",
    "supplies/decor/duplications(this category now includes costumes/props related to the event)": "supplies_decor_duplications",
    "contracts and rights": "contracts_and_rights",
    "contracts and rights (formally known as entertainment/honorarium)": "contracts_and_rights",
    "transportation **per trip if series": "transportation",
    "transportation (including vehicle rental,bus/train charges,gas,tolls,etc.)": "transportation",
    "transportation/parking/tolls": "transportation_parking_tolls",
    "parking **per trip if series": "parking",
    "registration fees": "registration_fees",
    "registration fees(any conference/competition entrance fees)": "registration_fees",
    "admission/registration fees": "admission_registration_fees",
    "total printing costs requested for publication: (cost per issue x number of issues) (please indicate: black/white,color,or both)": "newspaper_printing",
    "total printing costs requested for publication(cost per issue x number of issues):": "magazine_journal_printing",
    "total delivery cost(delivery cost per issue x number of issues):": "newspaper_delivery",
    "total delivery cost (delivery cost per issue x number of issues):": "magazine_journal_delivery",
    "publication website fees(hosting/domain fees)": "website_fees",
    "other costs for online publication": "other_online_publication",
}


@dataclass
class LineItemAggregate:
    total_requested: float = 0.0
    org_count: int = 0
    orgs: set[str] = field(default_factory=set)


@dataclass
class SubCategoryAggregate:
  total_requested: float = 0.0
  headcount: float = 0.0
  orgs: set[str] = field(default_factory=set)
  line_items: dict[str, LineItemAggregate] = field(default_factory=lambda: defaultdict(LineItemAggregate))


@dataclass
class AggregatedSubmissions:
    om: SubCategoryAggregate = field(default_factory=SubCategoryAggregate)
    standalone_event: SubCategoryAggregate = field(default_factory=SubCategoryAggregate)
    series_event: SubCategoryAggregate = field(default_factory=SubCategoryAggregate)
    capital: SubCategoryAggregate = field(default_factory=SubCategoryAggregate)
    publications: SubCategoryAggregate = field(default_factory=SubCategoryAggregate)
    travel: dict[str, SubCategoryAggregate] = field(
        default_factory=lambda: defaultdict(SubCategoryAggregate)
    )
    publication_printing_units: float = 0.0
    publication_delivery_units: float = 0.0
    publication_printing_requested: float = 0.0
    publication_delivery_requested: float = 0.0
    publication_other_requested: float = 0.0
    publication_other_orgs: set[str] = field(default_factory=set)

    def event_programming_total_requested(self) -> float:
        return self.standalone_event.total_requested + self.series_event.total_requested

    def travel_total_requested(self) -> float:
        return sum(aggregate.total_requested for aggregate in self.travel.values())

    def program_requested_totals(self) -> dict[str, float]:
        return {
            "event_programming": self.event_programming_total_requested(),
            "travel": self.travel_total_requested(),
            "capital": self.capital.total_requested,
            "publications": self.publications.total_requested,
        }


def normalize_line_item(category: str) -> str:
    key = re.sub(r"\s+", " ", str(category).strip().lower())
    key = key.replace("*", "")
    return LINE_ITEM_ALIASES.get(key, key.replace(" ", "_"))


def parse_number(value: Any, default: float = 0.0) -> float:
    if value is None:
        return default
    text = str(value).strip().replace(",", "")
    if not text:
        return default
    match = re.search(r"-?\d+(?:\.\d+)?", text)
    return float(match.group(0)) if match else default


def parse_installments(value: Any) -> int:
    if value is None:
        return 1
    text = str(value).strip().lower()
    if not text or text in {"no", "n/a", "none"}:
        return 1
    match = re.search(r"\d+", text)
    return max(int(match.group(0)), 1) if match else 1


def is_local_location(location: Any) -> bool:
    if location is None:
        return True
    text = str(location).strip().lower()
    if not text:
        return True
    if any(keyword in text for keyword in LOCAL_LOCATION_KEYWORDS):
        return True
    if re.search(r"\b(nj|ny|pa|ct)\b", text):
        return True
    return False


def is_competition_request(request: dict[str, Any]) -> bool:
    details = request.get("details", {})
    for key, value in details.items():
        if "competition" in str(key).lower() and str(value).strip().lower() in {"yes", "true", "competition"}:
            return True
    text = " ".join(
        str(part)
        for part in (
            request.get("name"),
            details.get("description"),
            details.get("Goal/Description of Competition/Conference"),
            details.get("Description of Competition/Conference"),
        )
        if part
    ).lower()
    return any(keyword in text for keyword in COMPETITION_KEYWORDS)


def travel_subcategory_key(request: dict[str, Any]) -> str | None:
    request_type = request.get("request_type")
    if request_type not in {"competition/conference", "trip"}:
        return None

    details = request.get("details", {})
    location = details.get("location") or details.get("Location") or details.get("Location(s)") or details.get("Location(s):")
    scope = "local" if is_local_location(location) else "natl"
    installments = parse_installments(details.get("installments"))
    series = installments > 1

    if request_type == "trip":
        return f"{scope}_trip"

    competition = is_competition_request(request)
    shape = "series" if series else "standalone"
    kind = "comp" if competition else "conf"
    return f"{scope}_{shape}_{kind}"


def request_headcount(request: dict[str, Any], default: float = 1.0) -> float:
    details = request.get("details", {})
    attendance_keys = (
        "attendance",
        "Expected Attendance",
        "Expected Attendance per Trip",
        "active member count",
    )
    attendance = 0.0
    for key in attendance_keys:
        if key in details:
            attendance = max(attendance, parse_number(details[key], 0.0))
    if attendance <= 0:
        attendance = default
    installments = parse_installments(details.get("installments"))
    if request.get("request_type") in {"series event", "competition/conference", "trip"}:
        return attendance * installments if installments > 1 else attendance
    return attendance


def om_headcount(request: dict[str, Any]) -> float:
    details = request.get("details", {})
    meetings = parse_number(details.get("estimated_meetings"), 0.0)
    attendance = parse_number(details.get("estimated_meeting_attendance"), 0.0)
    if meetings > 0 and attendance > 0:
        return meetings * attendance
    if attendance > 0:
        return attendance
    if meetings > 0:
        return meetings
    return 1.0


def publication_units(details: dict[str, Any]) -> tuple[float, float, float, float]:
    newspaper_issues = parse_number(details.get("newspaper_number_of_issues"))
    newspaper_copies = parse_number(details.get("newspaper_copies_per_issue"))
    newspaper_pages = parse_number(details.get("newspaper_pages_per_issue"))
    magazine_issues = parse_number(details.get("magazine_journal_number_of_issues"))
    magazine_copies = parse_number(details.get("magazine_journal_copies_per_issue"))
    magazine_pages = parse_number(details.get("magazine_journal_pages_per_issue"))

    issues = newspaper_issues or magazine_issues
    copies = newspaper_copies or magazine_copies
    pages = newspaper_pages or magazine_pages
    printing_units = issues * copies * pages
    delivery_units = issues * copies
    return printing_units, delivery_units, issues, copies


def add_line_item(
    aggregate: SubCategoryAggregate,
    sabo: str,
    category: str,
    amount: float,
    headcount: float,
    include_in_total: bool = True,
) -> None:
    if amount <= 0:
        return
    aggregate.orgs.add(sabo)
    if include_in_total:
        aggregate.total_requested += amount
        aggregate.headcount += headcount
    item = aggregate.line_items[category]
    item.total_requested += amount
    if sabo not in item.orgs:
        item.orgs.add(sabo)
        item.org_count += 1


def aggregate_club_requests(clubs: list[dict[str, Any]]) -> AggregatedSubmissions:
    result = AggregatedSubmissions()
    seen_additional: set[tuple[str, str]] = set()

    for club in clubs:
        sabo = str(club["organization"]["sabo"])
        for request in club.get("requests", []):
            source = request.get("source", {})
            if source.get("kind") == "additional funding":
                slot = str(source.get("request_slot", ""))
                dedupe_key = (sabo, slot)
                if dedupe_key in seen_additional:
                    continue
                seen_additional.add(dedupe_key)

            request_type = request.get("request_type")
            line_items = request.get("line_items", [])
            details = request.get("details", {})
            total_requested = float(request.get("total_requested") or 0.0)

            if request_type == "OM":
                aggregate = result.om
                headcount = om_headcount(request)
                aggregate.total_requested += total_requested
                aggregate.headcount += headcount
                aggregate.orgs.add(sabo)
                for item in line_items:
                    add_line_item(
                        aggregate,
                        sabo,
                        normalize_line_item(item["category"]),
                        float(item.get("amount") or 0.0),
                        headcount,
                        include_in_total=False,
                    )
                continue

            if request_type == "standalone event":
                aggregate = result.standalone_event
                headcount = request_headcount(request)
                aggregate.total_requested += total_requested
                aggregate.headcount += headcount
                aggregate.orgs.add(sabo)
                for item in line_items:
                    add_line_item(
                        aggregate,
                        sabo,
                        normalize_line_item(item["category"]),
                        float(item.get("amount") or 0.0),
                        headcount,
                        include_in_total=False,
                    )
                continue

            if request_type == "series event":
                aggregate = result.series_event
                headcount = request_headcount(request)
                aggregate.total_requested += total_requested
                aggregate.headcount += headcount
                aggregate.orgs.add(sabo)
                for item in line_items:
                    add_line_item(
                        aggregate,
                        sabo,
                        normalize_line_item(item["category"]),
                        float(item.get("amount") or 0.0),
                        headcount,
                        include_in_total=False,
                    )
                continue

            if request_type == "capital":
                aggregate = result.capital
                headcount = request_headcount(request)
                aggregate.total_requested += total_requested
                aggregate.headcount += headcount
                aggregate.orgs.add(sabo)
                for item in line_items:
                    add_line_item(
                        aggregate,
                        sabo,
                        normalize_line_item(item["category"]),
                        float(item.get("amount") or 0.0),
                        headcount,
                        include_in_total=False,
                    )
                continue

            if request_type == "publication":
                aggregate = result.publications
                aggregate.total_requested += total_requested
                aggregate.orgs.add(sabo)
                printing_units, delivery_units, _, _ = publication_units(details)
                result.publication_printing_units += printing_units
                result.publication_delivery_units += delivery_units

                for item in line_items:
                    category = normalize_line_item(item["category"])
                    amount = float(item.get("amount") or 0.0)
                    if amount <= 0:
                        continue
                    if category in {"newspaper_printing", "magazine_journal_printing"}:
                        result.publication_printing_requested += amount
                    elif category in {"newspaper_delivery", "magazine_journal_delivery"}:
                        result.publication_delivery_requested += amount
                    else:
                        result.publication_other_requested += amount
                        result.publication_other_orgs.add(sabo)
                    add_line_item(
                        aggregate,
                        sabo,
                        category,
                        amount,
                        1.0,
                        include_in_total=False,
                    )
                continue

            travel_key = travel_subcategory_key(request)
            if travel_key:
                aggregate = result.travel[travel_key]
                headcount = request_headcount(request)
                aggregate.total_requested += total_requested
                aggregate.headcount += headcount
                aggregate.orgs.add(sabo)
                for item in line_items:
                    add_line_item(
                        aggregate,
                        sabo,
                        normalize_line_item(item["category"]),
                        float(item.get("amount") or 0.0),
                        headcount,
                        include_in_total=False,
                    )

    return result


def load_club_json_dir(json_dir: Path) -> list[dict[str, Any]]:
    clubs = []
    for path in sorted(json_dir.rglob("*.json")):
        clubs.append(json.loads(path.read_text(encoding="utf-8")))
    return clubs


def aggregate_from_json_dir(json_dir: Path) -> AggregatedSubmissions:
    return aggregate_club_requests(load_club_json_dir(json_dir))


def club_requests_from_dataframe(df: pd.DataFrame) -> list[dict[str, Any]]:
    """Build standardized club request dicts from the joined submissions CSV."""
    from scripts.create_club_request_json import (
        FIRST_DATA_ROW,
        SABO_COLUMN_INDEX,
        extract_additional_requests,
        extract_form_requests,
        load_or_build_rusa_category_lookup,
        normalize_sabo,
        organization_from_row,
    )

    rusa_categories = load_or_build_rusa_category_lookup(df)
    clubs: dict[str, dict[str, Any]] = {}
    seen_additional: set[tuple[str, str]] = set()

    for offset, (_, row) in enumerate(df.iterrows()):
        sabo = normalize_sabo(row.iloc[SABO_COLUMN_INDEX])
        if not sabo:
            continue
        csv_row = FIRST_DATA_ROW + offset
        club = clubs.setdefault(sabo, {
            "schema_version": "1.0",
            "organization": organization_from_row(row, sabo, rusa_categories),
            "source_rows": [],
            "requests": [],
        })
        org = club["organization"]
        for key, value in organization_from_row(row, sabo, rusa_categories).items():
            if org.get(key) in (None, "") and value not in (None, ""):
                org[key] = value
        club["source_rows"].append(csv_row)
        club["requests"].extend(extract_form_requests(row, csv_row))
        club["requests"].extend(
            extract_additional_requests(row, csv_row, seen_additional, sabo)
        )

    return list(clubs.values())


def aggregate_from_dataframe(df: pd.DataFrame) -> AggregatedSubmissions:
    return aggregate_club_requests(club_requests_from_dataframe(df))
