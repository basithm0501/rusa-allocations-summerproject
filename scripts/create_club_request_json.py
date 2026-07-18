#!/usr/bin/env python3
"""Create one standardized funding-request JSON file per selected club.

Row numbers are spreadsheet-style record numbers. In the joined CSV, row 3 is
the header and club submissions begin on row 4.
"""

from __future__ import annotations

import argparse
import json
import math
import re
from collections import defaultdict
from pathlib import Path
from typing import Any

import pandas as pd

PROJECT_ROOT = Path(__file__).resolve().parents[1]
DEFAULT_INPUT = PROJECT_ROOT / "input_data" / "FormSubmissionsWithAdditionalFunding.csv"
DEFAULT_OUTPUT = PROJECT_ROOT / "output" / "json"
DEFAULT_RUSA_CATEGORY_LOOKUP = PROJECT_ROOT / "input_data" / "rusa_category_by_sabo.json"
DEFAULT_RUSA_CATEGORY_SOURCE = (
    PROJECT_ROOT.parent / "bw 26"
)

SABO_COLUMN_INDEX = 14
ORG_COLUMN_INDEX = 13
MISSION_COLUMN_INDEX = 15
CONTACT_NAME_COLUMN_INDEX = 16
CONTACT_POSITION_COLUMN_INDEX = 17
CONTACT_EMAIL_COLUMN_INDEX = 18
GOVERNING_COUNCIL_COLUMN_INDEX = 382
SUBMISSION_ID_INDEX = 0
FIRST_DATA_ROW = 4

GOVERNING_COUNCIL_FOLDERS = {
    "engineering governing council": "egc",
    "rutgers business governing association": "rbga",
    "sebs governing council": "sebs",
    "pharmacy governing council": "pharmacy",
    "mason gross student government association": "mgsga",
    "none, you have historically been rusa-funded": "rusa",
}

RUSA_CATEGORIES = {
    "academic",
    "action",
    "arts",
    "community",
    "cultural",
    "faith",
    "geek",
    "leisure",
    "media",
    "social",
}

# Spring 2026 category workbooks -> Get Involved-style RUSA.* folders.
RUSA_CATEGORY_SOURCE_FILES = {
    "ACADEMIC_S26.xlsx": "academic",
    "SOCIAL_ACTION_S26.xlsx": "action",
    "PERFORMING_ARTS_S26.xlsx": "arts",
    "COMMUNITY_SERVICE_S26.xlsx": "community",
    "CULTURAL_S26.xlsx": "cultural",
    "FAITH_S26.xlsx": "faith",
    "GEEK_S26.xlsx": "geek",
    "LEISURE_S26.xlsx": "leisure",
    "MEDIA_S26.xlsx": "media",
    "PHILANTHROPIC_S26.xlsx": "social",
    "PRE_PROFESSIONAL_S26.xlsx": "academic",
}

REQUEST_TYPE_ORDER = {
    "OM": 0,
    "capital": 1,
    "standalone event": 2,
    "series event": 3,
    "trip": 4,
    "competition/conference": 5,
    "publication": 6,
}

FORM_TYPE_MAP = {
    "organizational maintenance": "OM",
    "stand alone program": "standalone event",
    "series program": "series event",
    "trip: not a conference or team competition": "trip",
    "series trip: not a conference or team competition": "trip",
    "trip: conference or team competition": "competition/conference",
    "series trip: conference or team competition": "competition/conference",
    "publication": "publication",
}

EVENT_TYPE_COLUMNS = {1: 25, 2: 176, 3: 277}
ORG_MAINTENANCE_FLAG_INDEX = 24

FORM_REQUEST_SPECS: dict[int, dict[str, dict[str, Any]]] = {
    1: {
        "standalone event": {
            "total": 103,
            "details": {
                "name": 76, "description": 77, "dates": 78, "attendance": 79,
                "location": 81, "admission_fee": 82,
            },
            "line_items": [
                ("room_rental_and_equipment", 84, 85),
                ("advertising", 86, 87),
                ("food", 88, 89),
                ("supplies_decor_duplications", 90, 91),
                ("contracts_and_rights", 92, 100),
                ("other", 101, 102),
            ],
        },
        "series event": {
            "total": 133,
            "details": {
                "name": 105, "description": 106, "installments": 107, "dates": 108,
                "attendance": 109, "location": 111, "admission_fee": 112,
            },
            "line_items": [
                ("room_rental_and_equipment", 114, 115),
                ("advertising", 116, 117),
                ("food", 118, 119),
                ("supplies_decor_duplications", 120, 121),
                ("contracts_and_rights", 122, 130),
                ("other", 131, 132),
            ],
        },
        "competition/conference": {
            "total": 154,
            "details": {
                "name": 135, "installments": 136, "location": 137,
                "description": 138, "attendance": 139, "dates": 140,
            },
            "line_items": [
                ("transportation", 142, 143), ("parking", 144, 145),
                ("food", 146, 147), ("lodging", 148, 149),
                ("registration_fees", 150, 151), ("other", 152, 153),
            ],
        },
        "trip": {
            "total": 175,
            "details": {
                "name": 156, "installments": 157, "location": 158,
                "description": 159, "attendance": 160, "dates": 161,
            },
            "line_items": [
                ("transportation_parking_tolls", 163, 164),
                ("advertising", 165, 166),
                ("admission_registration_fees", 167, 168),
                ("food", 169, 170), ("lodging", 171, 172), ("other", 173, 174),
            ],
        },
    },
    2: {
        "standalone event": {
            "total": 204,
            "details": {
                "name": 177, "description": 178, "dates": 179, "attendance": 180,
                "location": 182, "admission_fee": 183,
            },
            "line_items": [
                ("room_rental_and_equipment", 185, 186),
                ("advertising", 187, 188), ("food", 189, 190),
                ("supplies_decor_duplications", 191, 192),
                ("contracts_and_rights", 193, 201), ("other", 202, 203),
            ],
        },
        "series event": {
            "total": 234,
            "details": {
                "name": 206, "description": 207, "installments": 208, "dates": 209,
                "attendance": 210, "location": 212, "admission_fee": 213,
            },
            "line_items": [
                ("room_rental_and_equipment", 215, 216),
                ("advertising", 217, 218), ("food", 219, 220),
                ("supplies_decor_duplications", 221, 222),
                ("contracts_and_rights", 223, 231), ("other", 232, 233),
            ],
        },
        "competition/conference": {
            "total": 255,
            "details": {
                "name": 236, "installments": 237, "location": 238,
                "description": 239, "attendance": 240, "dates": 241,
            },
            "line_items": [
                ("transportation", 243, 244), ("parking", 245, 246),
                ("food", 247, 248), ("lodging", 249, 250),
                ("registration_fees", 251, 252), ("other", 253, 254),
            ],
        },
        "trip": {
            "total": 276,
            "details": {
                "name": 257, "installments": 258, "location": 259,
                "description": 260, "attendance": 261, "dates": 262,
            },
            "line_items": [
                ("advertising", 264, 265),
                ("transportation_parking_tolls", 266, 267),
                ("admission_registration_fees", 268, 269),
                ("food", 270, 271), ("lodging", 272, 273), ("other", 274, 275),
            ],
        },
    },
    3: {
        "standalone event": {
            "total": 306,
            "details": {
                "name": 278, "description": 279, "dates": 280, "attendance": 281,
                "past_attendance": 283, "location": 284, "admission_fee": 285,
            },
            "line_items": [
                ("room_rental_and_equipment", 287, 288),
                ("advertising", 289, 290), ("food", 291, 292),
                ("supplies_decor_duplications", 293, 294),
                ("contracts_and_rights", 295, 303), ("other", 304, 305),
            ],
        },
        "series event": {
            "total": 337,
            "details": {
                "name": 308, "description": 309, "installments": 310, "dates": 311,
                "attendance": 312, "past_attendance": 314, "location": 315,
                "admission_fee": 316,
            },
            "line_items": [
                ("room_rental_and_equipment", 318, 319),
                ("advertising", 320, 321), ("food", 322, 323),
                ("supplies_decor_duplications", 324, 325),
                ("contracts_and_rights", 326, 334), ("other", 335, 336),
            ],
        },
        "competition/conference": {
            "total": 358,
            "details": {
                "name": 339, "installments": 340, "location": 341,
                "description": 342, "attendance": 343, "dates": 344,
            },
            "line_items": [
                ("transportation", 346, 347), ("parking", 348, 349),
                ("food", 350, 351), ("lodging", 352, 353),
                ("registration_fees", 354, 355), ("other", 356, 357),
            ],
        },
        "trip": {
            "total": 379,
            "details": {
                "name": 360, "installments": 361, "location": 362,
                "description": 363, "attendance": 364, "dates": 365,
            },
            "line_items": [
                ("advertising", 367, 368),
                ("transportation_parking_tolls", 369, 370),
                ("admission_registration_fees", 371, 372),
                ("food", 373, 374), ("lodging", 375, 376), ("other", 377, 378),
            ],
        },
    },
}

OM_LINE_ITEMS = [
    ("room_rental_and_equipment", 29, 30), ("office_supplies", 31, 32),
    ("advertising", 33, 34), ("food_for_general_meetings", 35, 36),
    ("promotional_giveaways", 37, 38), ("software_website", 39, 40),
    ("duplications", 41, 42), ("phone_charges", 43, 44),
    ("uniforms", 45, 46), ("other", 47, 48),
]

PUBLICATION_DETAILS = {
    "name": 50,
    "description": 51,
    "publication_type": 52,
    "newspaper_number_of_issues": 54,
    "newspaper_copies_per_issue": 55,
    "newspaper_pages_per_issue": 56,
    "newspaper_cost_per_page": 57,
    "newspaper_cost_per_issue": 58,
    "magazine_journal_number_of_issues": 62,
    "magazine_journal_copies_per_issue": 63,
    "magazine_journal_pages_per_issue": 64,
    "magazine_journal_cost_per_page": 65,
    "magazine_journal_cost_per_issue": 66,
}

PUBLICATION_LINE_ITEMS = [
    ("newspaper_printing", 59, None), ("newspaper_delivery", 60, None),
    ("magazine_journal_printing", 67, None),
    ("magazine_journal_delivery", 68, None),
    ("website_fees", 70, 71), ("third_party_interviews", 72, 73),
    ("other_online_publication", 74, 75),
]

ADDITIONAL_TYPE_MAP = {
    "CAPITAL": "capital",
    "STANDALONE": "standalone event",
    "SERIES": "series event",
    "TRIP": "trip",
    "COMPETITION": "competition/conference",
    "MEDIA": "publication",
}


def clean_value(value: Any) -> Any:
    """Convert pandas/numpy values to JSON-safe native values."""
    if value is None or (not isinstance(value, (list, dict)) and pd.isna(value)):
        return None
    if isinstance(value, float):
        if math.isnan(value):
            return None
        return int(value) if value.is_integer() else value
    if hasattr(value, "item"):
        return clean_value(value.item())
    text = str(value).strip() if not isinstance(value, (int, bool)) else value
    return text if text != "" else None


def parse_amount(value: Any) -> float:
    if value is None or pd.isna(value):
        return 0.0
    text = str(value).strip().replace("$", "").replace(",", "")
    match = re.search(r"-?\d+(?:\.\d+)?", text)
    return round(float(match.group(0)), 2) if match else 0.0


def normalize_sabo(value: Any) -> str | None:
    if value is None or pd.isna(value):
        return None
    match = re.search(r"(\d+)", str(value))
    return str(int(match.group(1))) if match else None


def governing_council_folder(value: Any) -> str:
    """Map a governing-council label to a short output folder name."""
    cleaned = clean_value(value)
    if cleaned is None:
        return "unknown"
    key = re.sub(r"\s+", " ", str(cleaned).strip().lower())
    if key in GOVERNING_COUNCIL_FOLDERS:
        return GOVERNING_COUNCIL_FOLDERS[key]
    slug = re.sub(r"[^a-z0-9]+", "-", key).strip("-")
    return slug or "unknown"


def _name_tokens(value: Any) -> set[str]:
    text = re.sub(r"^organization name:\s*", "", str(value or ""), flags=re.IGNORECASE)
    text = re.sub(
        r"\b(rutgers|university|club|association|organization|society|the|of|and|a|an|"
        r"undergraduate|chapter)\b",
        " ",
        text.lower(),
    )
    return set(re.findall(r"[a-z0-9]+", text))


def _compact_name(value: Any) -> str:
    text = re.sub(r"^organization name:\s*", "", str(value or ""), flags=re.IGNORECASE)
    return "".join(re.findall(r"[a-z0-9]+", text.lower()))


def _load_rusa_category_name_index(source_dir: Path) -> tuple[dict[str, str], dict[frozenset[str], str]]:
    """Build name indexes from Spring category workbooks."""
    try:
        from openpyxl import load_workbook
    except ImportError as exc:
        raise RuntimeError("openpyxl is required to build the RUSA category lookup") from exc

    by_compact: dict[str, str] = {}
    by_tokens: dict[frozenset[str], str] = {}
    if not source_dir.is_dir():
        return by_compact, by_tokens

    for filename, category in RUSA_CATEGORY_SOURCE_FILES.items():
        path = source_dir / filename
        if not path.is_file():
            continue
        workbook = load_workbook(path, read_only=True, data_only=True)
        try:
            for sheet_name in workbook.sheetnames:
                if sheet_name == "Sheet":
                    continue
                candidates = [sheet_name.replace("_", " ")]
                worksheet = workbook[sheet_name]
                first = next(
                    worksheet.iter_rows(min_row=1, max_row=1, max_col=1, values_only=True),
                    (None,),
                )[0]
                if first and "organization name" in str(first).lower():
                    candidates.append(str(first).split(":", 1)[-1].strip())
                for candidate in candidates:
                    compact = _compact_name(candidate)
                    tokens = frozenset(_name_tokens(candidate))
                    if compact:
                        by_compact[compact] = category
                    if tokens:
                        by_tokens[tokens] = category
        finally:
            workbook.close()
    return by_compact, by_tokens


def guess_rusa_category_from_name(org_name: Any) -> str:
    """Best-effort RUSA.* category guess from an organization name."""
    text = str(org_name or "").lower()
    compact = _compact_name(org_name)

    keyword_groups: dict[str, tuple[str, ...]] = {
        "media": (
            "magazine", "newspaper", "journal", "radio", "podcast", "broadcast",
            "media", "press", "anthologist", "her campus", "the medium", "the core",
            "hercampus", "routure",
        ),
        "faith": (
            "christian", "church", "fellowship", "ministry", "hindu", "buddhist",
            "buddhism", "muslim", "islam", "jewish", "hillel", "episcopal",
            "canterbury", "cru", "reformed", "praise", "intervarsity", "chavaya",
            "catholic", "baptist", "gospel", "faith", "mosque", "temple",
        ),
        "action": (
            "amnesty", "climate", "activis", "advocacy", "hunger", "relief fund",
            "human rights", "food hotline", "against hunger", "msf", "palestine",
            "organizing", "justice", "abolition",
        ),
        "arts": (
            "theatre", "theater", "choir", "ensemble", "orchestra", "cabaret",
            "guitar", "dance company", "a cappella", "drama", "performing",
            "ballet", "opera", "symphony",
        ),
        "geek": (
            "gaming", "gamer", "board game", "rubik", "cube", "marvel", "esport",
            "valorant", "furry", "muggle", "tech", "programming", "hack",
            "anime", "manga", "comic", "unplugged", "ostem", "jtech",
        ),
        "leisure": (
            "hockey", "rugby", "surf", "skating", "sports", "rec/", "athletic",
            "soccer", "volleyball", "tennis", "climbing", "outdoors", "ski",
            "chess",
        ),
        "cultural": (
            "persian", "chinese", "nepali", "marathi", "telugu", "egyptian",
            "salvadoran", "albanian", "puertor", "ukrainian", "russian",
            "japanese", "french", "hindi", "urdu", "bhangra", "culture",
            "cultural", "students association", "student association",
            "roots", "alliance", "latino", "latina", "african", "korean",
            "filipino", "vietnamese", "desi", "caribbean", "arab", "turkish",
            "greek", "italian", "polish", "brazilian", "mexican", "indian",
            "pakistani", "bangladeshi", "taiwanese", "thai", "indonesian",
            "costarricenses", "ruegyptian", "union estudiantil", "visual cult",
        ),
        "community": (
            "alternative break", "commuter", "transfer", "senate", "collective",
            "sister2sister", "service", "volunteer", "mentorship", "outreach",
            "community",
        ),
        "academic": (
            "chemistry", "psycholog", "classic", "honors", "academic", "science",
            "mycolog", "radiolog", "math", "physics", "biology", "research",
            "synapse", "moot court", "nu rho", "sigma tau", "book club",
            "pre-health", "prehealth", "pre-med", "premed", "pre-law",
            "healthcare", "medical", "nursing", "pharmacy", "engineering",
            "business", "finance", "actuarial", "linguistics", "anthropolog",
            "history", "english", "philosophy", "cognitive", "data science",
            "diabetes", "future healthcare", "human resources", "shrm",
            "women in business", "psyched", "jmed", "hart", "noru",
        ),
        "social": (
            "qsa", "queer", "lgbt", "lgbtq", "aro and ace", "bipoc lgbt",
            "social club", "social organization", "llego",
        ),
    }

    scores = {category: 0 for category in RUSA_CATEGORIES}
    for category, keywords in keyword_groups.items():
        for keyword in keywords:
            needle = re.sub(r"[^a-z0-9]+", "", keyword)
            if keyword in text or (needle and needle in compact):
                # Longer keywords are more specific.
                scores[category] += max(1, len(needle) // 4)

    best_category = max(scores, key=scores.get)
    if scores[best_category] > 0:
        return best_category

    # Weak fallbacks when nothing matched.
    if any(token in text for token in ("club", "association", "society", "org")):
        return "social"
    return "leisure"


def match_rusa_category(
    org_name: Any,
    by_compact: dict[str, str],
    by_tokens: dict[frozenset[str], str],
) -> str | None:
    """Match an organization name to a RUSA.* category folder."""
    compact = _compact_name(org_name)
    if compact in by_compact:
        return by_compact[compact]
    for key, category in by_compact.items():
        if len(key) >= 6 and (key in compact or compact in key):
            return category

    tokens = _name_tokens(org_name)
    if not tokens:
        return None
    best_score = 0.0
    best_category: str | None = None
    for key, category in by_tokens.items():
        overlap = len(tokens & key)
        if overlap == 0:
            continue
        score = overlap / max(len(tokens | key), 1)
        if score > best_score:
            best_score = score
            best_category = category
    if best_score >= 0.6:
        return best_category
    return None


def build_rusa_category_lookup(
    data: pd.DataFrame,
    source_dir: Path = DEFAULT_RUSA_CATEGORY_SOURCE,
) -> dict[str, str]:
    """Map SABO -> RUSA category using workbooks first, then name guesses."""
    by_compact, by_tokens = _load_rusa_category_name_index(source_dir)
    lookup: dict[str, str] = {}
    for _, row in data.iterrows():
        sabo = normalize_sabo(row.iloc[SABO_COLUMN_INDEX])
        if not sabo or sabo in lookup:
            continue
        council = governing_council_folder(row.iloc[GOVERNING_COUNCIL_COLUMN_INDEX])
        if council != "rusa":
            continue
        category = match_rusa_category(
            row.iloc[ORG_COLUMN_INDEX],
            by_compact,
            by_tokens,
        )
        if category not in RUSA_CATEGORIES:
            category = guess_rusa_category_from_name(row.iloc[ORG_COLUMN_INDEX])
        lookup[sabo] = category
    return lookup


def load_or_build_rusa_category_lookup(
    data: pd.DataFrame,
    lookup_path: Path = DEFAULT_RUSA_CATEGORY_LOOKUP,
    source_dir: Path = DEFAULT_RUSA_CATEGORY_SOURCE,
    rebuild: bool = False,
) -> dict[str, str]:
    if lookup_path.is_file() and not rebuild:
        raw = json.loads(lookup_path.read_text(encoding="utf-8"))
        lookup = {
            str(sabo): category
            for sabo, category in raw.items()
            if category in RUSA_CATEGORIES
        }
        # Fill any RUSA clubs missing from an older lookup with name guesses.
        for _, row in data.iterrows():
            sabo = normalize_sabo(row.iloc[SABO_COLUMN_INDEX])
            if not sabo or sabo in lookup:
                continue
            if governing_council_folder(row.iloc[GOVERNING_COUNCIL_COLUMN_INDEX]) != "rusa":
                continue
            lookup[sabo] = guess_rusa_category_from_name(row.iloc[ORG_COLUMN_INDEX])
        return lookup

    lookup = build_rusa_category_lookup(data, source_dir=source_dir)
    lookup_path.parent.mkdir(parents=True, exist_ok=True)
    lookup_path.write_text(
        json.dumps(dict(sorted(lookup.items(), key=lambda item: int(item[0]))), indent=2)
        + "\n",
        encoding="utf-8",
    )
    return lookup


def organization_from_row(
    row: pd.Series,
    sabo: str,
    rusa_categories: dict[str, str] | None = None,
) -> dict[str, Any]:
    """Build the organization block used by Capsheet and downstream tooling."""
    governing_council = clean_value(row.iloc[GOVERNING_COUNCIL_COLUMN_INDEX])
    council_folder = governing_council_folder(governing_council)
    org: dict[str, Any] = {
        "sabo": sabo,
        "name": clean_value(row.iloc[ORG_COLUMN_INDEX]),
        "governing_council": governing_council,
        "governing_council_folder": council_folder,
        "mission": clean_value(row.iloc[MISSION_COLUMN_INDEX]),
        "contact_name": clean_value(row.iloc[CONTACT_NAME_COLUMN_INDEX]),
        "contact_position": clean_value(row.iloc[CONTACT_POSITION_COLUMN_INDEX]),
        "contact_email": clean_value(row.iloc[CONTACT_EMAIL_COLUMN_INDEX]),
    }
    if council_folder == "rusa":
        category = (rusa_categories or {}).get(sabo)
        if category not in RUSA_CATEGORIES:
            category = guess_rusa_category_from_name(clean_value(row.iloc[ORG_COLUMN_INDEX]))
        org["rusa_category"] = category
    return org


def club_output_dir(output_dir: Path, organization: dict[str, Any]) -> Path:
    """Return the council (and RUSA category) folder for a club JSON file."""
    council_folder = organization.get("governing_council_folder") or "unknown"
    path = output_dir / council_folder
    if council_folder == "rusa":
        path = path / (organization.get("rusa_category") or "uncategorized")
    return path


def normalize_form_type(value: Any) -> str | None:
    if value is None or pd.isna(value):
        return None
    normalized = re.sub(r"\s+", " ", str(value).strip().lower())
    return FORM_TYPE_MAP.get(normalized)


def details_from_indices(row: pd.Series, mapping: dict[str, int]) -> dict[str, Any]:
    return {
        key: clean_value(row.iloc[index])
        for key, index in mapping.items()
        if clean_value(row.iloc[index]) is not None
    }


def line_items_from_indices(
    row: pd.Series, specs: list[tuple[str, int, int | None]]
) -> list[dict[str, Any]]:
    items = []
    for category, amount_index, description_index in specs:
        amount = parse_amount(row.iloc[amount_index])
        description = (
            clean_value(row.iloc[description_index]) if description_index is not None else None
        )
        if amount == 0 and description is None:
            continue
        item: dict[str, Any] = {"category": category, "amount": amount}
        if description is not None:
            item["description"] = description
        items.append(item)
    return items


def source_info(row: pd.Series, csv_row: int, **extra: Any) -> dict[str, Any]:
    source = {
        "kind": "form submission",
        "csv_row": csv_row,
        "submission_id": clean_value(row.iloc[SUBMISSION_ID_INDEX]),
    }
    source.update(extra)
    return source


def extract_form_requests(row: pd.Series, csv_row: int) -> list[dict[str, Any]]:
    requests: list[dict[str, Any]] = []
    event_one_type = normalize_form_type(row.iloc[EVENT_TYPE_COLUMNS[1]])
    maintenance_flag = str(clean_value(row.iloc[ORG_MAINTENANCE_FLAG_INDEX]) or "").lower()

    if event_one_type == "OM" or maintenance_flag == "yes":
        total = parse_amount(row.iloc[49])
        if total > 0:
            requests.append({
                "request_type": "OM",
                "name": "Organizational Maintenance",
                "total_requested": total,
                "details": {},
                "line_items": line_items_from_indices(row, OM_LINE_ITEMS),
                "source": source_info(row, csv_row, request_slot="OM"),
            })

    for event_number, type_index in EVENT_TYPE_COLUMNS.items():
        request_type = normalize_form_type(row.iloc[type_index])
        if request_type in {None, "OM"}:
            continue

        if request_type == "publication":
            if event_number != 1:
                continue
            line_items = line_items_from_indices(row, PUBLICATION_LINE_ITEMS)
            total = round(sum(item["amount"] for item in line_items), 2)
            if total <= 0:
                continue
            details = details_from_indices(row, PUBLICATION_DETAILS)
        else:
            spec = FORM_REQUEST_SPECS[event_number].get(request_type)
            if not spec:
                continue
            total = parse_amount(row.iloc[spec["total"]])
            if total <= 0:
                continue
            details = details_from_indices(row, spec["details"])
            line_items = line_items_from_indices(row, spec["line_items"])

        requests.append({
            "request_type": request_type,
            "name": details.pop("name", None),
            "total_requested": total,
            "details": details,
            "line_items": line_items,
            "source": source_info(row, csv_row, request_slot=event_number),
        })

    return requests


def extract_additional_requests(
    row: pd.Series,
    csv_row: int,
    seen: set[tuple[str, str]],
    sabo: str,
) -> list[dict[str, Any]]:
    requests = []
    total_pattern = re.compile(r"^(CAPITAL|STANDALONE|MEDIA|COMPETITION|SERIES|TRIP) (\d+) - TOTAL$")

    for column in row.index:
        match = total_pattern.match(str(column))
        if not match:
            continue
        prefix, number_text = match.groups()
        request_key = f"{prefix} {number_text}"
        if (sabo, request_key) in seen:
            continue

        total = parse_amount(row[column])
        if total <= 0:
            continue
        seen.add((sabo, request_key))

        field_prefix = f"{request_key} - "
        details: dict[str, Any] = {}
        line_item_parts: dict[str, dict[str, Any]] = defaultdict(dict)
        field_values: dict[str, Any] = {}
        for field_column in row.index:
            if not str(field_column).startswith(field_prefix):
                continue
            field_name = str(field_column)[len(field_prefix):]
            if field_name == "TOTAL":
                continue
            field_values[field_name] = clean_value(row[field_column])

        amount_labels = {
            field_name.removesuffix(" amount")
            for field_name in field_values
            if field_name.endswith(" amount")
        }
        for field_name, value in field_values.items():
            if field_name.endswith(" amount"):
                label = field_name.removesuffix(" amount")
                line_item_parts[label]["amount"] = parse_amount(value)
            elif (
                field_name.endswith(" description")
                and field_name.removesuffix(" description") in amount_labels
            ):
                label = field_name.removesuffix(" description")
                if value is not None:
                    line_item_parts[label]["description"] = value
            elif value is not None:
                details[field_name] = value

        name_keys = {
            "CAPITAL": "project name",
            "STANDALONE": "event name",
            "MEDIA": "publication name",
            "COMPETITION": "Name of Competition/Conference",
            "SERIES": "event name",
            "TRIP": "Name of Trip",
        }
        name = details.pop(name_keys[prefix], None)
        line_items = []
        for label, values in line_item_parts.items():
            amount = round(float(values.get("amount", 0)), 2)
            description = values.get("description")
            if amount == 0 and description is None:
                continue
            item = {"category": label, "amount": amount}
            if description is not None:
                item["description"] = description
            line_items.append(item)

        requests.append({
            "request_type": ADDITIONAL_TYPE_MAP[prefix],
            "name": name,
            "total_requested": total,
            "details": details,
            "line_items": line_items,
            "source": {
                "kind": "additional funding",
                "csv_row": csv_row,
                "request_slot": request_key,
            },
        })

    return requests


def parse_row_tokens(tokens: list[str]) -> list[int]:
    rows: set[int] = set()
    for token_group in tokens:
        for token in token_group.split(","):
            token = token.strip()
            if not token:
                continue
            if "-" in token:
                start_text, end_text = token.split("-", 1)
                start, end = int(start_text), int(end_text)
                if end < start:
                    raise ValueError(f"Invalid descending row range: {token}")
                rows.update(range(start, end + 1))
            else:
                rows.add(int(token))
    return sorted(rows)


def load_joined_csv(path: Path) -> pd.DataFrame:
    """Load a joined CSV whose title/blank lines precede the header."""
    return pd.read_csv(path, skiprows=2, low_memory=False)


def create_json_files(
    input_path: Path,
    output_dir: Path,
    csv_rows: list[int] | None,
    rusa_lookup_path: Path = DEFAULT_RUSA_CATEGORY_LOOKUP,
    rusa_source_dir: Path = DEFAULT_RUSA_CATEGORY_SOURCE,
    rebuild_rusa_lookup: bool = False,
) -> list[Path]:
    data = load_joined_csv(input_path)
    process_all = csv_rows is None
    if csv_rows is None:
        csv_rows = list(range(FIRST_DATA_ROW, FIRST_DATA_ROW + len(data)))

    invalid = [row for row in csv_rows if row < FIRST_DATA_ROW or row >= FIRST_DATA_ROW + len(data)]
    if invalid:
        valid_end = FIRST_DATA_ROW + len(data) - 1
        raise ValueError(
            f"CSV row(s) out of range: {invalid}. Valid club rows are "
            f"{FIRST_DATA_ROW}-{valid_end}."
        )

    rusa_categories = load_or_build_rusa_category_lookup(
        data,
        lookup_path=rusa_lookup_path,
        source_dir=rusa_source_dir,
        rebuild=rebuild_rusa_lookup,
    )

    clubs: dict[str, dict[str, Any]] = {}
    seen_additional: set[tuple[str, str]] = set()
    for csv_row in csv_rows:
        row = data.iloc[csv_row - FIRST_DATA_ROW]
        sabo = normalize_sabo(row.iloc[SABO_COLUMN_INDEX])
        if not sabo:
            if process_all:
                continue
            raise ValueError(f"CSV row {csv_row} does not contain a valid SABO number.")

        club = clubs.setdefault(sabo, {
            "schema_version": "1.0",
            "organization": organization_from_row(row, sabo, rusa_categories),
            "source_rows": [],
            "requests": [],
        })
        # Prefer the first non-empty values if a SABO appears on multiple rows.
        org = club["organization"]
        for key, value in organization_from_row(row, sabo, rusa_categories).items():
            if org.get(key) in (None, "") and value not in (None, ""):
                org[key] = value
        club["source_rows"].append(csv_row)
        club["requests"].extend(extract_form_requests(row, csv_row))
        club["requests"].extend(
            extract_additional_requests(row, csv_row, seen_additional, sabo)
        )

    output_dir.mkdir(parents=True, exist_ok=True)
    written = []
    for sabo, club in clubs.items():
        club["source_rows"] = sorted(set(club["source_rows"]))
        club["requests"].sort(
            key=lambda request: (
                REQUEST_TYPE_ORDER[request["request_type"]],
                0 if request["source"]["kind"] == "form submission" else 1,
                str(request["source"].get("request_slot", "")),
            )
        )
        for sequence, request in enumerate(club["requests"], start=1):
            request["sequence"] = sequence

        club_dir = club_output_dir(output_dir, club["organization"])
        club_dir.mkdir(parents=True, exist_ok=True)
        output_path = club_dir / f"{sabo}.json"
        output_path.write_text(
            json.dumps(club, indent=2, ensure_ascii=False) + "\n",
            encoding="utf-8",
        )
        written.append(output_path)

    return written


def main() -> None:
    parser = argparse.ArgumentParser(
        description=__doc__,
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog=(
            "Examples:\n"
            "  python scripts/create_club_request_json.py 4 9 12-15\n"
            "  python scripts/create_club_request_json.py --rows 4,9,12-15\n"
            "  python scripts/create_club_request_json.py --all"
        ),
    )
    parser.add_argument("row_numbers", nargs="*", help="CSV rows or ranges (e.g. 4 8-12)")
    parser.add_argument("--rows", nargs="+", default=[], help="Additional CSV rows/ranges")
    parser.add_argument("--all", action="store_true", help="Process every club row")
    parser.add_argument("--input", type=Path, default=DEFAULT_INPUT)
    parser.add_argument("--output-dir", type=Path, default=DEFAULT_OUTPUT)
    parser.add_argument(
        "--rebuild-rusa-lookup",
        action="store_true",
        help="Rebuild input_data/rusa_category_by_sabo.json from bw 26 workbooks",
    )
    args = parser.parse_args()

    if args.all and (args.row_numbers or args.rows):
        parser.error("--all cannot be combined with row numbers")
    if not args.all and not (args.row_numbers or args.rows):
        parser.error("provide one or more row numbers, or use --all")

    try:
        selected_rows = None if args.all else parse_row_tokens(args.row_numbers + args.rows)
        written = create_json_files(
            args.input,
            args.output_dir,
            selected_rows,
            rebuild_rusa_lookup=args.rebuild_rusa_lookup,
        )
    except (OSError, ValueError, pd.errors.ParserError) as exc:
        parser.error(str(exc))

    print(f"Wrote {len(written)} JSON file(s) to {args.output_dir}")
    for path in written:
        print(f"  {path.name}")


if __name__ == "__main__":
    main()
