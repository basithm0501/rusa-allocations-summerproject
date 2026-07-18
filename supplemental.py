"""Compute semester-level supplemental funding constants."""

from __future__ import annotations

from pathlib import Path
from typing import Any

import pandas as pd

from aggregation import (
    AggregatedSubmissions,
    SubCategoryAggregate,
    aggregate_club_requests,
    aggregate_from_dataframe,
    aggregate_from_json_dir,
    load_club_json_dir,
)

SUPPLEMENTAL_VARIABLE_ORDER: list[str] = [
    "total_pool",
    "om_pool",
    "om_cap_per_person_room_rental",
    "om_cap_per_person_food",
    "om_flat_cap_office_supplies",
    "om_flat_cap_advertising",
    "om_flat_cap_giveaways",
    "om_flat_cap_software",
    "om_flat_cap_duplications",
    "om_flat_cap_uniforms",
    "cut_ratio_om",
    "standalone_pool",
    "standalone_cap_per_person_room_rental",
    "standalone_cap_per_person_food",
    "standalone_cap_per_person_supplies",
    "standalone_flat_cap_advertising",
    "standalone_flat_cap_contracts",
    "standalone_flat_cap_other",
    "cut_ratio_event_programming",
    "series_pool",
    "series_cap_per_person_room_rental",
    "series_cap_per_person_food",
    "series_cap_per_person_supplies",
    "series_flat_cap_advertising",
    "series_flat_cap_contracts",
    "series_flat_cap_other",
    "capital_pool",
    "cut_ratio_capital",
    "natl_standalone_conf_pool",
    "natl_standalone_conf_cap_per_person_transportation",
    "natl_standalone_conf_cap_per_person_parking",
    "natl_standalone_conf_cap_per_person_food",
    "natl_standalone_conf_cap_per_person_lodging",
    "natl_standalone_conf_cap_per_person_registration",
    "natl_standalone_conf_flat_cap_other",
    "cut_ratio_travel",
    "natl_series_conf_pool",
    "natl_series_conf_cap_per_person_transportation",
    "natl_series_conf_cap_per_person_parking",
    "natl_series_conf_cap_per_person_food",
    "natl_series_conf_cap_per_person_lodging",
    "natl_series_conf_cap_per_person_registration",
    "natl_series_conf_flat_cap_other",
    "cut_ratio_travel",
    "natl_standalone_comp_pool",
    "natl_standalone_comp_cap_per_person_transportation",
    "natl_standalone_comp_cap_per_person_parking",
    "natl_standalone_comp_cap_per_person_food",
    "natl_standalone_comp_cap_per_person_lodging",
    "natl_standalone_comp_cap_per_person_registration",
    "natl_standalone_comp_flat_cap_other",
    "cut_ratio_travel",
    "natl_series_comp_pool",
    "natl_series_comp_cap_per_person_transportation",
    "natl_series_comp_cap_per_person_parking",
    "natl_series_comp_cap_per_person_food",
    "natl_series_comp_cap_per_person_lodging",
    "natl_series_comp_cap_per_person_registration",
    "natl_series_comp_flat_cap_other",
    "cut_ratio_travel",
    "natl_trip_pool",
    "natl_trip_cap_per_person_transportation",
    "natl_trip_cap_per_person_admission",
    "natl_trip_cap_per_person_food",
    "natl_trip_flat_cap_advertising",
    "natl_trip_flat_cap_other",
    "cut_ratio_travel",
    "local_standalone_conf_pool",
    "local_standalone_conf_cap_per_person_transportation",
    "local_standalone_conf_cap_per_person_parking",
    "local_standalone_conf_cap_per_person_food",
    "local_standalone_conf_cap_per_person_lodging",
    "local_standalone_conf_cap_per_person_registration",
    "local_standalone_conf_flat_cap_other",
    "cut_ratio_travel",
    "local_series_conf_pool",
    "local_series_conf_cap_per_person_transportation",
    "local_series_conf_cap_per_person_parking",
    "local_series_conf_cap_per_person_food",
    "local_series_conf_cap_per_person_lodging",
    "local_series_conf_cap_per_person_registration",
    "local_series_conf_flat_cap_other",
    "cut_ratio_travel",
    "local_standalone_comp_pool",
    "local_standalone_comp_cap_per_person_transportation",
    "local_standalone_comp_cap_per_person_parking",
    "local_standalone_comp_cap_per_person_food",
    "local_standalone_comp_cap_per_person_lodging",
    "local_standalone_comp_cap_per_person_registration",
    "local_standalone_comp_flat_cap_other",
    "cut_ratio_travel",
    "local_series_comp_pool",
    "local_series_comp_cap_per_person_transportation",
    "local_series_comp_cap_per_person_parking",
    "local_series_comp_cap_per_person_food",
    "local_series_comp_cap_per_person_lodging",
    "local_series_comp_cap_per_person_registration",
    "local_series_comp_flat_cap_other",
    "cut_ratio_travel",
    "local_trip_pool",
    "local_trip_cap_per_person_transportation",
    "local_trip_cap_per_person_admission",
    "local_trip_cap_per_person_food",
    "local_trip_flat_cap_advertising",
    "local_trip_flat_cap_other",
    "cut_ratio_travel",
    "publications_pool",
    "pub_cap_per_unit_printing",
    "pub_cap_per_unit_delivery",
    "pub_flat_cap_other",
    "cut_ratio_publications",
]

DEFERRED_CUT_RATIO_VARIABLES = {
    "cut_ratio_om",
    "cut_ratio_event_programming",
    "cut_ratio_capital",
    "cut_ratio_travel",
    "cut_ratio_publications",
}

OM_LINE_ITEM_MAP = {
    "room_rental_and_equipment": "cap_per_person_room_rental",
    "food_for_general_meetings": "cap_per_person_food",
    "office_supplies": "flat_cap_office_supplies",
    "advertising": "flat_cap_advertising",
    "promotional_giveaways": "flat_cap_giveaways",
    "software_website": "flat_cap_software",
    "duplications": "flat_cap_duplications",
    "uniforms": "flat_cap_uniforms",
}

EVENT_LINE_ITEM_MAP = {
    "room_rental_and_equipment": "cap_per_person_room_rental",
    "food": "cap_per_person_food",
    "supplies_decor_duplications": "cap_per_person_supplies",
    "advertising": "flat_cap_advertising",
    "contracts_and_rights": "flat_cap_contracts",
    "other": "flat_cap_other",
}

TRAVEL_CONF_COMP_LINE_ITEM_MAP = {
    "transportation": "cap_per_person_transportation",
    "parking": "cap_per_person_parking",
    "food": "cap_per_person_food",
    "lodging": "cap_per_person_lodging",
    "registration_fees": "cap_per_person_registration",
    "other": "flat_cap_other",
}

TRAVEL_TRIP_LINE_ITEM_MAP = {
    "transportation_parking_tolls": "cap_per_person_transportation",
    "admission_registration_fees": "cap_per_person_admission",
    "food": "cap_per_person_food",
    "advertising": "flat_cap_advertising",
    "other": "flat_cap_other",
}

TRAVEL_SUBCATEGORIES = [
    "natl_standalone_conf",
    "natl_series_conf",
    "natl_standalone_comp",
    "natl_series_comp",
    "natl_trip",
    "local_standalone_conf",
    "local_series_conf",
    "local_standalone_comp",
    "local_series_comp",
    "local_trip",
]


PROGRAM_POOL_KEYS = ("event_programming", "travel", "capital", "publications")
POOL_KEYS = ("om",) + PROGRAM_POOL_KEYS


def compute_demand_shares(aggregated: AggregatedSubmissions) -> dict[str, float]:
    """Share of total requested dollars by top-level pool."""
    amounts = {
        "om": aggregated.om.total_requested,
        **aggregated.program_requested_totals(),
    }
    total = sum(amounts.values())
    if total <= 0:
        equal = 1.0 / len(POOL_KEYS)
        return {key: equal for key in POOL_KEYS}
    return {key: amounts[key] / total for key in POOL_KEYS}


def normalize_shares(shares: dict[str, float], keys: tuple[str, ...] = POOL_KEYS) -> dict[str, float]:
    cleaned = {key: max(0.0, float(shares.get(key, 0.0))) for key in keys}
    total = sum(cleaned.values())
    if total <= 0:
        equal = 1.0 / len(keys)
        return {key: equal for key in keys}
    return {key: cleaned[key] / total for key in keys}


def blend_shares(
    demand_shares: dict[str, float],
    board_shares: dict[str, float],
    blend_weight: float,
) -> dict[str, float]:
    """Blend demand shares toward board targets.

    ``blend_weight`` = 0 → pure demand, 1 → pure board.
    """
    if blend_weight < 0 or blend_weight > 1:
        raise ValueError(f"blend_weight ({blend_weight}) must be between 0 and 1.")
    demand = normalize_shares(demand_shares)
    board = normalize_shares(board_shares)
    blended = {
        key: (1.0 - blend_weight) * demand[key] + blend_weight * board[key]
        for key in POOL_KEYS
    }
    return normalize_shares(blended)


def compute_subpool_budgets(
    total_pool: float,
    aggregated: AggregatedSubmissions,
    om_pool: float | None = None,
    board_shares: dict[str, float] | None = None,
    blend_weight: float = 0.0,
) -> dict[str, float]:
    """Allocate the semester pool across OM + program subpools.

    Modes:
    - Legacy: ``om_pool`` set, no board shares → OM fixed; programs split by demand.
    - Blended: ``board_shares`` set → demand shares pulled toward board by ``blend_weight``.
      Optional ``om_pool`` still locks OM dollars; remaining programs pool is blended.
    """
    demand_shares = compute_demand_shares(aggregated)

    if board_shares is not None:
        if om_pool is not None:
            if om_pool < 0 or om_pool > total_pool:
                raise ValueError(
                    f"om_pool ({om_pool}) must be between 0 and total_pool ({total_pool})."
                )
            om_budget = float(om_pool)
            programs_pool = total_pool - om_budget
            program_demand = normalize_shares(
                {key: demand_shares[key] for key in PROGRAM_POOL_KEYS},
                keys=PROGRAM_POOL_KEYS,
            )
            program_board = normalize_shares(
                {key: board_shares.get(key, 0.0) for key in PROGRAM_POOL_KEYS},
                keys=PROGRAM_POOL_KEYS,
            )
            program_blended = normalize_shares(
                {
                    key: (1.0 - blend_weight) * program_demand[key]
                    + blend_weight * program_board[key]
                    for key in PROGRAM_POOL_KEYS
                },
                keys=PROGRAM_POOL_KEYS,
            )
            budgets: dict[str, float] = {
                "om": om_budget,
                "programs_pool": programs_pool,
            }
            for key in PROGRAM_POOL_KEYS:
                budgets[key] = programs_pool * program_blended[key]
            return budgets

        blended = blend_shares(demand_shares, board_shares, blend_weight)
        budgets = {
            "om": total_pool * blended["om"],
            "programs_pool": total_pool * (1.0 - blended["om"]),
        }
        for key in PROGRAM_POOL_KEYS:
            budgets[key] = total_pool * blended[key]
        return budgets

    # Legacy demand-only program split with fixed OM.
    if om_pool is None:
        raise ValueError("om_pool is required when board_shares are not provided.")
    if om_pool < 0 or om_pool > total_pool:
        raise ValueError(
            f"om_pool ({om_pool}) must be between 0 and total_pool ({total_pool})."
        )
    om_budget = float(om_pool)
    programs_pool = total_pool - om_budget
    program_requested = aggregated.program_requested_totals()
    program_requested_total = sum(program_requested.values())
    budgets = {
        "om": om_budget,
        "programs_pool": programs_pool,
    }
    for key in PROGRAM_POOL_KEYS:
        budgets[key] = allocate_subcategory_budget(
            programs_pool,
            program_requested.get(key, 0.0),
            program_requested_total,
        )
    return budgets


def explain_pool_split(
    total_pool: float,
    aggregated: AggregatedSubmissions,
    budgets: dict[str, float],
    board_shares: dict[str, float] | None = None,
    blend_weight: float = 0.0,
    om_locked: bool = False,
) -> list[dict[str, float | str]]:
    """Rows describing demand vs board vs final pool dollars for printing."""
    demand_shares = compute_demand_shares(aggregated)
    demand_amounts = {
        "om": aggregated.om.total_requested,
        **aggregated.program_requested_totals(),
    }
    board = normalize_shares(board_shares) if board_shares else None
    programs_pool = float(budgets.get("programs_pool", total_pool - budgets.get("om", 0.0)))

    # When OM is locked, board/demand comparison for programs is among programs only.
    program_demand = normalize_shares(
        {key: demand_shares[key] for key in PROGRAM_POOL_KEYS},
        keys=PROGRAM_POOL_KEYS,
    )
    program_board = (
        normalize_shares(
            {key: board_shares.get(key, 0.0) for key in PROGRAM_POOL_KEYS},
            keys=PROGRAM_POOL_KEYS,
        )
        if board_shares
        else None
    )

    rows = []
    for key in POOL_KEYS:
        final_dollars = float(budgets[key])
        row: dict[str, float | str] = {
            "pool": key,
            "requested": demand_amounts[key],
            "demand_share": demand_shares[key],
            "demand_dollars": total_pool * demand_shares[key],
            "final_dollars": final_dollars,
            "final_share": final_dollars / total_pool if total_pool else 0.0,
            "om_locked": om_locked,
        }
        if board is not None:
            row["board_share"] = board[key]
            row["board_dollars"] = total_pool * board[key]
            row["blend_weight"] = blend_weight
        if om_locked and key in PROGRAM_POOL_KEYS and program_board is not None:
            row["program_demand_share"] = program_demand[key]
            row["program_board_share"] = program_board[key]
            row["program_demand_dollars"] = programs_pool * program_demand[key]
            row["program_board_dollars"] = programs_pool * program_board[key]
        rows.append(row)
    return rows


POOL_DISPLAY_NAMES = {
    "om": "Operations & Maintenance (OM)",
    "event_programming": "Event Programming",
    "travel": "Travel",
    "capital": "Capital",
    "publications": "Publications / Media",
}


def write_pool_split_pdf(
    output_path: Path,
    *,
    total_pool: float,
    club_count: int,
    budgets: dict[str, float],
    rows: list[dict[str, float | str]],
    board_shares: dict[str, float] | None,
    blend_weight: float,
    om_pool: float | None,
) -> None:
    """Write a short one-page PDF explaining how semester pools were set."""
    from fpdf import FPDF

    om_locked = om_pool is not None
    programs_pool = float(budgets.get("programs_pool", total_pool - budgets.get("om", 0.0)))

    pdf = FPDF(orientation="P", unit="mm", format="Letter")
    pdf.set_auto_page_break(auto=True, margin=14)
    pdf.add_page()
    pdf.set_margins(16, 14, 16)

    pdf.set_font("Helvetica", "B", 16)
    pdf.cell(0, 8, "RUSA Allocations - Semester Pool Split", new_x="LMARGIN", new_y="NEXT")
    pdf.set_font("Helvetica", "", 10)
    pdf.set_text_color(80, 80, 80)
    pdf.cell(0, 5, "How the funding pools were calculated", new_x="LMARGIN", new_y="NEXT")
    pdf.set_text_color(0, 0, 0)
    pdf.ln(3)

    pdf.set_font("Helvetica", "B", 11)
    pdf.cell(0, 6, "1. Starting point", new_x="LMARGIN", new_y="NEXT")
    pdf.set_font("Helvetica", "", 10)
    pdf.multi_cell(
        0,
        5,
        (
            f"Total semester budget: ${total_pool:,.2f}. "
            f"Based on {club_count} club funding requests. "
            "Demand share for each pool = that pool's requested dollars "
            "/ all requested dollars across OM, events, travel, capital, and publications."
        ),
    )
    pdf.ln(2)

    pdf.set_font("Helvetica", "B", 11)
    pdf.cell(0, 6, "2. Board targets", new_x="LMARGIN", new_y="NEXT")
    pdf.set_font("Helvetica", "", 10)
    if board_shares:
        board_bits = ", ".join(
            f"{POOL_DISPLAY_NAMES.get(k, k)} {board_shares[k] * 100:.0f}%"
            for k in POOL_KEYS
            if k in board_shares
        )
        pdf.multi_cell(
            0,
            5,
            (
                f"Board-set percentage targets (from config): {board_bits}. "
                "These are policy targets, not the final split by themselves."
            ),
        )
    else:
        pdf.multi_cell(0, 5, "No board percentage targets were provided for this run.")
    pdf.ln(2)

    pdf.set_font("Helvetica", "B", 11)
    pdf.cell(0, 6, "3. Blend", new_x="LMARGIN", new_y="NEXT")
    pdf.set_font("Helvetica", "", 10)
    if om_locked:
        pdf.multi_cell(
            0,
            5,
            (
                f"OM is locked this semester at ${om_pool:,.2f} "
                f"({om_pool / total_pool * 100:.1f}% of the total pool). "
                f"That leaves ${programs_pool:,.2f} for programs. "
                f"Program pools are blended with weight w = {blend_weight:.2f}: "
                "final_share = (1 - w) x demand_share + w x board_share, "
                "using demand and board shares among events / travel / capital / publications only "
                "(then scaled to the programs dollars). "
                "w = 0 is pure request volume; w = 1 is pure board targets."
            ),
        )
    else:
        pdf.multi_cell(
            0,
            5,
            (
                f"All five pools are blended with weight w = {blend_weight:.2f}: "
                "final_share = (1 - w) x demand_share + w x board_share, "
                "then renormalized to 100% and applied to the total pool. "
                "w = 0 is pure request volume; w = 1 is pure board targets."
            ),
        )
    pdf.ln(3)

    pdf.set_font("Helvetica", "B", 11)
    pdf.cell(0, 6, "4. Final pools", new_x="LMARGIN", new_y="NEXT")
    pdf.ln(1)

    # Table header
    col_w = [48, 32, 28, 28, 36]
    headers = ["Pool", "Requested", "Demand %", "Board %", "Final $"]
    pdf.set_font("Helvetica", "B", 9)
    pdf.set_fill_color(240, 240, 240)
    for i, header in enumerate(headers):
        pdf.cell(col_w[i], 6, header, border=1, fill=True, align="C")
    pdf.ln()

    pdf.set_font("Helvetica", "", 9)
    for row in rows:
        key = str(row["pool"])
        name = POOL_DISPLAY_NAMES.get(key, key)
        if om_locked and key == "om":
            board_pct = "locked"
        elif om_locked and "program_board_share" in row:
            board_pct = f"{float(row['program_board_share']) * 100:.1f}%"
        elif "board_share" in row:
            board_pct = f"{float(row['board_share']) * 100:.1f}%"
        else:
            board_pct = "-"

        if om_locked and key != "om" and "program_demand_share" in row:
            demand_pct = f"{float(row['program_demand_share']) * 100:.1f}%"
        else:
            demand_pct = f"{float(row['demand_share']) * 100:.1f}%"

        cells = [
            name,
            f"${float(row['requested']):,.0f}",
            demand_pct,
            board_pct,
            f"${float(row['final_dollars']):,.2f}",
        ]
        aligns = ["L", "R", "R", "R", "R"]
        for i, (cell, align) in enumerate(zip(cells, aligns)):
            pdf.cell(col_w[i], 6, cell, border=1, align=align)
        pdf.ln()

    pdf.set_font("Helvetica", "B", 9)
    pdf.cell(sum(col_w[:4]), 6, "Total", border=1, align="R")
    pdf.cell(col_w[4], 6, f"${total_pool:,.2f}", border=1, align="R")
    pdf.ln(8)

    pdf.set_font("Helvetica", "I", 8)
    pdf.set_text_color(90, 90, 90)
    note = (
        "Event programming is further split into standalone vs series by request volume. "
        "Travel is split across national/local conference, competition, and trip subtypes the same way. "
        "Line-item caps are derived from these pools."
    )
    if om_locked:
        note = (
            "Demand % and Board % for program rows are shares of the programs pool only "
            "(OM excluded). "
        ) + note
    pdf.multi_cell(0, 4, note)

    output_path.parent.mkdir(parents=True, exist_ok=True)
    pdf.output(str(output_path))


def allocate_subcategory_budget(
    parent_budget: float,
    subcategory_total: float,
    parent_total: float,
) -> float:
    if parent_total <= 0 or subcategory_total <= 0:
        return 0.0
    return parent_budget * (subcategory_total / parent_total)


def compute_cap_per_person(
    line_item_total: float,
    headcount: float,
    sub_pool_budget: float,
    subcategory_total: float,
) -> float:
    if line_item_total <= 0 or headcount <= 0 or subcategory_total <= 0 or sub_pool_budget <= 0:
        return 0.0
    return (line_item_total / headcount) * (sub_pool_budget / subcategory_total)


def compute_flat_cap(
    line_item_total: float,
    org_count: int,
    sub_pool_budget: float,
    subcategory_total: float,
) -> float:
    if line_item_total <= 0 or org_count <= 0 or subcategory_total <= 0 or sub_pool_budget <= 0:
        return 0.0
    return (line_item_total / org_count) * (sub_pool_budget / subcategory_total)


def compute_category_caps(
    prefix: str,
    aggregate: SubCategoryAggregate,
    sub_pool_budget: float,
    line_item_map: dict[str, str],
    flags: dict[str, str],
) -> dict[str, float | None]:
    values: dict[str, float | None] = {}
    for line_item, suffix in line_item_map.items():
        variable_name = f"{prefix}_{suffix}"
        item = aggregate.line_items.get(line_item)
        if not item or item.total_requested <= 0:
            values[variable_name] = 0.0
            flags[variable_name] = "no_requests"
            continue

        if suffix.startswith("cap_per_person"):
            values[variable_name] = round(
                compute_cap_per_person(
                    item.total_requested,
                    aggregate.headcount,
                    sub_pool_budget,
                    aggregate.total_requested,
                ),
                6,
            )
        else:
            values[variable_name] = round(
                compute_flat_cap(
                    item.total_requested,
                    item.org_count,
                    sub_pool_budget,
                    aggregate.total_requested,
                ),
                6,
            )
        if values[variable_name] == 0.0:
            flags[variable_name] = "insufficient_data"
    return values


def compute_travel_caps(
    aggregated: AggregatedSubmissions,
    travel_pool: float,
    flags: dict[str, str],
) -> dict[str, float | None]:
    values: dict[str, float | None] = {}
    travel_total = sum(sub.total_requested for sub in aggregated.travel.values())
    for subcategory in TRAVEL_SUBCATEGORIES:
        aggregate = aggregated.travel.get(subcategory, SubCategoryAggregate())
        sub_pool_budget = allocate_subcategory_budget(
            travel_pool,
            aggregate.total_requested,
            travel_total,
        )
        line_item_map = (
            TRAVEL_TRIP_LINE_ITEM_MAP
            if subcategory.endswith("_trip")
            else TRAVEL_CONF_COMP_LINE_ITEM_MAP
        )
        values.update(
            compute_category_caps(subcategory, aggregate, sub_pool_budget, line_item_map, flags)
        )
    return values


def compute_publication_caps(
    aggregated: AggregatedSubmissions,
    publications_pool: float,
    flags: dict[str, str],
) -> dict[str, float | None]:
    values: dict[str, float | None] = {}
    pub_total = aggregated.publications.total_requested

    if aggregated.publication_printing_requested <= 0 or aggregated.publication_printing_units <= 0:
        values["pub_cap_per_unit_printing"] = 0.0
        flags["pub_cap_per_unit_printing"] = "no_requests"
    else:
        values["pub_cap_per_unit_printing"] = round(
            (aggregated.publication_printing_requested / aggregated.publication_printing_units)
            * (publications_pool / pub_total if pub_total > 0 else 0.0),
            6,
        )

    if aggregated.publication_delivery_requested <= 0 or aggregated.publication_delivery_units <= 0:
        values["pub_cap_per_unit_delivery"] = 0.0
        flags["pub_cap_per_unit_delivery"] = "no_requests"
    else:
        values["pub_cap_per_unit_delivery"] = round(
            (aggregated.publication_delivery_requested / aggregated.publication_delivery_units)
            * (publications_pool / pub_total if pub_total > 0 else 0.0),
            6,
        )

    if aggregated.publication_other_requested <= 0 or not aggregated.publication_other_orgs:
        values["pub_flat_cap_other"] = 0.0
        flags["pub_flat_cap_other"] = "no_requests"
    else:
        values["pub_flat_cap_other"] = round(
            (aggregated.publication_other_requested / len(aggregated.publication_other_orgs))
            * (publications_pool / pub_total if pub_total > 0 else 0.0),
            6,
        )
    return values


def compute_cut_ratio(sub_pool_budget: float, suggested_total: float) -> float:
    if suggested_total <= 0 or sub_pool_budget <= 0:
        return 1.0
    if suggested_total <= sub_pool_budget:
        return 1.0
    return round(sub_pool_budget / suggested_total, 6)


def compute_cut_ratios(
    suggested_amounts_by_pool: dict[str, float],
    subpool_budgets: dict[str, float],
) -> dict[str, float]:
    return {
        "cut_ratio_om": compute_cut_ratio(
            subpool_budgets.get("om", 0.0),
            suggested_amounts_by_pool.get("om", 0.0),
        ),
        "cut_ratio_event_programming": compute_cut_ratio(
            subpool_budgets.get("event_programming", 0.0),
            suggested_amounts_by_pool.get("event_programming", 0.0),
        ),
        "cut_ratio_capital": compute_cut_ratio(
            subpool_budgets.get("capital", 0.0),
            suggested_amounts_by_pool.get("capital", 0.0),
        ),
        "cut_ratio_travel": compute_cut_ratio(
            subpool_budgets.get("travel", 0.0),
            suggested_amounts_by_pool.get("travel", 0.0),
        ),
        "cut_ratio_publications": compute_cut_ratio(
            subpool_budgets.get("publications", 0.0),
            suggested_amounts_by_pool.get("publications", 0.0),
        ),
    }


def compute_supplemental_values(
    total_pool: float,
    form_submissions: list[dict[str, Any]] | AggregatedSubmissions | pd.DataFrame,
    om_pool: float | None = None,
    board_shares: dict[str, float] | None = None,
    blend_weight: float = 0.0,
) -> tuple[dict[str, float | None], dict[str, str]]:
    """Compute all supplemental constants for the semester.

    ``form_submissions`` may be:
    - a list of club JSON dicts produced by ``create_club_request_json.py``
    - an ``AggregatedSubmissions`` object from ``aggregation.py``
    - a pandas DataFrame loaded from ``FormSubmissionsWithAdditionalFunding.csv``
    """
    if isinstance(form_submissions, AggregatedSubmissions):
        aggregated = form_submissions
    elif isinstance(form_submissions, pd.DataFrame):
        aggregated = aggregate_from_dataframe(form_submissions)
    else:
        aggregated = aggregate_club_requests(form_submissions)

    if board_shares is None and om_pool is None:
        raise ValueError("Provide om_pool and/or board_shares.")

    budgets = compute_subpool_budgets(
        total_pool,
        aggregated,
        om_pool=om_pool,
        board_shares=board_shares,
        blend_weight=blend_weight,
    )
    flags: dict[str, str] = {}
    values: dict[str, float | None] = {}

    event_total = aggregated.event_programming_total_requested()
    standalone_budget = allocate_subcategory_budget(
        budgets["event_programming"],
        aggregated.standalone_event.total_requested,
        event_total,
    )
    series_budget = allocate_subcategory_budget(
        budgets["event_programming"],
        aggregated.series_event.total_requested,
        event_total,
    )

    values.update(
        {
            "total_pool": round(float(total_pool), 2),
            "om_pool": round(budgets["om"], 2),
            "standalone_pool": round(standalone_budget, 2),
            "series_pool": round(series_budget, 2),
            "capital_pool": round(budgets["capital"], 2),
            "publications_pool": round(budgets["publications"], 2),
        }
    )

    travel_total = aggregated.travel_total_requested()
    for subcategory in TRAVEL_SUBCATEGORIES:
        aggregate = aggregated.travel.get(subcategory, SubCategoryAggregate())
        values[f"{subcategory}_pool"] = round(
            allocate_subcategory_budget(
                budgets["travel"],
                aggregate.total_requested,
                travel_total,
            ),
            2,
        )

    values.update(
        compute_category_caps("om", aggregated.om, budgets["om"], OM_LINE_ITEM_MAP, flags)
    )
    values.update(
        compute_category_caps(
            "standalone",
            aggregated.standalone_event,
            standalone_budget,
            EVENT_LINE_ITEM_MAP,
            flags,
        )
    )
    values.update(
        compute_category_caps(
            "series",
            aggregated.series_event,
            series_budget,
            EVENT_LINE_ITEM_MAP,
            flags,
        )
    )
    values.update(compute_travel_caps(aggregated, budgets["travel"], flags))
    values.update(compute_publication_caps(aggregated, budgets["publications"], flags))

    for variable in DEFERRED_CUT_RATIO_VARIABLES:
        values[variable] = 1.0
        flags[variable] = "deferred_until_scoring"

    ordered_values = {name: values.get(name) for name in SUPPLEMENTAL_VARIABLE_ORDER}
    ordered_flags = {name: flags.get(name, "") for name in SUPPLEMENTAL_VARIABLE_ORDER}
    return ordered_values, ordered_flags


def write_supplemental_output(
    supplemental_values: dict[str, float | None],
    output_path: Path,
) -> None:
    rows = [
        {"variable": variable, "value": supplemental_values.get(variable)}
        for variable in SUPPLEMENTAL_VARIABLE_ORDER
    ]
    frame = pd.DataFrame(rows)
    output_path.parent.mkdir(parents=True, exist_ok=True)
    frame.to_excel(output_path, index=False)


def write_supplemental_to_capsheet(
    supplemental_values: dict[str, float | None],
    capsheet_path: Path,
    sheet_name: str = "SUPPLEMENTAL",
) -> int:
    """Write supplemental values into column B of the Capsheet SUPPLEMENTAL sheet.

    Matches variable names in column A (rows 2+) to ``supplemental_values``.
    Returns the number of cells updated.
    """
    from openpyxl import load_workbook

    wb = load_workbook(capsheet_path)
    if sheet_name not in wb.sheetnames:
        raise ValueError(f"Sheet {sheet_name!r} not found in {capsheet_path}")
    ws = wb[sheet_name]
    updated = 0
    missing: list[str] = []
    for row in range(2, ws.max_row + 1):
        name = ws.cell(row=row, column=1).value
        if not name:
            continue
        key = str(name).strip()
        if key not in supplemental_values:
            missing.append(key)
            continue
        value = supplemental_values[key]
        ws.cell(row=row, column=2).value = None if value is None else float(value)
        updated += 1
    if missing:
        raise ValueError(
            f"{len(missing)} SUPPLEMENTAL variable(s) not in computed values: "
            f"{missing[:5]}{'...' if len(missing) > 5 else ''}"
        )
    wb.save(capsheet_path)
    return updated


def write_supplemental_to_final_dir(
    supplemental_values: dict[str, float | None],
    final_dir: Path,
    sheet_name: str = "SUPPLEMENTAL",
) -> list[tuple[Path, int]]:
    """Patch SUPPLEMENTAL on every .xlsx in ``final_dir`` (club sheets untouched)."""
    results: list[tuple[Path, int]] = []
    if not final_dir.exists():
        return results
    skip_names = {"ultimatemaster.xlsx"}
    for path in sorted(final_dir.glob("*.xlsx")):
        if path.name.startswith("~$"):
            continue
        if path.name.casefold() in skip_names:
            continue
        updated = write_supplemental_to_capsheet(
            supplemental_values, path, sheet_name=sheet_name
        )
        results.append((path, updated))
    return results


def aggregate_form_submissions_from_json_dir(json_dir: Path) -> AggregatedSubmissions:
    return aggregate_from_json_dir(json_dir)
