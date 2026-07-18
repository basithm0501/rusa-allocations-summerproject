#!/usr/bin/env python3
"""Streamlit explorer for semester pool splits and supplemental constants.

Run from the project root:

    source .venv/bin/activate
    streamlit run scripts/streamlit_supplemental_explorer.py
"""

from __future__ import annotations

import json
import sys
from pathlib import Path

import pandas as pd
import streamlit as st

PROJECT_ROOT = Path(__file__).resolve().parents[1]
if str(PROJECT_ROOT) not in sys.path:
    sys.path.insert(0, str(PROJECT_ROOT))

from aggregation import aggregate_from_json_dir
from supplemental import (
    POOL_KEYS,
    PROGRAM_POOL_KEYS,
    SUPPLEMENTAL_VARIABLE_ORDER,
    compute_demand_shares,
    compute_subpool_budgets,
    compute_supplemental_values,
    explain_pool_split,
    normalize_shares,
)

DEFAULT_SPLITS = PROJECT_ROOT / "input_data" / "subpool_splits.json"
DEFAULT_JSON_DIR = PROJECT_ROOT / "output" / "json"

POOL_LABELS = {
    "om": "OM",
    "event_programming": "Events",
    "travel": "Travel",
    "capital": "Capital",
    "publications": "Publications / Media",
}


st.set_page_config(
    page_title="RUSA Supplemental Explorer",
    page_icon="📊",
    layout="wide",
)


@st.cache_resource(show_spinner="Loading club request aggregates…")
def load_aggregated(json_dir: str):
    path = Path(json_dir)
    if not path.exists():
        raise FileNotFoundError(f"JSON directory not found: {path}")
    return aggregate_from_json_dir(path)


def load_default_config() -> dict:
    if DEFAULT_SPLITS.exists():
        return json.loads(DEFAULT_SPLITS.read_text(encoding="utf-8"))
    return {
        "total_pool": 956000.0,
        "om_pool": 296072.95,
        "blend_weight": 0.75,
        "board_shares": {
            "event_programming": 0.5,
            "travel": 0.25,
            "capital": 0.2,
            "publications": 0.05,
        },
    }


def money(value: float | None) -> str:
    if value is None:
        return ""
    return f"${float(value):,.2f}"


def pct(value: float) -> str:
    return f"{value * 100:.1f}%"


def main() -> None:
    st.title("RUSA Supplemental Explorer")
    st.caption(
        "Tune blend weight and board targets, preview pools & caps, then copy values "
        "into the Capsheet SUPPLEMENTAL sheet (column B)."
    )

    cfg = load_default_config()
    try:
        aggregated = load_aggregated(str(DEFAULT_JSON_DIR))
    except FileNotFoundError as exc:
        st.error(str(exc))
        st.info("Run `python scripts/create_club_request_json.py --all` first.")
        return

    demand = compute_demand_shares(aggregated)
    program_demand = normalize_shares(
        {key: demand[key] for key in PROGRAM_POOL_KEYS},
        keys=PROGRAM_POOL_KEYS,
    )

    with st.sidebar:
        st.header("Pool controls")
        total_pool = st.number_input(
            "Total semester pool ($)",
            min_value=0.0,
            value=float(cfg.get("total_pool") or 956000.0),
            step=1000.0,
            format="%.2f",
        )

        lock_om = st.checkbox(
            "Lock OM pool",
            value=cfg.get("om_pool") is not None,
            help="When locked, OM dollars are fixed and only the programs remainder is blended.",
        )
        om_pool: float | None
        if lock_om:
            om_pool = st.number_input(
                "OM pool ($)",
                min_value=0.0,
                max_value=float(total_pool),
                value=float(cfg.get("om_pool") or total_pool * 0.3),
                step=100.0,
                format="%.2f",
            )
        else:
            om_pool = None

        blend_weight = st.slider(
            "Blend weight (0 = demand, 1 = board)",
            min_value=0.0,
            max_value=1.0,
            value=float(cfg.get("blend_weight") or 0.0),
            step=0.05,
        )

        st.subheader("Board targets (%)")
        st.caption("Sliders are renormalized to 100% among the pools that matter.")

        default_board = cfg.get("board_shares") or {}
        board_inputs: dict[str, float] = {}

        if not lock_om:
            board_inputs["om"] = st.slider(
                "OM board %",
                0.0,
                100.0,
                float(default_board.get("om", demand["om"]) * 100),
                0.5,
            )

        for key in PROGRAM_POOL_KEYS:
            default_pct = float(default_board.get(key, program_demand[key]) * 100)
            board_inputs[key] = st.slider(
                f"{POOL_LABELS[key]} board %",
                0.0,
                100.0,
                default_pct,
                0.5,
            )

        board_shares = {key: value / 100.0 for key, value in board_inputs.items()}
        if lock_om:
            # OM share ignored for dollars when locked; keep a placeholder for display.
            board_shares = {
                "om": om_pool / total_pool if total_pool else 0.0,
                **{key: board_shares[key] for key in PROGRAM_POOL_KEYS},
            }

        st.divider()
        if st.button("Reset to subpool_splits.json"):
            st.cache_resource.clear()
            st.rerun()

    # Compute
    try:
        budgets = compute_subpool_budgets(
            total_pool,
            aggregated,
            om_pool=om_pool,
            board_shares=board_shares,
            blend_weight=blend_weight,
        )
        values, _flags = compute_supplemental_values(
            total_pool,
            aggregated,
            om_pool=om_pool,
            board_shares=board_shares,
            blend_weight=blend_weight,
        )
    except Exception as exc:  # noqa: BLE001 — show in UI
        st.error(f"Could not compute supplemental values: {exc}")
        return

    rows = explain_pool_split(
        total_pool,
        aggregated,
        budgets,
        board_shares=board_shares,
        blend_weight=blend_weight,
        om_locked=om_pool is not None,
    )

    # Summary metrics
    c1, c2, c3, c4, c5 = st.columns(5)
    metric_map = {
        "om": c1,
        "event_programming": c2,
        "travel": c3,
        "capital": c4,
        "publications": c5,
    }
    for key, col in metric_map.items():
        col.metric(POOL_LABELS[key], money(budgets[key]), pct(budgets[key] / total_pool if total_pool else 0))

    st.subheader("Demand vs board vs final")
    table_rows = []
    for row in rows:
        key = str(row["pool"])
        entry = {
            "Pool": POOL_LABELS.get(key, key),
            "Requested $": float(row["requested"]),
            "Demand %": float(row.get("program_demand_share", row["demand_share"]))
            if om_pool is not None and key != "om"
            else float(row["demand_share"]),
            "Board %": (
                None
                if om_pool is not None and key == "om"
                else float(row.get("program_board_share", row.get("board_share", 0.0)))
            ),
            "Final $": float(row["final_dollars"]),
            "Final % of total": float(row["final_share"]),
        }
        table_rows.append(entry)

    pool_df = pd.DataFrame(table_rows)
    st.dataframe(
        pool_df.style.format(
            {
                "Requested $": "${:,.0f}",
                "Demand %": "{:.1%}",
                "Board %": "{:.1%}",
                "Final $": "${:,.2f}",
                "Final % of total": "{:.1%}",
            }
        ),
        use_container_width=True,
        hide_index=True,
    )
    st.caption(
        f"blend_weight = {blend_weight:.2f}. "
        + (
            f"OM locked at {money(om_pool)}; programs pool {money(budgets['programs_pool'])}."
            if om_pool is not None
            else "OM is blended with programs."
        )
    )

    # Supplemental table + copy helpers
    st.subheader("Supplemental values (paste into SUPPLEMENTAL column B)")
    supp_df = pd.DataFrame(
        {
            "variable": SUPPLEMENTAL_VARIABLE_ORDER,
            "value": [values.get(name) for name in SUPPLEMENTAL_VARIABLE_ORDER],
        }
    )

    # Highlight pools / cuts at top for quick glance
    highlight = [
        "total_pool",
        "om_pool",
        "standalone_pool",
        "series_pool",
        "capital_pool",
        "publications_pool",
        "cut_ratio_om",
        "cut_ratio_event_programming",
        "cut_ratio_capital",
        "cut_ratio_travel",
        "cut_ratio_publications",
    ]
    st.markdown("**Key rows**")
    key_df = supp_df[supp_df["variable"].isin(highlight)].copy()
    st.dataframe(
        key_df.style.format({"value": lambda v: "" if v is None else f"{v:,.6g}"}),
        use_container_width=True,
        hide_index=True,
    )

    tab_table, tab_paste, tab_json, tab_download = st.tabs(
        ["Full table", "Copy for Excel", "Config JSON", "Download"]
    )

    with tab_table:
        st.dataframe(
            supp_df.style.format({"value": lambda v: "" if v is None else f"{v:,.6g}"}),
            use_container_width=True,
            height=480,
            hide_index=True,
        )

    with tab_paste:
        st.markdown(
            "Copy one of these blocks, then paste into Excel:\n"
            "- **Values only** → select `SUPPLEMENTAL!B2` and paste (111 rows)\n"
            "- **Variable + value** → paste starting at `A2` (overwrites labels too)"
        )
        values_only = "\n".join(
            "" if values.get(name) is None else f"{float(values[name]):.10g}"
            for name in SUPPLEMENTAL_VARIABLE_ORDER
        )
        two_col = "\n".join(
            f"{name}\t{'' if values.get(name) is None else f'{float(values[name]):.10g}'}"
            for name in SUPPLEMENTAL_VARIABLE_ORDER
        )
        st.text_area("Values only (column B)", values_only, height=220)
        st.text_area("Variable + value (TSV)", two_col, height=220)

        # Pool-only quick paste
        pool_lines = [
            f"om_pool\t{budgets['om']:.2f}",
            f"standalone_pool\t{values.get('standalone_pool')}",
            f"series_pool\t{values.get('series_pool')}",
            f"capital_pool\t{budgets['capital']:.2f}",
            f"publications_pool\t{budgets['publications']:.2f}",
        ]
        st.text_area(
            "Quick pool snapshot (not full SUPPLEMENTAL)",
            "\n".join(pool_lines),
            height=140,
        )

    with tab_json:
        export_cfg = {
            "total_pool": total_pool,
            "blend_weight": blend_weight,
            "board_shares": {
                key: round(board_shares[key], 6)
                for key in (PROGRAM_POOL_KEYS if lock_om else POOL_KEYS)
            },
        }
        if om_pool is not None:
            export_cfg["om_pool"] = om_pool
        st.code(json.dumps(export_cfg, indent=2), language="json")
        st.caption(
            "You can paste this into `input_data/subpool_splits.json`, then run "
            "`python scripts/compute_supplemental.py` to patch all workbooks."
        )

    with tab_download:
        csv_bytes = supp_df.to_csv(index=False).encode("utf-8")
        st.download_button(
            "Download supplemental CSV",
            csv_bytes,
            file_name="supplemental_preview.csv",
            mime="text/csv",
        )
        import io

        buffer = io.BytesIO()
        with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
            supp_df.to_excel(writer, index=False, sheet_name="SUPPLEMENTAL")
            pool_df.to_excel(writer, index=False, sheet_name="POOL_SPLIT")
        st.download_button(
            "Download Excel preview",
            buffer.getvalue(),
            file_name="supplemental_preview.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )


if __name__ == "__main__":
    main()
