# RUSA Allocations — Summer Project

Pipeline that turns club funding request forms + additional funding forms into:

1. Standardized per-club JSON  
2. Semester **SUPPLEMENTAL** pools & caps  
3. Category Excel **capsheets** (`output/final/`) for board review  
4. An **UltimateMaster** rollup and end-of-process **cut ratios**

## Quick start

```bash
cd summerproject
python3 -m venv .venv
source .venv/bin/activate
pip install -r requirements.txt
```

**Typical full rebuild** (after inputs are ready):

```bash
# 1) Club JSON from joined form data
python scripts/create_club_request_json.py --all

# 2) Edit pool targets, then compute supplemental (pools + caps)
#    edit: input_data/subpool_splits.json
python scripts/compute_supplemental.py

# 3) Build category workbooks for the board
python scripts/create_final_capsheets.py

# 4) All-clubs formula rollup (optional until funding is done)
python scripts/create_ultimate_master.py
```

**After the board sets FUND? in Excel and saves/closes the files:**

```bash
python scripts/update_cut_ratios.py
python scripts/create_ultimate_master.py   # refresh links if needed
```

Full script order, inputs/outputs, and “when to re-run what” → **[docs/PIPELINE.md](docs/PIPELINE.md)**

## Layout

| Path | Role |
|------|------|
| `input_data/` | Source CSVs, additional funding forms, config JSON |
| `Capsheet Template.xlsx` | Master Excel template (`TEMPLATE`, `MASTER`, `SUPPLEMENTAL`, `IMPACT`) |
| `scripts/` | Runnable pipeline steps |
| `aggregation.py` / `supplemental.py` | Shared library used by scripts |
| `output/json/` | One JSON per club (by council / RUSA category) |
| `output/final/` | Category capsheets + `UltimateMaster.xlsx` |
| `output/reports/` | Generated markdown summaries |
| `docs/` | Pipeline & usage docs |

## Config you’ll edit most

- **`input_data/subpool_splits.json`** — total pool, locked `om_pool`, `board_shares`, `blend_weight`  
  Then run `python scripts/compute_supplemental.py` (updates template + all `output/final` SUPPLEMENTAL sheets without remaking club sheets).

## Interactive pool explorer

```bash
source .venv/bin/activate
streamlit run scripts/streamlit_supplemental_explorer.py
```

Adjust blend weight / board % targets, preview pools & caps, then copy column-B values into the Capsheet `SUPPLEMENTAL` sheet (or download CSV/Excel). To push a chosen split into all workbooks, paste the config JSON into `input_data/subpool_splits.json` and run `python scripts/compute_supplemental.py`.

### Deploy on Streamlit Community Cloud

1. Push this repo to GitHub (already set up if you followed the push steps).
2. Go to [share.streamlit.io](https://share.streamlit.io) → **New app**.
3. Select the repo, branch `main`, and set:
   - **Main file path:** `scripts/streamlit_supplemental_explorer.py`
4. Deploy. The app reads `output/json/` and `input_data/subpool_splits.json` from the repo.

## Requirements

Python 3.12+ recommended. See `requirements.txt`.
