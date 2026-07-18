# Pipeline guide

This document is the source of truth for **script order**, what each step does, and **when to re-run** something.

```mermaid
flowchart TD
  rawForms[FormSubmissions.csv] --> join
  addlForms[Additional funding files] --> rename
  rename[rename_additional_funding_by_sabo] --> extract
  extract[extract_additional_funding_requests] --> join
  join[join_form_submissions] --> json
  join --> summarize[summarize_funding_requests optional]
  json[create_club_request_json] --> pools
  splits[subpool_splits.json] --> pools
  pools[compute_supplemental] --> template[Capsheet Template SUPPLEMENTAL]
  pools --> finalsPatch[Patch output/final SUPPLEMENTAL]
  json --> finals[create_final_capsheets]
  template --> finals
  finals --> board[Board edits FUND? in Excel]
  board --> cuts[update_cut_ratios]
  finals --> ultimate[create_ultimate_master]
  cuts --> ultimate
```

---

## 0. One-time / infrequent input prep

Do these when **new raw forms** arrive, not every pool tweak.

| # | Script | What it does | Main inputs | Main outputs |
|---|--------|--------------|-------------|--------------|
| 0a | `scripts/rename_additional_funding_by_sabo.py` | Renames additional-funding PDFs/XLSX to `{SABO}.ext` | `input_data/AdditionalFundingRequests/*` | Same folder, renamed files + log CSV |
| 0b | `scripts/extract_additional_funding_requests.py` | Parses those forms into one wide CSV | Renamed files in that folder | `…/AdditionalFundingRequests.csv` |
| 0c | `scripts/join_form_submissions.py` | Left-joins main form to additional funding on SABO | `FormSubmissions.csv` + additional CSV | `input_data/FormSubmissionsWithAdditionalFunding.csv` |
| 0d | `scripts/summarize_funding_requests.py` | Optional human-readable totals | Forms + additional CSV | `output/reports/FundingRequest*.md` |

```bash
python scripts/rename_additional_funding_by_sabo.py
python scripts/extract_additional_funding_requests.py
python scripts/join_form_submissions.py
python scripts/summarize_funding_requests.py   # optional
```

Also keep up to date (manual / generated as needed):

- `input_data/rusa_category_by_sabo.json` — maps SABO → RUSA category folder (`faith`, `academic`, …)
- `Capsheet Template.xlsx` — layout + formulas (don’t delete SUPPLEMENTAL / totals block)
- `output/capsheet_json_mappings.json` — JSON field → Excel cell map for filling club sheets

---

## 1. Build club JSON (every time request data changes)

| Script | What it does |
|--------|----------------|
| `scripts/create_club_request_json.py` | One standardized JSON per club under `output/json/{council}/[category/]{sabo}.json` |

```bash
python scripts/create_club_request_json.py --all
# or one club:
python scripts/create_club_request_json.py --sabo 1234
```

**Library:** `aggregation.py` rolls those JSONs up for pool/cap math.

---

## 2. Set pools & caps (every time you change split policy)

1. Edit **`input_data/subpool_splits.json`**:
   - `total_pool` — semester budget  
   - `om_pool` — locked OM dollars (optional; if set, only programs are blended)  
   - `board_shares` — target % among program pools (and OM if unlocked)  
   - `blend_weight` — `0` = pure request $ share, `1` = pure board targets  

2. Run:

```bash
python scripts/compute_supplemental.py
```

**What this writes**

| Output | Purpose |
|--------|---------|
| `output/supplemental_output.xlsx` | Flat list of all supplemental variables |
| `output/pool_split_explanation.pdf` | Short PDF explaining demand vs board vs final |
| `Capsheet Template.xlsx` → `SUPPLEMENTAL` | Source of truth for new workbooks |
| `output/final/*.xlsx` → `SUPPLEMENTAL` | **Patches existing category books** (club sheets untouched) |

**Library:** `supplemental.py` (demand shares, blend, caps, cut-ratio helper, Excel writers).

**Do not** remake finals just to change pools — `compute_supplemental.py` is enough.

---

## 3. Build board workbooks (when JSON or template layout changes)

| Script | What it does |
|--------|----------------|
| `scripts/create_final_capsheets.py` | One workbook per council/category; copies `TEMPLATE` per club; fills requests; wires `MASTER` formulas |

```bash
python scripts/create_final_capsheets.py
python scripts/create_final_capsheets.py --only RUSA.Faith   # one book
```

**Outputs:** `output/final/EGC.xlsx`, `RUSA.Faith.xlsx`, …  

Each file contains: `MASTER`, blank `TEMPLATE`, `SUPPLEMENTAL`, `IMPACT`, plus one sheet per club (name ≤20 chars, spaces removed).

**Warning:** Re-running this **rebuilds** club sheets from JSON and will wipe board FUND?/score edits. Prefer `compute_supplemental.py` for pool/cap-only changes.

Optional single-club debug workbook:

```bash
python scripts/create_club_capsheet.py --club 1234
```

---

## 4. Ultimate master rollup

| Script | What it does |
|--------|----------------|
| `scripts/create_ultimate_master.py` | One sheet of all clubs with cross-workbook formulas into category files |

```bash
python scripts/create_ultimate_master.py
```

**Output:** `output/final/UltimateMaster.xlsx`  

Columns: ORG NAME | SABO | OM REQUESTED | OM FUNDED | PROGRAM REQUESTED | PROGRAM FUNDED  

Open it **from `output/final/`** and enable Excel external links. Re-run after adding clubs or renaming sheets.

---

## 5. End-of-process cut ratios (after FUND? decisions)

Board sets `FUND?` on club sheets, Excel calculates, files are **saved and closed**.

| Script | What it does |
|--------|----------------|
| `scripts/update_cut_ratios.py` | Sums pre-cut allocated (`B155` OM, `B159` capital, `B163` events, `B167` travel, `B171` media) across all clubs; sets shared cut ratios so post-cut ≤ pool |

```bash
python scripts/update_cut_ratios.py --dry-run   # preview
python scripts/update_cut_ratios.py             # write everywhere
```

Rules:

- `cut = 1.0` if funded ≤ pool  
- else `cut = pool / funded` (never scales up)  
- Same ratios written to every category workbook + Capsheet Template  
- Media uses `cut_ratio_publications`  

If Excel never calculated/saved, the script errors and tells you to open/save first (`--allow-uncached` treats missing as $0 — usually wrong).

Then refresh the ultimate master if you want live funded numbers there:

```bash
python scripts/create_ultimate_master.py
```

---

## Script cheat sheet

| Script | Frequency | Remakes club sheets? |
|--------|-----------|----------------------|
| `rename_additional_funding_by_sabo.py` | Rare | No |
| `extract_additional_funding_requests.py` | When add’l forms change | No |
| `join_form_submissions.py` | When forms change | No |
| `summarize_funding_requests.py` | Optional reports | No |
| `create_club_request_json.py` | When request data changes | No (JSON only) |
| `compute_supplemental.py` | When pools/caps change | No (SUPPLEMENTAL only) |
| `create_final_capsheets.py` | New semester / template / JSON layout | **Yes** |
| `create_club_capsheet.py` | Debug one club | N/A (own file) |
| `create_ultimate_master.py` | After finals exist / sheet renames | No |
| `update_cut_ratios.py` | After funding decisions saved | No (cut ratios only) |

---

## Important folders

### `input_data/`

| File / folder | Notes |
|---------------|--------|
| `FormSubmissions.csv` | Primary form export |
| `FormSubmissionsExcel.xlsx` | Optional Excel export of forms |
| `FormSubmissionsWithAdditionalFunding.csv` | Joined working file for JSON build |
| `AdditionalFundingRequests/` | Raw + extracted additional forms |
| `subpool_splits.json` | Pool policy (edit often) |
| `rusa_category_by_sabo.json` | RUSA category routing |

### `output/`

| Path | Regenerable? |
|------|----------------|
| `json/` | Yes — from `create_club_request_json.py` |
| `final/` | Yes — from `create_final_capsheets.py` (careful: wipes edits) |
| `supplemental_output.xlsx` | Yes |
| `pool_split_explanation.pdf` | Yes |
| `reports/` | Yes — summaries |
| `capsheet_json_mappings.json` | Treated as config; edit carefully |

---

## Common workflows

### “I only want to change pool splits”

1. Edit `input_data/subpool_splits.json`  
2. `python scripts/compute_supplemental.py`  
3. Reopen any open Excel files (Excel won’t auto-reload openpyxl saves)

### “New club JSON / new requests”

1. Update joined CSV if needed (`join_form_submissions.py`)  
2. `python scripts/create_club_request_json.py --all`  
3. `python scripts/compute_supplemental.py`  
4. `python scripts/create_final_capsheets.py` ← rebuilds boards  
5. `python scripts/create_ultimate_master.py`

### “Board finished funding”

1. Ensure all `output/final/*.xlsx` saved & closed  
2. `python scripts/update_cut_ratios.py`  
3. `python scripts/create_ultimate_master.py`

---

## Excel tips

- **Close workbooks** before running Python writers; Excel lock files (`~$…`) block updates and can overwrite patches when you save later.  
- Club FUNDED formulas reference `SUPPLEMENTAL!…` in the **same** workbook — patching SUPPLEMENTAL is enough for pool/cap changes.  
- `MASTER` in each category book uses formulas into club sheets; it updates live when FUND? changes.  
- `UltimateMaster.xlsx` uses **external** links to those category files.
