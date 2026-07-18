# Configuration reference

## `input_data/subpool_splits.json`

Controls how the semester budget is split.

```json
{
  "total_pool": 956000.0,
  "om_pool": 296072.95,
  "blend_weight": 0.75,
  "board_shares": {
    "event_programming": 0.508115,
    "travel": 0.2597,
    "capital": 0.212185,
    "publications": 0.02
  }
}
```

| Field | Meaning |
|-------|---------|
| `total_pool` | Full semester allocation dollars |
| `om_pool` | If set, OM is **locked** at this amount; remaining dollars are the programs pool |
| `board_shares` | Policy targets (renormalized among the keys used). When OM is locked, only the four program keys matter |
| `blend_weight` | `final = (1 − w) × demand + w × board`. `0` = request volume only; `1` = board only |

After edits:

```bash
python scripts/compute_supplemental.py
```

That refreshes caps as well as pools (all SUPPLEMENTAL rows).

## `Capsheet Template.xlsx`

| Sheet | Role |
|-------|------|
| `TEMPLATE` | Blank club layout; formulas for FUNDED / totals |
| `MASTER` | Per-org summary slots (filled with formulas by `create_final_capsheets.py`) |
| `SUPPLEMENTAL` | Named constants in column A, values in B — do not rename rows carelessly |
| `IMPACT` | Impact scoring reference |

Club sheet totals used elsewhere:

| Cell | Meaning |
|------|---------|
| `B154` | OM requested |
| `B155` | OM allocated (pre-cut) |
| `B156` | OM allocated × OM cut |
| `B159` / `B160` | Capital pre-cut / × cut |
| `B163` / `B164` | Events pre-cut / × cut |
| `B167` / `B168` | Travel pre-cut / × cut |
| `B171` / `B172` | Media pre-cut / × publications cut |
| `B174` / `B175` | Program requested / program allocated (after cuts) |

## `output/capsheet_json_mappings.json`

Maps club JSON paths → Excel cells for `create_final_capsheets.py` / `create_club_capsheet.py`. Change only when the template layout changes.

## `input_data/rusa_category_by_sabo.json`

`{ "1234": "faith", ... }` → `output/json/rusa/faith/1234.json` and workbook `RUSA.Faith.xlsx`.
