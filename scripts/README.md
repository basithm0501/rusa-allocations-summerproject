# Scripts

Run from the project root with the venv active:

```bash
source .venv/bin/activate
python scripts/<name>.py --help
```

See **[../docs/PIPELINE.md](../docs/PIPELINE.md)** for order and when to re-run.

| Script | One-liner |
|--------|-----------|
| `rename_additional_funding_by_sabo.py` | Rename add’l funding files to SABO |
| `extract_additional_funding_requests.py` | Parse add’l forms → CSV |
| `join_form_submissions.py` | Join main form + add’l on SABO |
| `summarize_funding_requests.py` | Markdown reports → `output/reports/` |
| `create_club_request_json.py` | Build `output/json/**` |
| `compute_supplemental.py` | Pools/caps → template + finals SUPPLEMENTAL |
| `create_final_capsheets.py` | Build `output/final/*.xlsx` |
| `create_club_capsheet.py` | One-off single-club workbook |
| `create_ultimate_master.py` | All-clubs formula rollup |
| `streamlit_supplemental_explorer.py` | Interactive pool/cap explorer (copy-paste into SUPPLEMENTAL) |
| `update_cut_ratios.py` | Shared cut ratios after FUND? |
