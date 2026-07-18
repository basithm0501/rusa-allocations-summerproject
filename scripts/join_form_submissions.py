#!/usr/bin/env python3
"""Join FormSubmissions with AdditionalFundingRequests on SABO number."""

from __future__ import annotations

import argparse
import re
from pathlib import Path

import pandas as pd

PROJECT_ROOT = Path(__file__).resolve().parents[1]
FORM_SUBMISSIONS = PROJECT_ROOT / "input_data" / "FormSubmissions.csv"
ADDITIONAL_FUNDING = (
    PROJECT_ROOT / "input_data" / "AdditionalFundingRequests" / "AdditionalFundingRequests.csv"
)
OUTPUT = PROJECT_ROOT / "input_data" / "FormSubmissionsWithAdditionalFunding.csv"

SABO_COL = (
    "SABO Account Number (Provisional Organizations will fill out a separate form "
    "that will be sent out directly)"
)
ADDITIONAL_SABO_COL = "Additional Funding Request SABO"


def normalize_sabo(val) -> str | None:
    if pd.isna(val):
        return None
    text = str(val).strip()
    if not text or text.lower() == "nan":
        return None
    match = re.search(r"(\d+)", text)
    return str(int(match.group(1))) if match else None


def join_submissions(
    forms_path: Path = FORM_SUBMISSIONS,
    additional_path: Path = ADDITIONAL_FUNDING,
    output_path: Path = OUTPUT,
) -> pd.DataFrame:
    title_line = forms_path.read_text(encoding="utf-8-sig").splitlines()[0]

    forms = pd.read_csv(forms_path, skiprows=1, low_memory=False)
    additional = pd.read_csv(additional_path, low_memory=False)

    forms["_join_sabo"] = forms[SABO_COL].map(normalize_sabo)
    additional["_join_sabo"] = additional["SABO"].map(normalize_sabo)

    additional = additional.rename(columns={"SABO": ADDITIONAL_SABO_COL})
    addl_cols = [ADDITIONAL_SABO_COL] + [
        c for c in additional.columns if c not in {ADDITIONAL_SABO_COL, "_join_sabo"}
    ]
    additional = additional[["_join_sabo", *addl_cols]]

    merged = forms.merge(additional, on="_join_sabo", how="left")
    merged = merged.drop(columns=["_join_sabo"])

    if ADDITIONAL_SABO_COL in merged.columns:
        merged[ADDITIONAL_SABO_COL] = merged[ADDITIONAL_SABO_COL].apply(
            lambda x: str(int(x)) if pd.notna(x) else pd.NA
        )

    output_path.parent.mkdir(parents=True, exist_ok=True)
    with output_path.open("w", encoding="utf-8", newline="") as handle:
        handle.write(f"{title_line}\n\n")
        merged.to_csv(handle, index=False)

    matched = merged[ADDITIONAL_SABO_COL].notna().sum()
    print(f"Wrote {len(merged)} rows to {output_path}")
    print(f"  Form submission columns: {len(forms.columns) - 1}")
    print(f"  Additional funding columns appended: {len(addl_cols)}")
    print(f"  Rows with additional funding data: {matched}")

    unmatched_addl = set(additional["_join_sabo"].dropna()) - set(forms["_join_sabo"].dropna())
    if unmatched_addl:
        print(f"  Additional funding SABOs not in form submissions: {sorted(unmatched_addl)}")

    return merged


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--forms", type=Path, default=FORM_SUBMISSIONS)
    parser.add_argument("--additional", type=Path, default=ADDITIONAL_FUNDING)
    parser.add_argument("--output", type=Path, default=OUTPUT)
    args = parser.parse_args()
    join_submissions(args.forms, args.additional, args.output)


if __name__ == "__main__":
    main()
