#!/usr/bin/env python3
"""
summarize_results.py — Produces a one-row-per-study summary from an extraction run.

Only studies with at least one adverse event of interest are included.
Groups are pooled into:
  - Intervention : contains any drug / alt-name from the drug reference file
                   AND does NOT contain "placebo"
  - Placebo      : contains "placebo" AND does NOT contain any known drug name
  - Other        : everything else (reported in a separate column)

Usage
-----
python summarize_results.py <run_subfolder> <drug_reference_csv>

Examples
--------
python summarize_results.py run_20260619_135835 sglt2_summary.csv
"""

from __future__ import annotations
import argparse
import logging
import re
import sys
from pathlib import Path

import pandas as pd

# ---------------------------------------------------------------------------
# Paths
# ---------------------------------------------------------------------------
ROOT = Path(__file__).parent
OUTPUTS_DIR = ROOT / "Outputs"
INPUTS_DIR = ROOT / "Inputs"

# ---------------------------------------------------------------------------
# Helpers
# ---------------------------------------------------------------------------

def _norm(text: str) -> str:
    """Lowercase, collapse whitespace, strip punctuation for substring matching."""
    text = str(text).lower()
    text = re.sub(r"[^\w\s]", " ", text)
    return re.sub(r"\s+", " ", text).strip()


def _contains_any(text: str, terms: list[str]) -> bool:
    t = _norm(text)
    return any(_norm(term) in t for term in terms if term)


def _contains_placebo(text: str) -> bool:
    return "placebo" in _norm(text)


def _safe_int(val) -> int | None:
    try:
        v = int(val)
        return v if v >= 0 else None
    except (TypeError, ValueError):
        return None


def _fmt_int(val) -> str:
    return str(val) if val is not None else ""


# ---------------------------------------------------------------------------
# Drug reference loading
# ---------------------------------------------------------------------------

def load_drug_reference(csv_path: Path) -> list[dict]:
    """
    Load drug reference CSV.  Expected columns: Drug, Alternative names.
    Returns a list of dicts:
      [{"drug": "Empagliflozin", "all_names": ["empagliflozin","jardiance","synjardy",...]}, ...]
    """
    df = pd.read_csv(csv_path, encoding="utf-8-sig")
    # Normalise column names
    df.columns = [c.strip() for c in df.columns]

    # Find Drug and Alternative names columns case-insensitively
    col_map = {c.lower(): c for c in df.columns}
    drug_col = col_map.get("drug")
    alt_col = col_map.get("alternative names")

    if not drug_col:
        raise ValueError(f"Column 'Drug' not found in {csv_path.name}. "
                         f"Found: {list(df.columns)}")

    entries = []
    for _, row in df.iterrows():
        drug_name = str(row[drug_col]).strip()
        if not drug_name or drug_name.lower() == "nan":
            continue
        alt_raw = str(row[alt_col]).strip() if alt_col and str(row.get(alt_col, "")) != "nan" else ""
        alt_names = [a.strip() for a in alt_raw.split(",") if a.strip()]
        all_names = [drug_name] + alt_names
        entries.append({
            "drug": drug_name,
            "all_names": all_names,
        })
    return entries


# ---------------------------------------------------------------------------
# Group classification
# ---------------------------------------------------------------------------

def classify_group(
    group_title: str,
    drug_entries: list[dict],
) -> tuple[str | None, str | None]:
    """
    Classify a group title.

    Returns (drug_canonical_name | None, category)
      category: "intervention" | "placebo" | "other"

    Rules:
    - intervention : matches any drug name AND does NOT contain "placebo"
    - placebo      : contains "placebo" AND does NOT match any drug name
    - other        : everything else (non-drug, non-placebo; e.g. active comparators,
                     combination groups where no listed drug is present)

    Note: combo groups (e.g. "Empagliflozin + MEDI3506") are classified as
    "intervention" for the matched drug. Groups like "MEDI3506 only" that
    contain no known drug name are "other".
    """
    has_placebo = _contains_placebo(group_title)

    matched_drugs = []
    for entry in drug_entries:
        if _contains_any(group_title, entry["all_names"]):
            matched_drugs.append(entry["drug"])

    if matched_drugs and not has_placebo:
        # Use first matched drug (alphabetically stable)
        return matched_drugs[0], "intervention"

    if has_placebo and not matched_drugs:
        return None, "placebo"

    if has_placebo and matched_drugs:
        # e.g. "Placebo matching dapagliflozin" — still a placebo group
        return None, "placebo"

    # No drug, no placebo → other
    return None, "other"


# ---------------------------------------------------------------------------
# Core summarisation
# ---------------------------------------------------------------------------

def summarise(
    results_path: Path,
    drug_entries: list[dict],
) -> pd.DataFrame:
    """
    Read results.xlsx and produce the one-row-per-study summary DataFrame.
    """
    xl = pd.ExcelFile(results_path)
    desc_df = xl.parse("Study_Description")
    flow_df = xl.parse("Participant_Flow")
    ae_df = xl.parse("Adverse_Events")

    # ---- Step 1: find studies with ≥1 real AE --------------------------------
    ae_hit = ae_df[
        ae_df["numAffected"].notna() & (ae_df["numAffected"] > 0)
    ]
    hit_ncts = ae_hit["nctId"].unique()
    if len(hit_ncts) == 0:
        logging.warning("No studies with adverse events found. Summary will be empty.")

    # ---- Step 2: build per-study rows ----------------------------------------
    rows = []

    for nct_id in hit_ncts:
        # --- Basic descriptors ---
        desc_row = desc_df[desc_df["nctId"] == nct_id]
        if desc_row.empty:
            logging.warning("%s: not found in Study_Description sheet — skipping.", nct_id)
            continue
        desc_row = desc_row.iloc[0]

        start_year = _extract_year(str(desc_row.get("startDate", "")))
        end_year = _extract_year(str(desc_row.get("completionDate", "")))
        sponsor = str(desc_row.get("leadSponsorName", "") or "")

        # --- Participant flow for this study ---
        flow = flow_df[flow_df["nctId"] == nct_id].copy()

        # Add classification columns
        flow["drug_matched"] = None
        flow["category"] = None
        for idx, frow in flow.iterrows():
            drug_match, cat = classify_group(str(frow["groupTitle"] or ""), drug_entries)
            flow.at[idx, "drug_matched"] = drug_match
            flow.at[idx, "category"] = cat

        # --- Total randomised / lost to follow-up (across ALL groups) ---
        total_randomised = _safe_sum(flow["nRandomised"])
        total_ltfu = _safe_sum(flow["nLostToFollowUp"])

        # --- Intervention groups ---
        intervention = flow[flow["category"] == "intervention"]
        # Determine the canonical drug name for this study
        # (take most common matched drug; for multi-drug studies use all)
        drug_names_in_study = [d for d in intervention["drug_matched"].dropna().unique() if d]
        canonical_drug = ", ".join(sorted(set(drug_names_in_study))) if drug_names_in_study else ""

        int_titles = intervention["groupTitle"].dropna().tolist()
        int_n = _safe_sum(intervention["nRandomised"])
        int_ltfu = _safe_sum(intervention["nLostToFollowUp"])

        # --- Placebo groups ---
        placebo = flow[flow["category"] == "placebo"]
        plac_titles = placebo["groupTitle"].dropna().tolist()
        plac_n = _safe_sum(placebo["nRandomised"])
        plac_ltfu = _safe_sum(placebo["nLostToFollowUp"])

        # --- Other groups ---
        other = flow[flow["category"] == "other"]
        other_titles = other["groupTitle"].dropna().tolist()

        # --- AE counts for this study ---
        ae_study = ae_hit[ae_hit["nctId"] == nct_id].copy()

        # Add classification to AE groups using the same group titles
        ae_study = ae_study.copy()
        ae_study["category"] = ae_study["groupTitle"].apply(
            lambda t: classify_group(str(t or ""), drug_entries)[1]
        )

        # Pool unique events per group: count each (groupId, matchedTerm) pair once
        # to avoid double-counting when multiple searchTerms match the same real event
        ae_deduped = (
            ae_study[ae_study["numAffected"] > 0]
            .drop_duplicates(subset=["groupId", "matchedTerm"])
        )

        total_events = _safe_int(ae_deduped["numAffected"].sum()) if not ae_deduped.empty else 0
        int_events = _safe_int(
            ae_deduped[ae_deduped["category"] == "intervention"]["numAffected"].sum()
        ) if not ae_deduped.empty else 0
        plac_events = _safe_int(
            ae_deduped[ae_deduped["category"] == "placebo"]["numAffected"].sum()
        ) if not ae_deduped.empty else 0

        rows.append({
            "Study identifier": nct_id,
            "Start year": start_year,
            "End year": end_year,
            "Sponsor": sponsor,
            "Total randomized": _fmt_int(total_randomised),
            "Total lost to follow-up": _fmt_int(total_ltfu),
            "Intervention": canonical_drug,
            "Intervention terms": " | ".join(int_titles),
            "Total in intervention": _fmt_int(int_n),
            "Lost to follow-up in intervention": _fmt_int(int_ltfu),
            "Placebo terms": " | ".join(plac_titles),
            "Total in placebo": _fmt_int(plac_n),
            "Lost to follow-up in placebo": _fmt_int(plac_ltfu),
            "Total events (AE of interest)": _fmt_int(total_events),
            "Events in intervention": _fmt_int(int_events),
            "Events in placebo": _fmt_int(plac_events),
            "Not included groups": " | ".join(other_titles),
        })

    return pd.DataFrame(rows)


# ---------------------------------------------------------------------------
# Small utilities
# ---------------------------------------------------------------------------

def _extract_year(date_str: str) -> str:
    """Extract 4-digit year from any date string format."""
    m = re.search(r"\b(19|20)\d{2}\b", date_str)
    return m.group(0) if m else ""


def _safe_sum(series: pd.Series) -> int | None:
    """Sum a series, ignoring NaN. Returns None if all values are NaN."""
    valid = series.dropna()
    if valid.empty:
        return None
    return int(valid.sum())


# ---------------------------------------------------------------------------
# CLI
# ---------------------------------------------------------------------------

def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        prog="summarize_results.py",
        description=(
            "Summarise ClinicalTrials extraction results into one row per study.\n"
            "Only studies with ≥1 adverse event of interest are included.\n\n"
            "Example:\n"
            "  python summarize_results.py run_20260619_135835 sglt2_summary.csv"
        ),
        formatter_class=argparse.RawDescriptionHelpFormatter,
    )
    parser.add_argument(
        "run_folder",
        metavar="RUN_FOLDER",
        help="Subfolder name under Outputs/ containing results.xlsx "
             "(e.g. run_20260619_135835)",
    )
    parser.add_argument(
        "drug_csv",
        metavar="DRUG_CSV",
        help="Drug reference CSV filename in Inputs/ "
             "(e.g. sglt2_summary.csv). "
             "Must have columns 'Drug' and 'Alternative names'.",
    )
    parser.add_argument(
        "--output",
        metavar="FILENAME",
        default=None,
        help="Output filename (default: summary_<run_folder>.xlsx written "
             "into the same run folder).",
    )
    return parser.parse_args()


def main() -> None:
    logging.basicConfig(
        level=logging.INFO,
        format="%(asctime)s  %(levelname)-8s  %(message)s",
        datefmt="%Y-%m-%d %H:%M:%S",
        handlers=[logging.StreamHandler(sys.stdout)],
    )

    args = parse_args()

    # --- Resolve paths ---
    results_path = OUTPUTS_DIR / args.run_folder / "results.xlsx"
    drug_path = INPUTS_DIR / args.drug_csv

    if not results_path.exists():
        logging.error(
            "results.xlsx not found at: %s\n"
            "Make sure the run folder name is correct and the file exists.",
            results_path,
        )
        sys.exit(1)

    if not drug_path.exists():
        logging.error(
            "Drug reference CSV not found at: %s\n"
            "Make sure the file is placed in the Inputs/ folder.",
            drug_path,
        )
        sys.exit(1)

    # --- Load drug reference ---
    logging.info("Loading drug reference: %s", drug_path.name)
    drug_entries = load_drug_reference(drug_path)
    all_drug_names = [n for e in drug_entries for n in e["all_names"]]
    logging.info(
        "  %d drugs loaded (%d names/aliases total)",
        len(drug_entries), len(all_drug_names),
    )
    for e in drug_entries:
        logging.info("  • %-20s → %s", e["drug"], ", ".join(e["all_names"][1:]) or "(no aliases)")

    # --- Summarise ---
    logging.info("Reading: %s", results_path)
    summary_df = summarise(results_path, drug_entries)
    logging.info("Studies with ≥1 AE of interest: %d", len(summary_df))

    if summary_df.empty:
        logging.warning("No qualifying studies found. Output file will contain headers only.")

    # --- Write output ---
    out_name = args.output or f"summary_{args.run_folder}.xlsx"
    out_path = OUTPUTS_DIR / args.run_folder / out_name

    with pd.ExcelWriter(out_path, engine="openpyxl") as writer:
        summary_df.to_excel(writer, sheet_name="Summary", index=False)
        # Auto-size columns
        ws = writer.sheets["Summary"]
        ws.freeze_panes = "A2"
        for col_idx, col_name in enumerate(summary_df.columns, start=1):
            max_len = max(
                len(col_name),
                summary_df[col_name].astype(str).str.len().max() if not summary_df.empty else 0,
            )
            letter = _col_letter(col_idx)
            ws.column_dimensions[letter].width = min(max_len + 2, 80)

    logging.info("Summary written → %s", out_path)
    logging.info("Done.")


def _col_letter(n: int) -> str:
    result = ""
    while n:
        n, rem = divmod(n - 1, 26)
        result = chr(65 + rem) + result
    return result


if __name__ == "__main__":
    main()
