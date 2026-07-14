#!/usr/bin/env python3
"""
extract.py — CLI entry point for the ClinicalTrials.gov Data Extraction Tool.

Usage
-----
python extract.py --csv my_studies.csv
python extract.py --csv my_studies.csv --output-format excel
python extract.py --csv my_studies.csv \\
    --characteristics "BMI" "eGFR" "HbA1c" \\
    --ae-terms "Renal Cell Carcinoma" "Renal Cancer"
"""

from __future__ import annotations
import argparse
import json
import logging
import sys
import time
from datetime import datetime
from pathlib import Path

from src.api_client import ClinicalTrialsClient, APIError
from src.extractors import (
    extract_study_description,
    extract_participant_flow,
    extract_baseline_demographics,
    extract_baseline_characteristics,
    extract_outcome_measures,
    extract_adverse_events,
)
from src.writer import write_outputs

# ---------------------------------------------------------------------------
# Paths
# ---------------------------------------------------------------------------
ROOT = Path(__file__).parent
INPUTS_DIR = ROOT / "Inputs"
OUTPUTS_DIR = ROOT / "Outputs"
LOGS_DIR = ROOT / "logs"
DEFAULT_CONFIG = ROOT / "config.json"


# ---------------------------------------------------------------------------
# Logging setup
# ---------------------------------------------------------------------------

def setup_logging(log_path: Path) -> None:
    log_path.parent.mkdir(parents=True, exist_ok=True)
    logging.basicConfig(
        level=logging.INFO,
        format="%(asctime)s  %(levelname)-8s  %(message)s",
        datefmt="%Y-%m-%d %H:%M:%S",
        handlers=[
            logging.FileHandler(log_path, encoding="utf-8"),
            logging.StreamHandler(sys.stdout),
        ],
    )


# ---------------------------------------------------------------------------
# Config loading
# ---------------------------------------------------------------------------

def load_config(config_path: Path) -> dict:
    if not config_path.exists():
        return {}
    with open(config_path, encoding="utf-8") as fh:
        return json.load(fh)


# ---------------------------------------------------------------------------
# NCT ID loading from CSV
# ---------------------------------------------------------------------------

def load_nct_ids(csv_path: Path) -> list[str]:
    """
    Read NCT IDs from the 'NCT Number' column of a CSV file.
    Skips blank rows and strips whitespace.
    """
    import csv

    if not csv_path.exists():
        raise FileNotFoundError(
            f"Input CSV not found: {csv_path}\n"
            f"Please place your CSV file in the '{INPUTS_DIR.name}/' folder."
        )

    nct_ids: list[str] = []
    with open(csv_path, newline="", encoding="utf-8-sig") as fh:
        reader = csv.DictReader(fh)

        # Normalise header names (strip whitespace, case-insensitive match)
        if reader.fieldnames is None:
            raise ValueError(f"CSV file appears to be empty: {csv_path}")

        col_map = {name.strip().lower(): name for name in reader.fieldnames}
        nct_col = col_map.get("nct number")

        if nct_col is None:
            available = ", ".join(f'"{n}"' for n in reader.fieldnames)
            raise ValueError(
                f"Column 'NCT Number' not found in {csv_path.name}.\n"
                f"Available columns: {available}"
            )

        for row in reader:
            val = (row.get(nct_col) or "").strip()
            if val:
                nct_ids.append(val)

    return nct_ids


# ---------------------------------------------------------------------------
# Core pipeline: process a single study
# ---------------------------------------------------------------------------

def process_study(
    nct_id: str,
    client: ClinicalTrialsClient,
    characteristics: list[str],
    ae_terms: list[str],
) -> tuple[dict, dict]:
    """
    Fetch and extract all data for one NCT ID.

    Returns (record_dict, log_dict).
    """
    log_entry: dict = {
        "nctId": nct_id,
        "fetchStatus": "pending",
        "hasResults": None,
        "httpStatus": None,
        "notes": [],
    }

    try:
        study = client.fetch_study(nct_id)
    except APIError as exc:
        log_entry["fetchStatus"] = "FAILED"
        log_entry["notes"] = str(exc)
        logging.warning("FAILED  %s: %s", nct_id, exc)
        return _empty_record(nct_id), log_entry

    has_results: bool = study.get("hasResults", False)
    results_section: dict | None = study.get("resultsSection") if has_results else None

    log_entry["fetchStatus"] = "OK"
    log_entry["hasResults"] = has_results
    notes: list[str] = []

    if not has_results:
        notes.append("No results posted to registry.")

    # --- Extract all sections ---
    proto = study.get("protocolSection", {})

    study_description = extract_study_description(study)

    flow = extract_participant_flow(results_section)
    _check_missing(flow, "nRandomised", nct_id, "nRandomised", notes)

    demographics = extract_baseline_demographics(results_section)
    _check_missing(demographics, "ageMean", nct_id, "age mean", notes)

    char_rows = extract_baseline_characteristics(results_section, characteristics)
    for c in characteristics:
        matched = [r for r in char_rows if r.get("searchTerm") == c
                   and r.get("matchedTitle") not in (None, "Not found in baseline measures",
                                                      "Not reported (no results posted)")]
        if not matched:
            notes.append(f"Characteristic '{c}' not found.")

    outcomes = extract_outcome_measures(results_section)
    ae_rows = extract_adverse_events(results_section, ae_terms)

    for t in ae_terms:
        zero = all(
            r.get("matchedTerm") in ("0 matched events", "Not reported (no results posted)")
            for r in ae_rows if r.get("searchTerm") == t
        )
        if zero:
            notes.append(f"AE term '{t}' not matched in serious events.")

    log_entry["notes"] = "; ".join(notes) if notes else "OK"

    record = {
        "nctId": nct_id,
        "hasResults": has_results,
        "studyDescription": study_description,
        "participantFlow": flow,
        "baselineDemographics": demographics,
        "baselineCharacteristics": char_rows,
        "outcomeMeasures": outcomes,
        "adverseEvents": ae_rows,
    }

    return record, log_entry


def _check_missing(
    rows: list[dict], field: str, nct_id: str, label: str, notes: list[str]
) -> None:
    if all(r.get(field) is None for r in rows):
        notes.append(f"No data for '{label}'.")


def _empty_record(nct_id: str) -> dict:
    return {
        "nctId": nct_id,
        "hasResults": None,
        "studyDescription": {},
        "participantFlow": [],
        "baselineDemographics": [],
        "baselineCharacteristics": [],
        "outcomeMeasures": [],
        "adverseEvents": [],
    }


# ---------------------------------------------------------------------------
# CLI argument parsing
# ---------------------------------------------------------------------------

def parse_args(config: dict) -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        prog="extract.py",
        description="Extract study data from ClinicalTrials.gov for a list of NCT IDs.",
        formatter_class=argparse.RawDescriptionHelpFormatter,
    )

    parser.add_argument(
        "--csv",
        required=True,
        metavar="FILENAME",
        help="CSV filename inside the Inputs/ folder (must have 'NCT Number' column).",
    )
    parser.add_argument(
        "--characteristics",
        nargs="+",
        metavar="TERM",
        default=config.get("characteristics", []),
        help="Baseline characteristic terms to search (space-separated, quoted if multi-word).",
    )
    parser.add_argument(
        "--ae-terms",
        nargs="+",
        metavar="TERM",
        default=config.get("adverse_event_terms", []),
        help="Adverse event terms to search (space-separated, quoted if multi-word).",
    )
    parser.add_argument(
        "--output-format",
        choices=["excel", "json", "both"],
        default=config.get("output_format", "both"),
        help="Output format: excel, json, or both (default: both).",
    )
    parser.add_argument(
        "--config",
        default=str(DEFAULT_CONFIG),
        metavar="PATH",
        help=f"Path to config JSON file (default: {DEFAULT_CONFIG}).",
    )

    return parser.parse_args()


# ---------------------------------------------------------------------------
# Main
# ---------------------------------------------------------------------------

def main() -> None:
    # Load config first so it provides defaults to argparse
    config_path = Path(
        # Peek at sys.argv for --config before full parse
        next(
            (sys.argv[i + 1] for i, a in enumerate(sys.argv) if a == "--config"),
            str(DEFAULT_CONFIG),
        )
    )
    config = load_config(config_path)

    args = parse_args(config)

    # --- Timestamped run directory ---
    run_ts = datetime.now().strftime("%Y%m%d_%H%M%S")
    run_output_dir = OUTPUTS_DIR / f"run_{run_ts}"
    log_file = LOGS_DIR / f"run_{run_ts}.log"

    setup_logging(log_file)
    logger = logging.getLogger(__name__)

    logger.info("=" * 60)
    logger.info("ClinicalTrials.gov Extractor — run %s", run_ts)
    logger.info("=" * 60)

    # --- Load NCT IDs ---
    csv_path = INPUTS_DIR / args.csv
    try:
        nct_ids = load_nct_ids(csv_path)
    except (FileNotFoundError, ValueError) as exc:
        logger.error("%s", exc)
        sys.exit(1)

    if not nct_ids:
        logger.error("No NCT IDs found in %s. Exiting.", csv_path)
        sys.exit(1)

    logger.info("Loaded %d NCT IDs from %s", len(nct_ids), csv_path.name)
    logger.info("Characteristics to search: %s", args.characteristics)
    logger.info("AE terms to search: %d terms", len(args.ae_terms))
    logger.info("Output format: %s", args.output_format)
    logger.info("Output directory: %s", run_output_dir)

    # --- Validate user inputs ---
    if not args.characteristics:
        logger.warning(
            "No characteristics specified. Baseline characteristics sheet will be empty. "
            "Set them in config.json or via --characteristics."
        )
    if not args.ae_terms:
        logger.warning(
            "No AE terms specified. Adverse events sheet will be empty. "
            "Set them in config.json or via --ae-terms."
        )

    # --- Initialise client ---
    delay = config.get("request_delay_seconds", 0.6)
    client = ClinicalTrialsClient(delay=delay)

    # --- Process studies ---
    records: list[dict] = []
    extraction_log: list[dict] = []
    n = len(nct_ids)

    for i, nct_id in enumerate(nct_ids, start=1):
        logger.info("[%d/%d] Processing %s …", i, n, nct_id)
        record, log_entry = process_study(
            nct_id, client, args.characteristics, args.ae_terms
        )
        records.append(record)
        extraction_log.append(log_entry)

    # --- Write outputs ---
    ok = sum(1 for e in extraction_log if e["fetchStatus"] == "OK")
    failed = n - ok
    logger.info("-" * 60)
    logger.info("Fetch summary: %d OK, %d FAILED out of %d studies.", ok, failed, n)
    logger.info("Writing outputs to %s …", run_output_dir)

    write_outputs(records, extraction_log, run_output_dir, args.output_format)

    logger.info("Done. Run log saved to %s", log_file)
    logger.info("=" * 60)


if __name__ == "__main__":
    main()
