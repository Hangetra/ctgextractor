"""
writer.py — Output writers for Excel (.xlsx) and JSON formats.
"""

from __future__ import annotations
import json
import logging
from pathlib import Path
from typing import Any

import pandas as pd

logger = logging.getLogger(__name__)

# Column headers for each Excel sheet
DESCRIPTION_COLS = [
    "nctId", "nctIdAliases", "overallStatus", "lastKnownStatus",
    "startDate", "completionDate", "leadSponsorName",
    "armGroupsSummary", "maskingDescription",
]

FLOW_COLS = [
    "nctId", "groupId", "groupTitle", "nRandomised", "nLostToFollowUp",
]

DEMOGRAPHICS_COLS = [
    "nctId", "groupId", "groupTitle", "classLabel",
    "ageMean", "ageSD", "ageDenomN",
    "nFemale", "nMale", "nTotal", "pctFemale", "pctMale",
]

CHARACTERISTICS_COLS = [
    "nctId", "searchTerm", "matchedTitle", "groupId", "groupTitle",
    "classLabel", "paramType", "mean", "sd", "denomN", "unit",
]

OUTCOMES_COLS = [
    "nctId", "outcomeType", "outcomeTitle", "outcomeDescription",
    "groupId", "groupTitle", "classLabel", "paramType",
    "value", "dispersion", "dispersionType", "denomN", "unit", "timeFrame",
]

AE_COLS = [
    "nctId", "searchTerm", "matchedTerm", "organSystem",
    "groupId", "groupTitle", "numAffected", "numAtRisk",
]

LOG_COLS = [
    "nctId", "fetchStatus", "hasResults", "httpStatus", "notes",
]


# ---------------------------------------------------------------------------
# Public interface
# ---------------------------------------------------------------------------

def write_outputs(
    records: list[dict],
    extraction_log: list[dict],
    output_dir: Path,
    output_format: str,
) -> None:
    """
    Write extraction results to the requested format(s).

    Parameters
    ----------
    records       : list of per-study dicts as produced by the pipeline
    extraction_log: list of per-study log dicts
    output_dir    : directory to write output files
    output_format : "excel", "json", or "both"
    """
    output_dir.mkdir(parents=True, exist_ok=True)

    fmt = output_format.lower().strip()

    if fmt in ("excel", "both"):
        excel_path = output_dir / "results.xlsx"
        _write_excel(records, extraction_log, excel_path)
        logger.info("Excel written → %s", excel_path)

    if fmt in ("json", "both"):
        json_path = output_dir / "results.json"
        _write_json(records, json_path)
        logger.info("JSON written → %s", json_path)


# ---------------------------------------------------------------------------
# Excel writer
# ---------------------------------------------------------------------------

def _write_excel(
    records: list[dict], extraction_log: list[dict], path: Path
) -> None:
    with pd.ExcelWriter(path, engine="openpyxl") as writer:

        _write_sheet(writer, "Study_Description",
                     _flatten_description(records), DESCRIPTION_COLS)

        _write_sheet(writer, "Participant_Flow",
                     _flatten_section(records, "participantFlow"), FLOW_COLS)

        _write_sheet(writer, "Baseline_Demographics",
                     _flatten_section(records, "baselineDemographics"), DEMOGRAPHICS_COLS)

        _write_sheet(writer, "Baseline_Characteristics",
                     _flatten_section(records, "baselineCharacteristics"), CHARACTERISTICS_COLS)

        _write_sheet(writer, "Outcome_Measures",
                     _flatten_section(records, "outcomeMeasures"), OUTCOMES_COLS)

        _write_sheet(writer, "Adverse_Events",
                     _flatten_section(records, "adverseEvents"), AE_COLS)

        _write_sheet(writer, "Extraction_Log", extraction_log, LOG_COLS)


def _write_sheet(
    writer: pd.ExcelWriter,
    sheet_name: str,
    rows: list[dict],
    columns: list[str],
) -> None:
    df = pd.DataFrame(rows)
    # Ensure all expected columns exist (fill missing with None)
    for col in columns:
        if col not in df.columns:
            df[col] = None
    # Keep only expected columns in specified order, then any extras
    extra = [c for c in df.columns if c not in columns]
    df = df[columns + extra]
    df.to_excel(writer, sheet_name=sheet_name, index=False)
    _format_sheet(writer, sheet_name, df)
    logger.debug("Sheet '%s' written: %d rows", sheet_name, len(df))


def _format_sheet(
    writer: pd.ExcelWriter, sheet_name: str, df: pd.DataFrame
) -> None:
    """Auto-size columns and freeze the header row."""
    ws = writer.sheets[sheet_name]
    ws.freeze_panes = "A2"
    for col_idx, col_name in enumerate(df.columns, start=1):
        max_len = max(
            len(str(col_name)),
            df[col_name].astype(str).str.len().max() if not df.empty else 0,
        )
        ws.column_dimensions[_col_letter(col_idx)].width = min(max_len + 2, 60)


def _col_letter(n: int) -> str:
    """Convert 1-based column index to Excel column letter (A, B, … Z, AA, …)."""
    result = ""
    while n:
        n, rem = divmod(n - 1, 26)
        result = chr(65 + rem) + result
    return result


# ---------------------------------------------------------------------------
# Flattening helpers
# ---------------------------------------------------------------------------

def _flatten_description(records: list[dict]) -> list[dict]:
    rows = []
    for rec in records:
        nct_id = rec.get("nctId")
        desc = rec.get("studyDescription", {})
        row = {"nctId": nct_id}
        row.update({k: desc.get(k) for k in DESCRIPTION_COLS if k != "nctId"})
        rows.append(row)
    return rows


def _flatten_section(records: list[dict], section_key: str) -> list[dict]:
    rows = []
    for rec in records:
        nct_id = rec.get("nctId")
        for item in rec.get(section_key, []):
            row = {"nctId": nct_id}
            row.update(item)
            rows.append(row)
    return rows


# ---------------------------------------------------------------------------
# JSON writer
# ---------------------------------------------------------------------------

def _write_json(records: list[dict], path: Path) -> None:
    with open(path, "w", encoding="utf-8") as fh:
        json.dump(records, fh, indent=2, ensure_ascii=False, default=_json_default)


def _json_default(obj: Any) -> Any:
    """Fallback serialiser for types not handled by default json encoder."""
    try:
        return str(obj)
    except Exception:
        return None
