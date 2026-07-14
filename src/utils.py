"""
utils.py — Shared helper functions used across extractor modules.
"""

from __future__ import annotations
import re
from typing import Any


# ---------------------------------------------------------------------------
# Safe nested dict access
# ---------------------------------------------------------------------------

def safe_get(data: dict | None, *keys: str, default: Any = None) -> Any:
    """
    Traverse a nested dict/list safely without raising KeyError or TypeError.

    Examples
    --------
    safe_get(study, "statusModule", "startDateStruct", "date")
    safe_get(study, "armGroups", default=[])
    """
    current = data
    for key in keys:
        if current is None:
            return default
        if isinstance(current, dict):
            current = current.get(key)
        elif isinstance(current, list):
            # Allow integer-like string keys for list indexing
            try:
                current = current[int(key)]
            except (ValueError, IndexError):
                return default
        else:
            return default
    return current if current is not None else default


# ---------------------------------------------------------------------------
# Fuzzy / substring matching
# ---------------------------------------------------------------------------

def fuzzy_match(needle: str, haystack: str) -> bool:
    """
    Case-insensitive substring match.  Also strips common punctuation so that
    "HbA1c" matches "Hemoglobin A1c (HbA1c)" and "eGFR" matches "eGFR (CKD-EPI)".
    """
    needle_norm = _normalise(needle)
    haystack_norm = _normalise(haystack)
    return needle_norm in haystack_norm


def _normalise(text: str) -> str:
    """Lowercase, collapse whitespace, strip punctuation for comparison."""
    text = text.lower()
    text = re.sub(r"[^\w\s]", " ", text)   # replace punctuation with space
    text = re.sub(r"\s+", " ", text).strip()
    return text


def find_matching_measures(term: str, measures: list[dict]) -> list[dict]:
    """
    Return all measures whose title fuzzy-matches *term*.
    """
    return [m for m in measures if fuzzy_match(term, m.get("title", ""))]


def find_matching_ae_events(term: str, events: list[dict]) -> list[dict]:
    """
    Return all adverse events whose term or organSystem fuzzy-matches *term*.
    """
    matched = []
    for event in events:
        if fuzzy_match(term, event.get("term", "")) or fuzzy_match(
            term, event.get("organSystem", "")
        ):
            matched.append(event)
    return matched


# ---------------------------------------------------------------------------
# Date handling
# ---------------------------------------------------------------------------

def normalise_date(raw: str | None) -> str:
    """
    Return date string as-is but strip excess whitespace.
    ClinicalTrials.gov returns dates in mixed formats ("2024-01-15",
    "January 2024", "January 15, 2024") — we store them without transformation
    to avoid introducing errors.
    """
    if raw is None:
        return ""
    return raw.strip()


# ---------------------------------------------------------------------------
# List serialisation for Excel cells
# ---------------------------------------------------------------------------

def list_to_str(items: list, sep: str = " | ") -> str:
    """Flatten a list to a delimited string for a single Excel cell."""
    if not items:
        return ""
    return sep.join(str(i) for i in items if i is not None)


def pct(numerator: int | float | None, denominator: int | float | None) -> str:
    """Return 'X.X%' or '' if either value is missing/zero."""
    try:
        if denominator and float(denominator) > 0:
            return f"{100 * float(numerator) / float(denominator):.1f}%"
    except (TypeError, ValueError, ZeroDivisionError):
        pass
    return ""
