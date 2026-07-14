"""
extractors.py — Field-level extractors for ClinicalTrials.gov study JSON records.

Each function receives the full study dict (as returned by the API) and returns
a structured Python dict.  All field accesses are safe — missing data is
represented as None or a descriptive string rather than raising exceptions.
"""

from __future__ import annotations
import logging
from typing import Any

from .utils import (
    safe_get,
    fuzzy_match,
    find_matching_measures,
    find_matching_ae_events,
    normalise_date,
    list_to_str,
    pct,
)

NOT_REPORTED = "Not reported (no results posted)"
NOT_FOUND = "Not found in baseline measures"

logger = logging.getLogger(__name__)


# =============================================================================
# A. Study Description
# =============================================================================

def extract_study_description(study: dict) -> dict:
    """
    Extract protocol-level fields from protocolSection.
    Always present regardless of hasResults.
    """
    proto = safe_get(study, "protocolSection", default={})

    ident = safe_get(proto, "identificationModule", default={})
    status = safe_get(proto, "statusModule", default={})
    sponsors = safe_get(proto, "sponsorCollaboratorsModule", default={})
    design = safe_get(proto, "designModule", default={})
    arms_mod = safe_get(proto, "armsInterventionsModule", default={})

    # --- Identification ---
    nct_id = safe_get(ident, "nctId", default="")
    nct_aliases = safe_get(ident, "nctIdAliases", default=[])

    # --- Status ---
    overall_status = safe_get(status, "overallStatus", default=None)
    last_known_status = safe_get(status, "lastKnownStatus", default=None)
    start_date = normalise_date(safe_get(status, "startDateStruct", "date"))
    completion_date = normalise_date(safe_get(status, "completionDateStruct", "date"))

    # --- Sponsor ---
    lead_sponsor = safe_get(sponsors, "leadSponsor", "name", default=None)

    # --- Arm Groups ---
    raw_arms = safe_get(arms_mod, "armGroups", default=[])
    arm_groups = []
    for arm in raw_arms:
        arm_groups.append({
            "label": safe_get(arm, "label", default=None),
            "type": safe_get(arm, "type", default=None),
            "description": safe_get(arm, "description", default=None),
        })

    # --- Masking ---
    masking_info = safe_get(design, "designInfo", "maskingInfo", default={})
    masking = safe_get(masking_info, "masking", default=None)
    masking_description = safe_get(masking_info, "maskingDescription", default=None)
    # Fall back to enum value if free-text description is absent
    masking_display = masking_description or masking

    return {
        "nctId": nct_id,
        "nctIdAliases": list_to_str(nct_aliases),
        "overallStatus": overall_status,
        "lastKnownStatus": last_known_status,
        "startDate": start_date,
        "completionDate": completion_date,
        "leadSponsorName": lead_sponsor,
        "armGroups": arm_groups,                  # list of dicts (for JSON output)
        "armGroupsSummary": _arm_groups_to_str(arm_groups),  # flat string for Excel
        "maskingDescription": masking_display,
    }


def _arm_groups_to_str(arm_groups: list[dict]) -> str:
    parts = []
    for ag in arm_groups:
        label = ag.get("label") or "Unnamed"
        arm_type = ag.get("type") or ""
        desc = ag.get("description") or "No description"
        parts.append(f"[{label} | {arm_type}] {desc}")
    return " || ".join(parts)


# =============================================================================
# B. Participant Flow
# =============================================================================

def extract_participant_flow(results: dict | None) -> list[dict]:
    """
    Returns a list of dicts, one per arm group:
    {groupId, groupTitle, nRandomised, nLostToFollowUp}
    """
    if not results:
        return [{"groupId": None, "groupTitle": NOT_REPORTED,
                 "nRandomised": NOT_REPORTED, "nLostToFollowUp": NOT_REPORTED}]

    flow = safe_get(results, "participantFlowModule", default={})
    groups = safe_get(flow, "groups", default=[])
    periods = safe_get(flow, "periods", default=[])

    if not groups:
        return [{"groupId": None, "groupTitle": NOT_REPORTED,
                 "nRandomised": NOT_REPORTED, "nLostToFollowUp": NOT_REPORTED}]

    # Build lookup: groupId → {nRandomised, nLostToFollowUp}
    group_data: dict[str, dict] = {
        g["id"]: {"nRandomised": None, "nLostToFollowUp": None}
        for g in groups if "id" in g
    }

    for period in periods:
        milestones = safe_get(period, "milestones", default=[])
        drop_withdraws = safe_get(period, "dropWithdraws", default=[])

        # Started / randomised
        for milestone in milestones:
            m_type = (milestone.get("type") or "").lower()
            if "started" in m_type or "randomized" in m_type or "randomised" in m_type:
                for ach in safe_get(milestone, "achievements", default=[]):
                    gid = ach.get("groupId")
                    if gid in group_data:
                        # Take first occurrence; sum if already set
                        existing = group_data[gid]["nRandomised"]
                        val = _to_int(ach.get("numSubjects"))
                        if val is not None:
                            group_data[gid]["nRandomised"] = (
                                (existing or 0) + val if existing is not None else val
                            )

        # Lost to follow-up
        for dw in drop_withdraws:
            dw_type = (dw.get("type") or "").lower()
            if "lost" in dw_type or "follow" in dw_type:
                for reason in safe_get(dw, "reasons", default=[]):
                    gid = reason.get("groupId")
                    if gid in group_data:
                        existing = group_data[gid]["nLostToFollowUp"]
                        val = _to_int(reason.get("numSubjects"))
                        if val is not None:
                            group_data[gid]["nLostToFollowUp"] = (
                                (existing or 0) + val if existing is not None else val
                            )

    rows = []
    for g in groups:
        gid = g.get("id")
        data = group_data.get(gid, {})
        rows.append({
            "groupId": gid,
            "groupTitle": g.get("title"),
            "nRandomised": data.get("nRandomised"),
            "nLostToFollowUp": data.get("nLostToFollowUp"),
        })
    return rows


# =============================================================================
# C. Baseline Demographics
# =============================================================================

def extract_baseline_demographics(results: dict | None) -> list[dict]:
    """
    Returns a list of dicts, one per group:
    {groupId, groupTitle, ageMean, ageSD, ageDenomN,
     nFemale, nMale, nTotal, pctFemale, pctMale, classLabel}

    Age and sex may each have multiple 'classes' (sub-groups within the overall
    baseline table), so we return one row per group × class.
    """
    if not results:
        return [_empty_demographics(NOT_REPORTED)]

    baseline = safe_get(results, "baselineCharacteristicsModule", default={})
    groups = safe_get(baseline, "groups", default=[])
    measures = safe_get(baseline, "measures", default=[])

    if not groups:
        return [_empty_demographics(NOT_REPORTED)]

    group_lookup = {g["id"]: g.get("title") for g in groups if "id" in g}

    # --- Age (mean) ---
    age_rows = _extract_continuous_measure(
        measures, "age", group_lookup, param_type_filter="MEAN"
    )

    # --- Sex ---
    sex_rows = _extract_sex_measure(measures, group_lookup)

    # Merge age and sex by (groupId, classLabel)
    merged: dict[tuple, dict] = {}

    for row in age_rows:
        key = (row["groupId"], row["classLabel"])
        merged[key] = {
            "groupId": row["groupId"],
            "groupTitle": row["groupTitle"],
            "classLabel": row["classLabel"],
            "ageMean": row.get("mean"),
            "ageSD": row.get("sd"),
            "ageDenomN": row.get("denomN"),
        }

    for row in sex_rows:
        key = (row["groupId"], row["classLabel"])
        if key not in merged:
            merged[key] = {
                "groupId": row["groupId"],
                "groupTitle": row["groupTitle"],
                "classLabel": row["classLabel"],
                "ageMean": None,
                "ageSD": None,
                "ageDenomN": None,
            }
        merged[key].update({
            "nFemale": row.get("nFemale"),
            "nMale": row.get("nMale"),
            "nTotal": row.get("nTotal"),
            "pctFemale": row.get("pctFemale"),
            "pctMale": row.get("pctMale"),
        })

    if not merged:
        return [_empty_demographics("No age or sex data found")]

    return list(merged.values())


def _empty_demographics(status: str) -> dict:
    return {
        "groupId": None, "groupTitle": status, "classLabel": None,
        "ageMean": None, "ageSD": None, "ageDenomN": None,
        "nFemale": None, "nMale": None, "nTotal": None,
        "pctFemale": None, "pctMale": None,
    }


# =============================================================================
# D. Baseline Characteristics (user-defined)
# =============================================================================

def extract_baseline_characteristics(
    results: dict | None, characteristics: list[str]
) -> list[dict]:
    """
    For each user-provided characteristic term, fuzzy-match against baseline
    measures and return mean ± SD per group per class.

    Returns a list of dicts with keys:
    {searchTerm, matchedTitle, groupId, groupTitle, classLabel,
     paramType, mean, sd, denomN, unit}
    """
    if not results:
        return [
            {"searchTerm": c, "matchedTitle": NOT_REPORTED,
             "groupId": None, "groupTitle": NOT_REPORTED,
             "classLabel": None, "paramType": None,
             "mean": None, "sd": None, "denomN": None, "unit": None}
            for c in characteristics
        ]

    baseline = safe_get(results, "baselineCharacteristicsModule", default={})
    groups = safe_get(baseline, "groups", default=[])
    measures = safe_get(baseline, "measures", default=[])
    group_lookup = {g["id"]: g.get("title") for g in groups if "id" in g}

    rows = []
    for term in characteristics:
        matched = find_matching_measures(term, measures)
        if not matched:
            logger.debug("Characteristic '%s': no matching measure found.", term)
            # Emit one placeholder row per group so every group column is filled
            if group_lookup:
                for gid, gtitle in group_lookup.items():
                    rows.append({
                        "searchTerm": term, "matchedTitle": NOT_FOUND,
                        "groupId": gid, "groupTitle": gtitle,
                        "classLabel": None, "paramType": None,
                        "mean": None, "sd": None, "denomN": None, "unit": None,
                    })
            else:
                rows.append({
                    "searchTerm": term, "matchedTitle": NOT_FOUND,
                    "groupId": None, "groupTitle": None,
                    "classLabel": None, "paramType": None,
                    "mean": None, "sd": None, "denomN": None, "unit": None,
                })
            continue

        for measure in matched:
            m_title = measure.get("title", "")
            param_type = measure.get("paramType")
            unit = measure.get("unitOfMeasure")
            classes = safe_get(measure, "classes", default=[])

            if not classes:
                classes = [{"title": None, "categories": measure.get("categories", [])}]

            for cls in classes:
                class_label = cls.get("title")
                # Per-class denominator
                cls_denoms = safe_get(cls, "denoms", default=[])
                cls_denom_map = _build_denom_map(cls_denoms)
                # Fall back to measure-level denoms
                measure_denoms = safe_get(measure, "denoms", default=[])
                measure_denom_map = _build_denom_map(measure_denoms)

                categories = safe_get(cls, "categories", default=[])
                for cat in categories:
                    measurements = safe_get(cat, "measurements", default=[])
                    for m in measurements:
                        gid = m.get("groupId")
                        denom_n = cls_denom_map.get(gid) or measure_denom_map.get(gid)
                        rows.append({
                            "searchTerm": term,
                            "matchedTitle": m_title,
                            "groupId": gid,
                            "groupTitle": group_lookup.get(gid),
                            "classLabel": class_label,
                            "paramType": param_type,
                            "mean": _to_float(m.get("value")),
                            "sd": _to_float(m.get("spread")),
                            "denomN": denom_n,
                            "unit": unit,
                        })

    return rows if rows else [{
        "searchTerm": "N/A", "matchedTitle": "No characteristics searched",
        "groupId": None, "groupTitle": None, "classLabel": None,
        "paramType": None, "mean": None, "sd": None, "denomN": None, "unit": None,
    }]


# =============================================================================
# E. Outcome Measures
# =============================================================================

def extract_outcome_measures(results: dict | None) -> list[dict]:
    """
    Returns one row per outcome × group:
    {outcomeType, outcomeTitle, outcomeDescription, groupId, groupTitle,
     classLabel, paramType, value, dispersion, unit, timeFrame}
    """
    if not results:
        return [{"outcomeType": NOT_REPORTED, "outcomeTitle": None,
                 "outcomeDescription": None, "groupId": None,
                 "groupTitle": NOT_REPORTED, "classLabel": None,
                 "paramType": None, "value": None,
                 "dispersion": None, "unit": None, "timeFrame": None}]

    outcomes_mod = safe_get(results, "outcomeMeasuresModule", default={})
    outcomes = safe_get(outcomes_mod, "outcomeMeasures", default=[])

    if not outcomes:
        return [{"outcomeType": "No outcomes posted", "outcomeTitle": None,
                 "outcomeDescription": None, "groupId": None,
                 "groupTitle": None, "classLabel": None,
                 "paramType": None, "value": None,
                 "dispersion": None, "unit": None, "timeFrame": None}]

    rows = []
    for outcome in outcomes:
        o_type = outcome.get("type")
        o_title = outcome.get("title")
        o_desc = outcome.get("description")
        o_time = outcome.get("timeFrame")
        param_type = outcome.get("paramType")
        dispersion_type = outcome.get("dispersionType")
        unit = outcome.get("unitOfMeasure")

        # Build group lookup from outcome-level groups
        o_groups = safe_get(outcome, "groups", default=[])
        group_lookup = {g["id"]: g.get("title") for g in o_groups if "id" in g}

        # Per-outcome denominator
        denom_map = _build_denom_map(safe_get(outcome, "denoms", default=[]))

        classes = safe_get(outcome, "classes", default=[])
        if not classes:
            # Flat outcome with no class breakdown
            rows.append({
                "outcomeType": o_type, "outcomeTitle": o_title,
                "outcomeDescription": o_desc, "groupId": None,
                "groupTitle": None, "classLabel": None,
                "paramType": param_type, "value": None,
                "dispersion": dispersion_type, "unit": unit, "timeFrame": o_time,
            })
            continue

        for cls in classes:
            class_label = cls.get("title")
            cls_denom_map = _build_denom_map(safe_get(cls, "denoms", default=[]))
            categories = safe_get(cls, "categories", default=[])

            for cat in categories:
                measurements = safe_get(cat, "measurements", default=[])
                for m in measurements:
                    gid = m.get("groupId")
                    rows.append({
                        "outcomeType": o_type,
                        "outcomeTitle": o_title,
                        "outcomeDescription": o_desc,
                        "groupId": gid,
                        "groupTitle": group_lookup.get(gid),
                        "classLabel": class_label,
                        "paramType": param_type,
                        "value": _to_float(m.get("value")),
                        "dispersion": _to_float(m.get("spread")),
                        "dispersionType": dispersion_type,
                        "denomN": cls_denom_map.get(gid) or denom_map.get(gid),
                        "unit": unit,
                        "timeFrame": o_time,
                    })

    return rows if rows else [{"outcomeType": "No data", "outcomeTitle": None,
                               "outcomeDescription": None, "groupId": None,
                               "groupTitle": None, "classLabel": None,
                               "paramType": None, "value": None,
                               "dispersion": None, "unit": None, "timeFrame": None}]


# =============================================================================
# F. Adverse Events (serious, user-defined terms)
# =============================================================================

def extract_adverse_events(
    results: dict | None, ae_terms: list[str]
) -> list[dict]:
    """
    For each user-provided AE term, search serious events and return per-group
    counts.

    Returns list of dicts:
    {searchTerm, matchedTerm, organSystem, groupId, groupTitle,
     numAffected, numAtRisk}
    """
    if not results:
        return [
            {"searchTerm": t, "matchedTerm": NOT_REPORTED,
             "organSystem": None, "groupId": None,
             "groupTitle": NOT_REPORTED,
             "numAffected": None, "numAtRisk": None}
            for t in ae_terms
        ]

    ae_mod = safe_get(results, "adverseEventsModule", default={})
    event_groups = safe_get(ae_mod, "eventGroups", default=[])
    serious_events = safe_get(ae_mod, "seriousEvents", default=[])

    group_lookup = {
        g["id"]: g.get("title") for g in event_groups if "id" in g
    }

    rows = []
    for term in ae_terms:
        matched_events = find_matching_ae_events(term, serious_events)

        if not matched_events:
            logger.debug("AE term '%s': no matching serious event found.", term)
            for gid, gtitle in (group_lookup.items() if group_lookup else [(None, None)]):
                rows.append({
                    "searchTerm": term,
                    "matchedTerm": "0 matched events",
                    "organSystem": None,
                    "groupId": gid,
                    "groupTitle": gtitle,
                    "numAffected": 0,
                    "numAtRisk": None,
                })
            continue

        for event in matched_events:
            e_term = event.get("term")
            organ = event.get("organSystem")
            stats = safe_get(event, "stats", default=[])

            if not stats:
                rows.append({
                    "searchTerm": term, "matchedTerm": e_term,
                    "organSystem": organ, "groupId": None,
                    "groupTitle": None, "numAffected": None, "numAtRisk": None,
                })
                continue

            for stat in stats:
                gid = stat.get("groupId")
                rows.append({
                    "searchTerm": term,
                    "matchedTerm": e_term,
                    "organSystem": organ,
                    "groupId": gid,
                    "groupTitle": group_lookup.get(gid),
                    "numAffected": _to_int(stat.get("numAffected")),
                    "numAtRisk": _to_int(stat.get("numAtRisk")),
                })

    return rows if rows else [{
        "searchTerm": "N/A", "matchedTerm": "No AE terms searched",
        "organSystem": None, "groupId": None, "groupTitle": None,
        "numAffected": None, "numAtRisk": None,
    }]


# =============================================================================
# Internal helpers
# =============================================================================

def _to_int(val: Any) -> int | None:
    try:
        return int(val)
    except (TypeError, ValueError):
        return None


def _to_float(val: Any) -> float | None:
    try:
        return float(val)
    except (TypeError, ValueError):
        return None


def _build_denom_map(denoms: list[dict]) -> dict[str, int | None]:
    """Build groupId → count dict from a denoms array."""
    result = {}
    for denom in denoms:
        for count in safe_get(denom, "counts", default=[]):
            gid = count.get("groupId")
            result[gid] = _to_int(count.get("value"))
    return result


def _extract_continuous_measure(
    measures: list[dict],
    title_term: str,
    group_lookup: dict[str, str],
    param_type_filter: str | None = None,
) -> list[dict]:
    """
    Generic extractor for continuous measures (e.g. age mean).
    Returns list of {groupId, groupTitle, classLabel, mean, sd, denomN}.
    """
    matched = find_matching_measures(title_term, measures)
    if param_type_filter:
        matched = [m for m in matched if m.get("paramType") == param_type_filter]

    rows = []
    for measure in matched:
        unit = measure.get("unitOfMeasure")
        classes = safe_get(measure, "classes", default=[])
        if not classes:
            classes = [{"title": None, "categories": measure.get("categories", [])}]

        measure_denom_map = _build_denom_map(safe_get(measure, "denoms", default=[]))

        for cls in classes:
            class_label = cls.get("title")
            cls_denom_map = _build_denom_map(safe_get(cls, "denoms", default=[]))
            for cat in safe_get(cls, "categories", default=[]):
                for m in safe_get(cat, "measurements", default=[]):
                    gid = m.get("groupId")
                    rows.append({
                        "groupId": gid,
                        "groupTitle": group_lookup.get(gid),
                        "classLabel": class_label,
                        "mean": _to_float(m.get("value")),
                        "sd": _to_float(m.get("spread")),
                        "denomN": cls_denom_map.get(gid) or measure_denom_map.get(gid),
                        "unit": unit,
                    })
    return rows


def _extract_sex_measure(
    measures: list[dict], group_lookup: dict[str, str]
) -> list[dict]:
    """
    Extract sex distribution per group.
    Returns list of {groupId, groupTitle, classLabel, nFemale, nMale, nTotal, pctFemale, pctMale}.
    """
    sex_measures = [
        m for m in measures
        if fuzzy_match("sex", m.get("title", "")) or fuzzy_match("gender", m.get("title", ""))
    ]

    rows = []
    for measure in sex_measures:
        classes = safe_get(measure, "classes", default=[])
        if not classes:
            classes = [{"title": None, "categories": measure.get("categories", [])}]

        measure_denom_map = _build_denom_map(safe_get(measure, "denoms", default=[]))

        for cls in classes:
            class_label = cls.get("title")
            cls_denom_map = _build_denom_map(safe_get(cls, "denoms", default=[]))

            # Collect female and male counts per group across categories
            female_counts: dict[str, int] = {}
            male_counts: dict[str, int] = {}

            for cat in safe_get(cls, "categories", default=[]):
                cat_title = (cat.get("title") or "").lower()
                is_female = "female" in cat_title or "woman" in cat_title
                is_male = "male" in cat_title and "fe" not in cat_title

                for m in safe_get(cat, "measurements", default=[]):
                    gid = m.get("groupId")
                    val = _to_int(m.get("value"))
                    if val is None:
                        continue
                    if is_female:
                        female_counts[gid] = female_counts.get(gid, 0) + val
                    elif is_male:
                        male_counts[gid] = male_counts.get(gid, 0) + val

            all_gids = set(female_counts) | set(male_counts)
            for gid in all_gids:
                n_female = female_counts.get(gid)
                n_male = male_counts.get(gid)
                n_total = (
                    cls_denom_map.get(gid)
                    or measure_denom_map.get(gid)
                    or ((n_female or 0) + (n_male or 0)) or None
                )
                rows.append({
                    "groupId": gid,
                    "groupTitle": group_lookup.get(gid),
                    "classLabel": class_label,
                    "nFemale": n_female,
                    "nMale": n_male,
                    "nTotal": n_total,
                    "pctFemale": pct(n_female, n_total),
                    "pctMale": pct(n_male, n_total),
                })

    return rows
