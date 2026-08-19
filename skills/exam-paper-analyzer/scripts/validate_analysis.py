#!/usr/bin/env python3
"""Fail-closed, independently reconstructed validation for exam analysis packages."""

from __future__ import annotations

import argparse
import hashlib
import json
import math
from collections import Counter, defaultdict
from pathlib import Path
from typing import Any

from openpyxl import load_workbook


# These schemas are deliberately duplicated here.  The validator must not
# import the output builder or use any of its derived cells as calculation
# truth.
SHEETS = (
    "Questions", "Knowledge Taxonomy", "Topic Statistics", "Year × Topic", "Practice Index", "Repeated Patterns",
    "Review Required", "Source Registry", "Topic Explanations", "Topic Evidence", "Question Type Trends", "Analysis Config",
)
SOURCE_SHEETS = ("Questions", "Knowledge Taxonomy", "Review Required", "Source Registry")
DERIVED_SHEETS = tuple(name for name in SHEETS if name not in SOURCE_SHEETS)
HEADERS = {
    "Questions": ("question_id", "source_id", "year", "exam_version", "question_number", "points", "question_text", "primary_topic", "secondary_topics", "question_type", "source_file", "source_page", "source_anchor", "digitization_status", "source_duplicate_group", "repeated_pattern_id", "evidence_scope", "explanation_evidence_ids"),
    "Knowledge Taxonomy": ("topic_level_1", "topic_level_2", "topic_level_3", "canonical_topic", "aliases", "status", "rationale", "notes", "topic_definition", "tested_capability", "prerequisites", "core_methods", "key_points", "difficult_points", "common_error_modes", "evidence_scope", "explanation_evidence_ids"),
    "Topic Statistics": ("canonical_topic", "rank", "question_count", "covered_paper_count", "eligible_paper_count", "paper_coverage", "covered_year_count", "eligible_year_count", "year_coverage", "density", "density_norm", "cumulative_points", "point_share", "point_share_norm", "average_points", "average_points_norm", "maximum_points", "maximum_points_norm", "question_types", "type_point_totals", "type_diversity", "type_diversity_norm", "form_complexity", "advanced_form_share", "repeated_pattern_ids", "frequency_component", "points_component", "forms_component", "importance_score", "priority_tier", "score_status", "confidence", "evidence_ids", "question_ids", "review_reasons"),
    "Year × Topic": ("canonical_topic", "year", "eligibility_state", "eligible_paper_count", "topic_question_count", "total_eligible_question_count", "question_share", "topic_known_points", "total_known_paper_points", "point_share", "form_distribution", "dominant_form", "form_transition", "trend_value", "ols_slope", "trend_label", "observed_year_count", "evidence_ids", "question_ids", "aggregation_rule"),
    "Practice Index": ("canonical_topic", "difficulty", "year", "exam_version", "question_id", "original_number", "points", "source_file", "source_page", "source_anchor"),
    "Repeated Patterns": ("repeated_pattern_id", "similarity_basis", "question_ids", "review_state", "notes"),
    "Review Required": ("review_id", "question_id", "source_id", "issue_type", "evidence", "status", "resolution"),
    "Source Registry": ("source_id", "source_file", "year", "semester", "exam_version", "status", "processed_state", "source_duplicate_group", "question_count", "total_points", "last_processed_at"),
    "Topic Explanations": ("canonical_topic", "topic_definition", "tested_capability", "prerequisites", "core_methods", "key_points", "difficult_points", "common_error_modes", "evidence_scope", "explanation_evidence_ids", "score_status", "confidence"),
    "Topic Evidence": ("evidence_id", "canonical_topic", "claim_type", "claim_text", "evidence_scope", "question_ids", "source_ids", "calculation_reference", "status", "notes", "question_id", "original_text", "points", "question_type", "source_file", "source_page", "source_anchor", "relationship", "formal_question_contribution", "formal_point_contribution"),
    "Question Type Trends": ("canonical_topic", "year", "eligibility_state", "question_share", "point_share", "form_distribution", "form_transition", "ols_slope", "trend_label", "slope_threshold", "observed_year_count", "evidence_ids", "question_ids", "trend_value"),
    "Analysis Config": ("config_id", "effective_config_json", "score_weights", "frequency_weights", "point_weights", "form_weights", "tier_thresholds", "question_type_weights", "advanced_form_minimum", "low_confidence_minimums", "trend_settings", "formula_reference", "effective_at"),
}
QUESTION_BASE_HEADERS = HEADERS["Questions"]
TOLERANCE = 0.01
ACCOUNTING_TOLERANCE = 1e-9
DIFFICULTY_ORDER = {"基础": 0, "中等": 1, "综合": 2}
FORMULA_REFERENCE = "importance_score = 0.35 frequency + 0.40 points + 0.25 forms; OLS uses calendar years"
AGGREGATION_RULE = "primary-topic-only; eligible zero is numeric 0; no eligible paper is unavailable"
EVIDENCE_CALCULATION_REFERENCE = "Questions!question_id; primary-topic-only formal aggregation"
EVIDENCE_CLAIM_TEXT = "Original question record supporting topic association"
EVIDENCE_TAXONOMY_CLAIM_TEXT = "Declared taxonomy explanation evidence"
EVIDENCE_TAXONOMY_NOTES = "Declared provenance retained from Knowledge Taxonomy; no source locator was supplied."
EVIDENCE_SECONDARY_NOTES = "Secondary associations preserve context but add zero formal contribution."
PATTERN_NOTES = "Cross-paper identity is preserved; duplicate uploads do not contribute formal totals."
CUSTOM_REVIEW_ISSUES = {
    "classification", "classification_status", "metadata", "metadata_mismatch",
    "source_metadata", "duplicate", "duplicate_upload", "taxonomy", "resolution",
}
# These are the only OPEN review issue types that can intentionally override a
# source-derived BLOCKED status for the affected topic.  Other eligibility
# exclusions remain diagnostics and cannot turn absent evidence into a
# REVIEW_REQUIRED conclusion.
EXPLICIT_REVIEW_ISSUES = {
    "missing_question_text", "missing_source_page", "missing_source_anchor", "missing_primary_topic",
    "missing_question_type", "missing_points", "invalid_value_points", "missing_evidence_scope",
    "invalid_value_source_page", "invalid_value_source_anchor", "non_exam_evidence_scope", *CUSTOM_REVIEW_ISSUES,
}
FORMAL_RESOLVED_ISSUES = {
    "missing_question_text", "missing_source_page", "missing_source_anchor", "missing_primary_topic",
    "missing_question_type", "missing_points", "invalid_value_points", "missing_evidence_scope",
    "invalid_value_source_page", "invalid_value_source_anchor", "non_exam_evidence_scope",
}


class SourceValidationError(Exception):
    """Internal signal for a rejected source value."""


def _error(errors: list[str], code: str) -> None:
    if code not in errors:
        errors.append(code)


def _blank(value: object) -> bool:
    return value is None or (isinstance(value, str) and not value.strip())


def _text(value: object) -> str:
    return "" if value is None else str(value)


def _semi(value: object) -> list[str]:
    if value is None:
        return []
    if not isinstance(value, str):
        raise SourceValidationError("semicolon field must be text")
    return [part.strip() for part in value.split(";") if part.strip()]


def _finite(value: object) -> bool:
    return not isinstance(value, bool) and isinstance(value, (int, float)) and math.isfinite(float(value))


def _number(value: object, *, allow_numeric_text: bool = False, allow_blank: bool = False, integer: bool = False, minimum: float | None = None) -> float | None:
    if allow_blank and _blank(value):
        return None
    if isinstance(value, bool) or isinstance(value, (list, tuple, dict)):
        raise SourceValidationError("numeric value has invalid type")
    if isinstance(value, str):
        if not allow_numeric_text:
            raise SourceValidationError("numeric value must be numeric")
        try:
            parsed = float(value.strip())
        except (TypeError, ValueError):
            raise SourceValidationError("numeric value is invalid") from None
    elif isinstance(value, (int, float)):
        parsed = float(value)
    else:
        raise SourceValidationError("numeric value has invalid type")
    if not math.isfinite(parsed) or (integer and not parsed.is_integer()) or (minimum is not None and parsed < minimum):
        raise SourceValidationError("numeric value is invalid")
    return parsed


def _optional_text(value: object, *, required: bool = False) -> None:
    if value is None:
        if required:
            raise SourceValidationError("required text is blank")
        return
    if not isinstance(value, str):
        raise SourceValidationError("text value has invalid type")
    if required and not value.strip():
        raise SourceValidationError("required text is blank")


def _stable_group_id(value: object) -> str:
    """Normalize numeric duplicate-group cells exactly as the raw loader does."""
    if value is None or isinstance(value, bool):
        raise SourceValidationError("duplicate-group ID is invalid")
    if isinstance(value, (int, float)):
        try:
            finite = math.isfinite(float(value))
        except (OverflowError, TypeError, ValueError):
            finite = False
        if not finite:
            raise SourceValidationError("duplicate-group ID is not finite")
    elif not isinstance(value, str):
        raise SourceValidationError("duplicate-group ID has invalid type")
    text = str(value)
    if not text.strip():
        raise SourceValidationError("duplicate-group ID is blank")
    return text


def _review_only(status: object) -> bool:
    return status in {"DRAFT-UNVERIFIED", "BLOCKED"}


def _valid_calendar_year(value: object) -> bool:
    return isinstance(value, int) and not isinstance(value, bool) and 1000 <= value <= 9999


def _normalize_review_text(
    value: object,
    field_name: str,
    status: object,
    issues: list[str],
) -> str | None:
    """Normalize scalar text metadata for non-formal review records."""
    if _blank(value):
        if _review_only(status):
            if field_name not in issues:
                issues.append(field_name)
            return None
        return None
    if isinstance(value, str):
        return value
    if isinstance(value, bool) or not isinstance(value, (int, float)):
        raise SourceValidationError(f"{field_name} must be text or a finite scalar on review-only rows")
    if not _finite(value):
        raise SourceValidationError(f"{field_name} must be a finite scalar on review-only rows")
    if not _review_only(status):
        raise SourceValidationError(f"{field_name} must be text")
    if field_name not in issues:
        issues.append(field_name)
    return str(value)


def _normalize_review_year(value: object, status: object, issues: list[str]) -> object:
    """Normalize four-digit years while preserving malformed review evidence."""
    if _blank(value):
        if _review_only(status) and "year" not in issues:
            issues.append("year")
        return None
    if isinstance(value, bool) or isinstance(value, (list, tuple, dict)):
        raise SourceValidationError("year must be a scalar")
    if isinstance(value, int):
        if 1000 <= value <= 9999:
            return value
        if _review_only(status):
            if "year" not in issues:
                issues.append("year")
            return value
        raise SourceValidationError("year must be a four-digit calendar year")
    if isinstance(value, float):
        if not _finite(value):
            raise SourceValidationError("year must be finite")
        if value.is_integer():
            integer = int(value)
            if 1000 <= integer <= 9999:
                return integer
            if _review_only(status):
                if "year" not in issues:
                    issues.append("year")
                return integer
            raise SourceValidationError("year must be a four-digit calendar year")
        if _review_only(status):
            if "year" not in issues:
                issues.append("year")
            return None
        raise SourceValidationError("year must be an integer calendar year")
    if isinstance(value, str):
        text = value.strip()
        if text.isdigit():
            if _review_only(status):
                # Preserve the normalized scalar, but retain a metadata issue
                # because the source cell was text rather than a year number.
                if "year" not in issues:
                    issues.append("year")
                return int(text)
            if 1000 <= int(text) <= 9999:
                raise SourceValidationError("year must be an integer calendar year")
            raise SourceValidationError("year must be a four-digit calendar year")
        if _review_only(status):
            if "year" not in issues:
                issues.append("year")
            return text
        raise SourceValidationError("year must be an integer calendar year")
    raise SourceValidationError("year must be an integer calendar year")


def _locator(value: object, *, page: bool = False, required: bool = False) -> None:
    """Validate the same locator union accepted by the workbook loader.

    Pages may be textual labels (``"p. 2"``) or positive integral numbers;
    anchors may be textual labels or finite numeric positions.  The raw value
    is retained for evidence identity and is never rewritten here.
    """
    if _blank(value):
        if required:
            raise SourceValidationError("required locator is blank")
        return
    if isinstance(value, bool):
        raise SourceValidationError("locator has invalid type")
    if isinstance(value, str):
        if not value.strip():
            raise SourceValidationError("locator is blank")
        return
    if not isinstance(value, (int, float)) or not math.isfinite(float(value)):
        raise SourceValidationError("locator has invalid type")
    if page and (float(value) <= 0 or not float(value).is_integer()):
        raise SourceValidationError("page locator is invalid")


def _read_records(sheet, headers: tuple[str, ...] | None = None) -> list[dict[str, object]]:
    rows = list(sheet.iter_rows(values_only=True))
    if not rows:
        raise SourceValidationError("worksheet has no header")
    headers = tuple(rows[0]) if headers is None else headers
    records: list[dict[str, object]] = []
    for values in rows[1:]:
        if all(_blank(value) for value in values):
            raise SourceValidationError("blank row in worksheet")
        records.append(dict(zip(headers, values)))
    return records


def _question_headers_are_valid(headers: tuple[object, ...]) -> bool:
    """Allow documented course-specific fields strictly after the base schema."""
    if len(headers) < len(QUESTION_BASE_HEADERS):
        return False
    if tuple(headers[: len(QUESTION_BASE_HEADERS)]) != QUESTION_BASE_HEADERS:
        return False
    extensions = headers[len(QUESTION_BASE_HEADERS) :]
    return all(isinstance(name, str) and bool(name.strip()) for name in extensions) and len(set(headers)) == len(headers)


def _normal(value: object) -> object:
    return None if _blank(value) else value


def _strict_equal(actual: object, expected: object) -> bool:
    """Strict recursive equality for source/config/JSON values.

    The publication tolerance is deliberately applied only by ``_cell_equal``
    for the four rounded Topic Statistics score fields.  Keeping this helper
    strict prevents a 0.009 drift in a raw share, trend threshold, or config
    value from being silently accepted.
    """
    if expected is None:
        return _blank(actual)
    if isinstance(expected, bool):
        return type(actual) is bool and actual is expected
    if isinstance(expected, int) and not isinstance(expected, bool):
        return type(actual) is int and actual == expected
    if isinstance(expected, float):
        return type(actual) is float and math.isfinite(actual) and abs(actual - expected) <= ACCOUNTING_TOLERANCE
    if isinstance(expected, str):
        return type(actual) is str and actual == expected
    if isinstance(expected, list):
        return type(actual) is list and len(actual) == len(expected) and all(_strict_equal(got, want) for got, want in zip(actual, expected))
    if isinstance(expected, dict):
        return type(actual) is dict and set(actual) == set(expected) and all(_strict_equal(actual[key], expected[key]) for key in expected)
    return type(actual) is type(expected) and actual == expected


def _cell_equal(actual: object, expected: object, *, publication: bool = False) -> bool:
    """Workbook cells may reload integral floats as ints; rounded scores get the only wider tolerance."""
    if isinstance(expected, (int, float)) and not isinstance(expected, bool):
        tolerance = TOLERANCE if publication else 1e-9
        return _finite(actual) and abs(float(actual) - float(expected)) <= tolerance
    return _strict_equal(actual, expected)


def _analysis_equal(actual: object, expected: object) -> bool:
    """Analysis JSON is recursively schema-locked; only float serialization noise is tolerated."""
    if expected is None:
        return actual is None
    if isinstance(expected, bool):
        return type(actual) is bool and actual is expected
    if isinstance(expected, int) and not isinstance(expected, bool):
        return type(actual) is int and actual == expected
    if isinstance(expected, float):
        return type(actual) is float and math.isfinite(actual) and abs(actual - expected) <= 1e-9
    if isinstance(expected, str):
        return type(actual) is str and actual == expected
    if isinstance(expected, list):
        return type(actual) is list and len(actual) == len(expected) and all(_analysis_equal(got, want) for got, want in zip(actual, expected))
    if isinstance(expected, dict):
        return type(actual) is dict and set(actual) == set(expected) and all(_analysis_equal(actual[key], expected[key]) for key in expected)
    return type(actual) is type(expected) and actual == expected


def _row_code(sheet: str, field: str) -> str:
    prefix = {
        "Topic Statistics": "TOPIC_STATISTICS",
        "Year × Topic": "YEAR_TOPIC",
        "Question Type Trends": "TREND",
        "Practice Index": "PRACTICE_INDEX",
        "Repeated Patterns": "REPEATED_PATTERNS",
        "Topic Explanations": "EXPLANATION",
        "Topic Evidence": "EVIDENCE",
        "Analysis Config": "CONFIG",
    }.get(sheet, sheet.upper().replace(" × ", "_").replace(" ", "_"))
    aliases = {
        "maximum_points": "MAXIMUM_POINTS", "maximum_points_norm": "MAXIMUM_POINTS_NORM",
        "covered_paper_count": "COVERED_PAPER_COUNT", "covered_year_count": "COVERED_YEAR_COUNT",
        "priority_tier": "PRIORITY_TIER", "score_status": "SCORE_STATUS", "evidence_ids": "EVIDENCE_IDS",
        "question_ids": "QUESTION_IDS", "form_distribution": "FORM_DISTRIBUTION", "form_transition": "FORM_TRANSITION",
        "trend_value": "TREND_VALUE", "eligibility_state": "ELIGIBILITY_STATE", "topic_question_count": "QUESTION_COUNT",
        "question_share": "QUESTION_SHARE", "point_share": "POINT_SHARE", "ols_slope": "SLOPE",
        "trend_label": "LABEL", "observed_year_count": "OBSERVED_YEAR_COUNT", "dominant_form": "DOMINANT_FORM",
        "formal_point_contribution": "FORMAL_POINT_CONTRIBUTION", "formal_question_contribution": "FORMAL_CONTRIBUTION",
        "original_text": "ORIGINAL_TEXT", "question_type": "QUESTION_TYPE", "source_file": "SOURCE_FILE",
        "source_page": "SOURCE_PAGE", "source_anchor": "SOURCE_ANCHOR", "calculation_reference": "CALCULATION_REFERENCE",
    }
    return f"{prefix}_{aliases.get(field, field.upper())}_MISMATCH"


def _compare_rows(actual: list[dict[str, object]], expected: list[list[object]], headers: tuple[str, ...], sheet: str, errors: list[str], code: str | None = None) -> None:
    if len(actual) != len(expected):
        _error(errors, code or f"{sheet.upper().replace(' × ', '_').replace(' ', '_')}_ROW_SET_MISMATCH")
        _error(errors, "DERIVED_ROW_MISMATCH" if sheet in DERIVED_SHEETS else "SOURCE_ROW_SET_MISMATCH")
        return
    for actual_row, expected_row in zip(actual, expected):
        if len(expected_row) != len(headers):
            _error(errors, code or "DERIVED_ROW_MISMATCH")
            return
        for field, want in zip(headers, expected_row):
            got = actual_row.get(field)
            if isinstance(want, (int, float)) and not isinstance(want, bool) and not _finite(got):
                _error(errors, "MALFORMED_NUMERIC_VALUE")
            equal = _cell_equal(
                _normal(got),
                _normal(want),
                publication=sheet == "Topic Statistics" and field in {
                    "frequency_component", "points_component", "forms_component", "importance_score"
                },
            )
            if not equal:
                _error(errors, code or "DERIVED_ROW_MISMATCH")
                _error(errors, "DERIVED_ROW_MISMATCH" if sheet in DERIVED_SHEETS else "SOURCE_ROW_VALUE_MISMATCH")
                _error(errors, _row_code(sheet, field))
                if sheet == "Topic Evidence" and field == "formal_point_contribution" and actual_row.get("relationship") == "secondary-topic":
                    _error(errors, "EVIDENCE_SECONDARY_CONTRIBUTION_NONZERO")
                return


def _rows_match(actual: list[dict[str, object]], expected: list[list[object]], headers: tuple[str, ...]) -> bool:
    if len(actual) != len(expected):
        return False
    return all(
        all(_cell_equal(_normal(row.get(field)), _normal(want)) for field, want in zip(headers, expected_row))
        for row, expected_row in zip(actual, expected)
    )


def _json_load(value: object) -> object:
    if not isinstance(value, str):
        raise SourceValidationError("JSON cell must be text")
    return json.loads(value)


def _compact(value: object) -> str:
    return json.dumps(value, ensure_ascii=False, sort_keys=True)


def _config_number(value: object, name: str, *, minimum: float | None = None, maximum: float | None = None) -> float:
    try:
        parsed = _number(value)
    except SourceValidationError as error:
        raise SourceValidationError(f"invalid config number: {name}") from error
    assert parsed is not None
    if (minimum is not None and parsed < minimum) or (maximum is not None and parsed > maximum):
        raise SourceValidationError(f"invalid config number: {name}")
    return parsed


def _config_weights(config: dict[str, Any], name: str, expected: set[str], total: float, *, bounded: bool = True) -> None:
    value = config.get(name)
    if not isinstance(value, dict) or set(value) != expected:
        raise SourceValidationError(f"invalid config section: {name}")
    for key, item in value.items():
        _config_number(item, f"{name}.{key}", minimum=0, maximum=1 if bounded else None)
    if not math.isclose(sum(float(item) for item in value.values()), total, rel_tol=0, abs_tol=ACCOUNTING_TOLERANCE):
        raise SourceValidationError(f"invalid config section: {name}")


def _validate_config_contract(config: object) -> dict[str, Any]:
    if not isinstance(config, dict):
        raise SourceValidationError("config is not an object")
    expected = {
        "score_weights", "frequency_weights", "point_weights", "form_weights", "tier_thresholds",
        "question_type_weights", "advanced_form_minimum", "low_confidence_minimums", "trend_settings",
    }
    if set(config) != expected:
        raise SourceValidationError("config contains missing or unexpected settings")
    _config_weights(config, "score_weights", {"frequency", "points", "forms"}, 100.0, bounded=False)
    _config_weights(config, "frequency_weights", {"paper_coverage", "year_coverage", "density_norm"}, 1.0)
    _config_weights(config, "point_weights", {"point_share_norm", "average_points_norm", "max_points_norm"}, 1.0)
    _config_weights(config, "form_weights", {"form_complexity", "type_diversity_norm", "advanced_form_share"}, 1.0)
    tiers = config.get("tier_thresholds")
    if not isinstance(tiers, dict) or set(tiers) != {"核心必掌握", "高优先级", "中优先级", "低频补漏"}:
        raise SourceValidationError("invalid config tiers")
    values = [_config_number(tiers[key], key, minimum=0, maximum=100) for key in ("核心必掌握", "高优先级", "中优先级", "低频补漏")]
    if not all(left > right for left, right in zip(values, values[1:])):
        raise SourceValidationError("invalid config tiers")
    types = config.get("question_type_weights")
    if not isinstance(types, dict) or not types:
        raise SourceValidationError("invalid question type weights")
    for key, value in types.items():
        if not isinstance(key, str) or not key.strip():
            raise SourceValidationError("invalid question type weights")
        _config_number(value, f"question_type_weights.{key}", minimum=0, maximum=1)
    _config_number(config.get("advanced_form_minimum"), "advanced_form_minimum", minimum=0, maximum=1)
    low = config.get("low_confidence_minimums")
    if not isinstance(low, dict) or set(low) != {"papers", "years"}:
        raise SourceValidationError("invalid confidence minimums")
    for key in ("papers", "years"):
        value = low.get(key)
        if isinstance(value, bool) or not isinstance(value, int) or value < 1:
            raise SourceValidationError("invalid confidence minimums")
    trend = config.get("trend_settings")
    if not isinstance(trend, dict) or set(trend) != {"minimum_observed_years", "slope_threshold", "metric_weights"}:
        raise SourceValidationError("invalid trend settings")
    minimum = trend.get("minimum_observed_years")
    if isinstance(minimum, bool) or not isinstance(minimum, int) or minimum < 1:
        raise SourceValidationError("invalid trend settings")
    _config_number(trend.get("slope_threshold"), "slope_threshold", minimum=0, maximum=1)
    _config_weights(trend, "metric_weights", {"question_share", "point_share"}, 1.0)
    return dict(config)


def _bundled_config() -> dict[str, Any] | None:
    path = Path(__file__).resolve().parents[1] / "assets" / "default-analysis-config.json"
    try:
        value = json.loads(path.read_text(encoding="utf-8"))
    except (OSError, UnicodeError, json.JSONDecodeError):
        return None
    return value if isinstance(value, dict) else None


def _config_id(config: dict[str, Any]) -> str:
    return "default-analysis-config" if config == _bundled_config() else "course-specific-analysis-config"


def _formula_reference(config: dict[str, Any]) -> str:
    weights = config.get("score_weights", {})
    if weights == {"frequency": 35, "points": 40, "forms": 25}:
        return FORMULA_REFERENCE
    return (
        f"importance_score = {float(weights.get('frequency', 0)) / 100:.6g} frequency + "
        f"{float(weights.get('points', 0)) / 100:.6g} points + "
        f"{float(weights.get('forms', 0)) / 100:.6g} forms; OLS uses calendar years"
    )


def _validate_config_row(rows: list[dict[str, object]], errors: list[str], approved: dict[str, Any]) -> dict[str, Any]:
    if len(rows) != 1:
        _error(errors, "CONFIG_ROW_SET_MISMATCH")
        return approved
    row = rows[0]
    try:
        config = _json_load(row.get("effective_config_json"))
    except (SourceValidationError, json.JSONDecodeError, TypeError):
        _error(errors, "CONFIG_JSON_INVALID")
        config = None
    if not isinstance(config, dict) or not _strict_equal(config, approved):
        _error(errors, "CONFIG_APPROVED_CONTRACT_MISMATCH")
        _error(errors, "CONFIG_SCHEMA_MISMATCH")
    for field in ("score_weights", "frequency_weights", "point_weights", "form_weights", "tier_thresholds", "question_type_weights", "low_confidence_minimums", "trend_settings"):
        try:
            published = _json_load(row.get(field))
        except (SourceValidationError, json.JSONDecodeError, TypeError):
            published = None
        if not isinstance(config, dict) or not _strict_equal(published, config.get(field)):
            _error(errors, "CONFIG_FIELD_MISMATCH")
    try:
        if not _strict_equal(_number(row.get("advanced_form_minimum")), float(approved["advanced_form_minimum"])):
            _error(errors, "CONFIG_FIELD_MISMATCH")
    except SourceValidationError:
        _error(errors, "CONFIG_FIELD_MISMATCH")
    expected_marker = "config-sha256:" + hashlib.sha256(_compact(approved).encode("utf-8")).hexdigest()[:16]
    if row.get("config_id") != _config_id(approved) or row.get("formula_reference") != _formula_reference(approved) or row.get("effective_at") != expected_marker:
        _error(errors, "CONFIG_MARKER_MISMATCH")
        _error(errors, "DERIVED_ROW_MISMATCH")
    return approved


def _validate_registry_rows(rows: list[dict[str, object]], errors: list[str]) -> dict[str, dict[str, object]]:
    registry: dict[str, dict[str, object]] = {}
    required_text = ("source_id", "status", "processed_state")
    optional_text = ("semester", "exam_version", "last_processed_at")
    for row in rows:
        try:
            for field in required_text:
                _optional_text(row.get(field), required=True)
            duplicate_group = _stable_group_id(row.get("source_duplicate_group"))
            status = row.get("status")
            if status not in {"VERIFIED", "DRAFT-UNVERIFIED", "BLOCKED"}:
                raise SourceValidationError("invalid source status")
            metadata_issues: list[str] = []
            normalized_year = _normalize_review_year(row.get("year"), status, metadata_issues)
            row["year"] = normalized_year
            for field in ("source_file", *optional_text):
                row[field] = _normalize_review_text(row.get(field), field, status, metadata_issues)
            row["_metadata_normalization_issues"] = metadata_issues
            if status == "VERIFIED":
                if _blank(row.get("source_file")):
                    raise SourceValidationError("verified source file is blank")
                if _blank(row.get("exam_version")):
                    raise SourceValidationError("verified exam version is blank")
                if _blank(row.get("year")):
                    raise SourceValidationError("verified year is blank")
            try:
                if not _valid_calendar_year(normalized_year):
                    raise SourceValidationError("year must be a four-digit calendar year")
                year = float(normalized_year)
            except SourceValidationError:
                # Review-only sources may retain an unreadable calendar year;
                # they remain in the registry but cannot become formal years.
                if status not in {"DRAFT-UNVERIFIED", "BLOCKED"}:
                    raise
                year = None
            question_count = _number(row.get("question_count"), integer=True, minimum=0)
            total_points = _number(row.get("total_points"), minimum=0)
            if row.get("processed_state") not in {"CANONICAL", "DUPLICATE"}:
                raise SourceValidationError("invalid processed state")
            sid = row["source_id"]
            if sid in registry:
                _error(errors, "SOURCE_REGISTRY_DUPLICATE_ID")
            else:
                registry[sid] = dict(
                    row,
                    source_duplicate_group=duplicate_group,
                    _year=None if year is None else int(year),
                    _question_count=int(question_count),
                    _total_points=float(total_points),
                )
        except SourceValidationError:
            _error(errors, "SOURCE_REGISTRY_FIELD_INVALID")
            _error(errors, "SOURCE_REGISTRY_NUMERIC_INVALID")
    return registry


def _validate_question_rows(rows: list[dict[str, object]], errors: list[str]) -> list[dict[str, object]]:
    questions: list[dict[str, object]] = []
    seen: set[object] = set()
    for row in rows:
        try:
            _optional_text(row.get("question_id"), required=True)
            _optional_text(row.get("source_id"), required=True)
            status = row.get("digitization_status")
            if status not in {"VERIFIED", "DRAFT-UNVERIFIED", "BLOCKED"}:
                raise SourceValidationError("invalid digitization status")
            metadata_issues: list[str] = []
            normalized_year = _normalize_review_year(row.get("year"), status, metadata_issues)
            row["year"] = normalized_year
            row["exam_version"] = _normalize_review_text(row.get("exam_version"), "exam_version", status, metadata_issues)
            row["source_file"] = _normalize_review_text(row.get("source_file"), "source_file", status, metadata_issues)
            year = None
            if not _blank(normalized_year):
                try:
                    if not _valid_calendar_year(normalized_year):
                        raise SourceValidationError("year must be a four-digit calendar year")
                    year = float(normalized_year)
                except SourceValidationError:
                    if status == "VERIFIED":
                        raise
            _optional_text(row.get("exam_version"), required=status == "VERIFIED")
            if status == "VERIFIED":
                if _blank(row.get("source_file")):
                    raise SourceValidationError("verified question source file is blank")
                _optional_text(row.get("question_number"), required=True)
            elif not _blank(row.get("question_number")):
                row["question_number"] = _normalize_review_text(
                    row.get("question_number"), "question_number", status, metadata_issues
                )
            else:
                _normalize_review_text(None, "question_number", status, metadata_issues)
            _number(row.get("points"), allow_numeric_text=True, allow_blank=True, minimum=0)
            _optional_text(row.get("question_text"), required=status == "VERIFIED")
            _optional_text(row.get("primary_topic"), required=status == "VERIFIED")
            _optional_text(row.get("secondary_topics"))
            _optional_text(row.get("question_type"), required=status == "VERIFIED")
            _locator(row.get("source_page"), page=True, required=status == "VERIFIED")
            _locator(row.get("source_anchor"), required=status == "VERIFIED")
            duplicate_group = _stable_group_id(row.get("source_duplicate_group"))
            _optional_text(row.get("repeated_pattern_id"))
            _optional_text(row.get("evidence_scope"), required=status == "VERIFIED")
            _optional_text(row.get("explanation_evidence_ids"))
            if not _blank(row.get("evidence_scope")) and row.get("evidence_scope") not in {"exam-set", "course-material", "analyst-inference"}:
                raise SourceValidationError("invalid evidence scope")
            question_id = row["question_id"]
            if not isinstance(question_id, str) or not question_id:
                raise SourceValidationError("question ID is invalid")
            if year is not None and not _blank(row.get("exam_version")) and not _blank(row.get("question_number")) and not metadata_issues:
                expected_id = f"{int(year)}-{row['exam_version']}-{row['question_number']}"
                if len(str(int(year))) != 4 or len(expected_id.split("-", 2)) != 3 or not (
                    question_id == expected_id or question_id.startswith(expected_id + "-")
                ):
                    _error(errors, "QUESTION_ID_FORMAT_INVALID")
                    _error(errors, "QUESTION_ID_SOURCE_MISMATCH")
                    raise SourceValidationError("question ID is inconsistent with source fields")
            if status == "VERIFIED" and (
                any(_blank(row.get(field)) for field in ("question_text", "primary_topic", "question_type", "points", "source_page", "source_anchor"))
                or float(_number(row.get("points"), allow_numeric_text=True, minimum=0) or 0) <= 0
            ):
                raise SourceValidationError("verified question has incomplete formal fields")
            for field, value in row.items():
                if field not in QUESTION_BASE_HEADERS and value is not None and not isinstance(value, (str, int, float, bool)):
                    raise SourceValidationError("course-specific question field has invalid value")
            qid = question_id
            if qid in seen:
                _error(errors, "QUESTIONS_DUPLICATE_ID")
            seen.add(qid)
            raw_page = row.get("source_page")
            page = int(raw_page) if isinstance(raw_page, (int, float)) and not isinstance(raw_page, bool) and float(raw_page).is_integer() else raw_page
            normalized = dict(
                row,
                source_duplicate_group=duplicate_group,
                _metadata_normalization_issues=metadata_issues,
                _year=None if year is None else int(year),
                _page=page,
                _points=None if _blank(row.get("points")) else float(_number(row.get("points"), allow_numeric_text=True, minimum=0)),
            )
            questions.append(normalized)
        except SourceValidationError:
            _error(errors, "SOURCE_QUESTION_FIELD_INVALID")
    return questions


def _validate_taxonomy_rows(rows: list[dict[str, object]], errors: list[str]) -> dict[str, dict[str, object]]:
    taxonomy: dict[str, dict[str, object]] = {}
    required_explanation_fields = {
        "topic_definition", "tested_capability", "prerequisites", "core_methods",
        "key_points", "difficult_points", "common_error_modes",
    }
    for row in rows:
        try:
            for field in HEADERS["Knowledge Taxonomy"]:
                _optional_text(row.get(field), required=field == "canonical_topic")
            if any(_blank(row.get(field)) for field in required_explanation_fields):
                _error(errors, "TAXONOMY_REQUIRED_FIELD_MISSING")
                raise SourceValidationError("taxonomy explanation field is blank")
            if row.get("canonical_topic") in taxonomy:
                _error(errors, "KNOWLEDGE_TAXONOMY_DUPLICATE_TOPIC")
            if row.get("status") not in {"VERIFIED", "DRAFT-UNVERIFIED", "BLOCKED"}:
                raise SourceValidationError("invalid taxonomy status")
            if row.get("evidence_scope") not in {"exam-set", "course-material", "analyst-inference"}:
                raise SourceValidationError("invalid taxonomy evidence scope")
            if _blank(row.get("topic_definition")):
                _error(errors, "TAXONOMY_REQUIRED_FIELD_MISSING")
            _semi(row.get("explanation_evidence_ids"))
            topic = row["canonical_topic"]
            taxonomy.setdefault(topic, dict(row))
        except SourceValidationError:
            _error(errors, "KNOWLEDGE_TAXONOMY_FIELD_INVALID")
    return taxonomy


def _validate_review_rows(rows: list[dict[str, object]], errors: list[str]) -> list[dict[str, object]]:
    reviews: list[dict[str, object]] = []
    seen: set[object] = set()
    for row in rows:
        try:
            for field in HEADERS["Review Required"]:
                _optional_text(row.get(field), required=field in {"review_id", "question_id", "source_id", "issue_type", "evidence", "status"})
            if row.get("status") not in {"OPEN", "RESOLVED"}:
                raise SourceValidationError("invalid review status")
            if row.get("status") == "RESOLVED" and _blank(row.get("resolution")):
                raise SourceValidationError("resolved review needs a resolution")
            if row.get("status") == "OPEN" and not _blank(row.get("resolution")):
                raise SourceValidationError("open review cannot have a resolution")
            if row.get("review_id") in seen:
                _error(errors, "REVIEW_REQUIRED_DUPLICATE_ID")
            seen.add(row.get("review_id"))
            reviews.append(dict(row))
        except SourceValidationError:
            _error(errors, "REVIEW_REQUIRED_ROW_INVALID")
    return reviews


def _custom_review_is_grounded(
    review: dict[str, object],
    question: dict[str, object] | None,
    registry: dict[str, dict[str, object]],
    taxonomy: dict[str, dict[str, object]],
) -> bool:
    """Accept incremental review states only when source records support them."""
    if question is None:
        return False
    issue = _text(review.get("issue_type")).strip()
    source = registry.get(question.get("source_id"))
    if issue in {"metadata", "metadata_mismatch", "source_metadata"}:
        if question.get("digitization_status") != "VERIFIED" or not source or source.get("status") != "VERIFIED":
            return True
        return any(
            not _strict_equal(question.get(question_field), source.get(source_field))
            for question_field, source_field in (
                ("_year", "_year"),
                ("exam_version", "exam_version"),
                ("source_file", "source_file"),
                ("source_duplicate_group", "source_duplicate_group"),
            )
        )
    if issue in {"duplicate", "duplicate_upload"}:
        if not source:
            return False
        group = source.get("source_duplicate_group")
        # A duplicate review may explicitly ground a question/source
        # duplicate-group identity mismatch.  It does not cover unrelated
        # metadata mismatches; those require a metadata review of their own.
        if not _strict_equal(question.get("source_duplicate_group"), group):
            return True
        canonical = [
            source_id
            for source_id, candidate in registry.items()
            if candidate.get("status") == "VERIFIED"
            and candidate.get("processed_state") == "CANONICAL"
            and candidate.get("source_duplicate_group") == group
        ]
        return source.get("processed_state") == "DUPLICATE" or len(canonical) != 1
    if issue == "taxonomy":
        topic = _text(question.get("primary_topic")).strip()
        return not topic or topic not in taxonomy or taxonomy.get(topic, {}).get("status") != "VERIFIED"
    if issue in {"classification", "classification_status", "resolution"}:
        # Classification/resolution is an analyst workflow; the immutable
        # question/source reference is the provenance for the open state.
        return bool(_text(question.get("question_id")).strip() and source is not None)
    return False


def _resolved_review_resolution(
    review: dict[str, object],
    question: dict[str, object],
    source: dict[str, object],
    taxonomy: dict[str, dict[str, object]],
    registry: dict[str, dict[str, object]],
) -> str | None:
    """Return the only resolution text accepted for a resolved review.

    A free-form resolution is not evidence.  The immutable source state must
    be repeated in an issue-specific, deterministic statement so a resolved
    row cannot hide a still-mismatched field or invent a historical claim.
    """
    issue = _text(review.get("issue_type")).strip()
    topic = _text(question.get("primary_topic")).strip()
    if issue in FORMAL_RESOLVED_ISSUES:
        if issue in {"missing_source_page", "invalid_value_source_page"}:
            value = question.get("_page")
            field = "source_page"
        elif issue in {"missing_source_anchor", "invalid_value_source_anchor"}:
            value = question.get("source_anchor")
            field = "source_anchor"
        elif issue in {"missing_points", "invalid_value_points"}:
            value = question.get("_points")
            field = "points"
        else:
            field = {
                "missing_question_text": "question_text",
                "missing_primary_topic": "primary_topic",
                "missing_question_type": "question_type",
                "missing_evidence_scope": "evidence_scope",
                "non_exam_evidence_scope": "evidence_scope",
            }[issue]
            value = question.get(field)
        if _blank(value):
            return None
        return f"resolved:{issue}:{field}={_text(value)}"
    if issue in {"metadata", "metadata_mismatch", "source_metadata"}:
        return (
            f"resolved:{issue}:year={source.get('_year')};exam_version={_text(source.get('exam_version'))};"
            f"source_file={_text(source.get('source_file'))};source_duplicate_group={_text(source.get('source_duplicate_group'))}"
        )
    if issue in {"duplicate", "duplicate_upload"}:
        canonical_count = sum(
            1
            for candidate in registry.values()
            if candidate.get("status") == "VERIFIED"
            and candidate.get("processed_state") == "CANONICAL"
            and candidate.get("source_duplicate_group") == source.get("source_duplicate_group")
        )
        return f"resolved:{issue}:processed_state={_text(source.get('processed_state'))};canonical_count={canonical_count}"
    if issue == "taxonomy":
        status = _text(taxonomy.get(topic, {}).get("status")) if topic in taxonomy else "MISSING"
        return f"resolved:{issue}:topic={topic};taxonomy_status={status}"
    if issue in {"classification", "classification_status"}:
        status = _text(taxonomy.get(topic, {}).get("status")) if topic in taxonomy else "MISSING"
        return f"resolved:{issue}:topic={topic};taxonomy_status={status}"
    return None


def _resolved_review_is_grounded(
    review: dict[str, object],
    question: dict[str, object] | None,
    registry: dict[str, dict[str, object]],
    taxonomy: dict[str, dict[str, object]],
    row_reasons: list[str],
) -> bool:
    """Validate a RESOLVED row from current source state, never its prose."""
    if question is None:
        return False
    source = registry.get(question.get("source_id"))
    if source is None:
        return False
    issue = _text(review.get("issue_type")).strip()
    if issue in row_reasons:
        # The exact issue is still present; resolution cannot close it.
        return False
    if issue in FORMAL_RESOLVED_ISSUES:
        # A resolved formal-field row is valid only when the canonical review
        # evidence identifies the original defect and the deterministic
        # resolution repeats the corrected current value.  A free-form
        # resolution must never be able to hide a still-missing field.
        if _text(review.get("evidence")) != _REVIEW_EVIDENCE.get(issue):
            return False
        expected = _resolved_review_resolution(review, question, source, taxonomy, registry)
        if expected is None:
            return False
    elif issue in {"metadata", "metadata_mismatch", "source_metadata"}:
        fields = (("_year", "_year"), ("exam_version", "exam_version"), ("source_file", "source_file"))
        if any(not _strict_equal(question.get(qfield), source.get(sfield)) for qfield, sfield in fields):
            return False
        if question.get("digitization_status") != "VERIFIED" or source.get("status") != "VERIFIED":
            return False
    elif issue in {"duplicate", "duplicate_upload"}:
        if not _strict_equal(question.get("source_duplicate_group"), source.get("source_duplicate_group")):
            return False
        canonical_count = sum(
            1
            for candidate in registry.values()
            if candidate.get("status") == "VERIFIED"
            and candidate.get("processed_state") == "CANONICAL"
            and candidate.get("source_duplicate_group") == source.get("source_duplicate_group")
        )
        if canonical_count != 1:
            return False
    elif issue in {"taxonomy", "classification", "classification_status"}:
        topic = _text(question.get("primary_topic")).strip()
        if not topic or taxonomy.get(topic, {}).get("status") != "VERIFIED":
            return False
    else:
        return False
    expected = _resolved_review_resolution(review, question, source, taxonomy, registry)
    return expected is not None and _text(review.get("resolution")) == expected


def _validate_source_relations(registry: dict[str, dict[str, object]], questions: list[dict[str, object]], taxonomy: dict[str, dict[str, object]], reviews: list[dict[str, object]], errors: list[str]) -> None:
    by_source: dict[str, list[dict[str, object]]] = defaultdict(list)
    review_by_question: dict[str, list[dict[str, object]]] = defaultdict(list)
    for review in reviews:
        review_by_question[str(review.get("question_id"))].append(review)
    for question in questions:
        sid = question.get("source_id")
        source = registry.get(sid)
        if source is None:
            _error(errors, "SOURCE_QUESTION_REFERENCE_INVALID")
            continue
        by_source[sid].append(question)
        for qfield, sfield in (("_year", "_year"), ("exam_version", "exam_version"), ("source_file", "source_file"), ("source_duplicate_group", "source_duplicate_group")):
            if not _strict_equal(question.get(qfield), source.get(sfield)):
                # Reviews are field-specific.  A duplicate review may cover
                # only source_duplicate_group identity; metadata reviews may
                # cover year/version/file locators, never duplicate identity.
                allowed_review_types = (
                    {"duplicate", "duplicate_upload"}
                    if qfield == "source_duplicate_group"
                    else {"metadata", "metadata_mismatch", "source_metadata"}
                )
                matching_review = any(
                    review.get("status") == "OPEN"
                    and review.get("issue_type") in allowed_review_types
                    for review in review_by_question.get(str(question.get("question_id")), [])
                )
                if not matching_review:
                    _error(errors, "SOURCE_QUESTION_METADATA_MISMATCH")
        # Review-only malformed year/version/number metadata may not provide
        # enough information to reconstruct the stable question ID.  Its
        # generated OPEN metadata review grounds the defect; verified rows
        # retain the strict source/ID identity check.
        if question.get("_year") is not None and not question.get("_metadata_normalization_issues"):
            expected_base = f"{question.get('_year')}-{question.get('exam_version')}-{question.get('question_number')}"
            question_id = _text(question.get("question_id"))
            if source.get("processed_state") == "DUPLICATE":
                source_tail = _text(question.get("source_id"))[4:] if _text(question.get("source_id")).startswith("SRC-") else _text(question.get("source_id"))
                suffix = source_tail.split("-", 1)[1] if "-" in source_tail else ""
                allowed_id = expected_base + (f"-{suffix}" if suffix else "")
                if question_id != allowed_id:
                    _error(errors, "QUESTION_ID_SOURCE_MISMATCH")
            elif question_id != expected_base:
                _error(errors, "QUESTION_ID_SOURCE_MISMATCH")
    for sid, source in registry.items():
        linked = by_source.get(sid, [])
        known_points = sum(float(question["_points"]) for question in linked if question.get("_points") is not None)
        if source["_question_count"] != len(linked) or abs(known_points - source["_total_points"]) > ACCOUNTING_TOLERANCE:
            _error(errors, "SOURCE_REGISTRY_TOTAL_MISMATCH")
    question_by_id = {question.get("question_id"): question for question in questions}
    for review in reviews:
        question = question_by_id.get(review.get("question_id"))
        if question is None or question.get("source_id") != review.get("source_id"):
            _error(errors, "REVIEW_REQUIRED_ROW_INVALID")
    # The review source is authoritative only for a question that is actually
    # excluded by source eligibility.  A syntactically valid row for an
    # eligible question is still independently unsupported.
    reasons, eligible, _canonical = _eligibility(questions, registry, taxonomy)
    eligible_topics = {_text(question.get("primary_topic")).strip() for question in eligible if _text(question.get("primary_topic")).strip()}
    for topic in eligible_topics:
        if topic not in taxonomy:
            _error(errors, "KNOWLEDGE_TAXONOMY_TOPIC_MISSING")
    question_topics = {_text(question.get("primary_topic")).strip() for question in questions if _text(question.get("primary_topic")).strip()}
    taxonomy_only_blocked = (
        not questions
        and bool(taxonomy)
        and all(item.get("status") == "BLOCKED" for item in taxonomy.values())
    )
    if not taxonomy_only_blocked:
        for topic in taxonomy:
            if topic not in question_topics:
                _error(errors, "KNOWLEDGE_TAXONOMY_TOPIC_UNSUPPORTED")
    for review in reviews:
        row_reasons = reasons.get(review.get("question_id"), [])
        issue = review.get("issue_type")
        if review.get("status") == "RESOLVED":
            if not _resolved_review_is_grounded(
                review,
                question_by_id.get(review.get("question_id")),
                registry,
                taxonomy,
                row_reasons,
            ):
                _error(errors, "REVIEW_REQUIRED_RESOLVED_UNGROUNDED")
            continue
        if issue in CUSTOM_REVIEW_ISSUES and _custom_review_is_grounded(review, question_by_id.get(review.get("question_id")), registry, taxonomy):
            continue
        if not row_reasons:
            _error(errors, "REVIEW_REQUIRED_UNSUPPORTED")
            _error(errors, "REVIEW_REQUIRED_ROW_SET_MISMATCH")
        elif issue not in row_reasons or issue not in _REVIEW_EVIDENCE:
            _error(errors, "REVIEW_REQUIRED_UNSUPPORTED")
            _error(errors, "REVIEW_REQUIRED_ROW_SET_MISMATCH")


def _eligibility(
    questions: list[dict[str, object]],
    registry: dict[str, dict[str, object]],
    taxonomy: dict[str, dict[str, object]] | None = None,
) -> tuple[dict[str, list[str]], list[dict[str, object]], set[str]]:
    candidates: dict[str, list[str]] = defaultdict(list)
    for sid, source in registry.items():
        if source.get("status") == "VERIFIED" and source.get("processed_state") == "CANONICAL":
            candidates[_text(source.get("source_duplicate_group"))].append(sid)
    canonical = {members[0] for members in candidates.values() if len(members) == 1}
    reasons: dict[str, list[str]] = {}
    eligible: list[dict[str, object]] = []
    for question in questions:
        why: list[str] = []
        for field in ("question_text", "source_file", "source_page", "source_anchor", "primary_topic", "question_type", "points"):
            value = question.get(field)
            if field == "source_page":
                value = question.get("_page")
            elif field == "points":
                value = question.get("_points")
            if _blank(value):
                why.append("missing_" + field)
        points = question.get("_points")
        if points is not None and (not _finite(points) or float(points) <= 0):
            why.append("invalid_value_points")
        if "evidence_scope" in question:
            scope = question.get("evidence_scope")
            if _blank(scope):
                why.append("missing_evidence_scope")
            elif scope != "exam-set":
                why.append("non_exam_evidence_scope")
        if question.get("digitization_status") != "VERIFIED":
            why.append("question_not_verified")
        group = question.get("source_duplicate_group")
        if _blank(group):
            why.append("missing_source_duplicate_group")
        source = registry.get(question.get("source_id"))
        if source is None:
            why.append("source_not_in_registry")
        else:
            if source.get("status") != "VERIFIED":
                why.append("source_not_verified")
            if not _blank(group) and group != source.get("source_duplicate_group"):
                why.append("source_duplicate_group_mismatch")
            if question.get("source_id") not in canonical:
                why.append("source_not_canonical")
        topic = _text(question.get("primary_topic")).strip()
        if taxonomy and taxonomy.get(topic, {}).get("status") == "BLOCKED":
            why.append("taxonomy_blocked")
        qid = _text(question.get("question_id"))
        reasons[qid] = why
        if not why:
            eligible.append(question)
    return reasons, eligible, canonical


def _resolved_duplicate_exclusion(question: dict[str, object], reasons: list[str], registry: dict[str, dict[str, object]]) -> bool:
    if reasons != ["source_not_canonical"]:
        return False
    source = registry.get(question.get("source_id"))
    if not source or source.get("status") != "VERIFIED" or source.get("processed_state") != "DUPLICATE":
        return False
    group = source.get("source_duplicate_group")
    canonical = [sid for sid, candidate in registry.items() if candidate.get("status") == "VERIFIED" and candidate.get("processed_state") == "CANONICAL" and candidate.get("source_duplicate_group") == group]
    return len(canonical) == 1


def _try_calendar_year(value: object) -> int | None:
    try:
        return _calendar_year(value)
    except (SourceValidationError, TypeError, ValueError):
        return None


def _generated_metadata_reviews(
    questions: list[dict[str, object]],
    registry: dict[str, dict[str, object]],
    existing_reviews: list[dict[str, object]] | None = None,
) -> list[list[object]]:
    """Independent counterpart of the loader's automatic metadata review projection."""
    existing = {
        (str(row.get("question_id")), str(row.get("source_id")))
        for row in existing_reviews or []
        if row.get("status") == "OPEN"
        and row.get("issue_type") in {"metadata", "metadata_mismatch", "source_metadata"}
        and not str(row.get("review_id", "")).startswith("REV-AUTO-METADATA-")
    }
    by_source: dict[str, list[dict[str, object]]] = defaultdict(list)
    for question in questions:
        by_source[str(question.get("source_id"))].append(question)
    generated: list[list[object]] = []
    for source_id in sorted(registry):
        source = registry[source_id]
        if source.get("status") not in {"DRAFT-UNVERIFIED", "BLOCKED"}:
            continue
        source_year = _try_calendar_year(source.get("_year"))
        for question in sorted(by_source.get(source_id, []), key=lambda row: str(row.get("question_id"))):
            source_issues = source.get("_metadata_normalization_issues") if isinstance(source.get("_metadata_normalization_issues"), list) else []
            question_issues = question.get("_metadata_normalization_issues") if isinstance(question.get("_metadata_normalization_issues"), list) else []
            fields: list[str] = list(source_issues)
            fields.extend(field for field in question_issues if field not in fields)
            if (source_year is None or question.get("_year") != source_year) and "year" not in fields:
                fields.append("year")
            for question_field, source_field in (
                ("exam_version", "exam_version"),
                ("source_file", "source_file"),
            ):
                if question.get(question_field) != source.get(source_field) and source_field not in fields:
                    fields.append(source_field)
            if source.get("status") in {"DRAFT-UNVERIFIED", "BLOCKED"}:
                for field in ("source_file", "exam_version"):
                    if _blank(source.get(field)) and field not in fields:
                        fields.append(field)
            if not fields:
                continue
            key = (str(question.get("question_id")), source_id)
            if key in existing:
                continue
            generated.append([
                f"REV-AUTO-METADATA-{source_id}-{question.get('question_id')}",
                question.get("question_id"), source_id, "metadata",
                f"Source metadata mismatch for {source_id}: {', '.join(sorted(set(fields)))}.",
                "OPEN", None,
            ])
    return generated


def _safe_divide(numerator: float, denominator: float) -> float:
    return numerator / denominator if denominator else 0.0


def _calendar_year(value: object) -> int:
    if not _valid_calendar_year(value):
        raise SourceValidationError("year must be a four-digit calendar year")
    return int(value)


def _question_evidence_ids(question: dict[str, object]) -> list[str]:
    return sorted(set(_semi(question.get("explanation_evidence_ids"))))


def _evidence_ids(rows: list[dict[str, object]]) -> list[str]:
    values: set[str] = set()
    for row in rows:
        values.update(_question_evidence_ids(row))
    return sorted(values)


def _dominant(distribution: dict[str, int]) -> str | None:
    return sorted(distribution, key=lambda key: (-distribution[key], key))[0] if distribution else None


def _canonical_state(
    questions: list[dict[str, object]],
    registry: dict[str, dict[str, object]],
    taxonomy: dict[str, dict[str, object]],
    config: dict[str, Any],
    reviews: list[dict[str, object]] | None = None,
) -> dict[str, Any]:
    reasons, eligible, canonical = _eligibility(questions, registry, taxonomy)
    generated_review_rows = _generated_metadata_reviews(questions, registry, reviews)
    generated_keys = {(str(row[1]), str(row[2])) for row in generated_review_rows}
    generated_review_rows.extend(
        [
            [row.get(field) for field in HEADERS["Review Required"]]
            for row in (reviews or [])
            if str(row.get("review_id", "")).startswith("REV-AUTO-METADATA-")
            and row.get("issue_type") == "metadata"
            and (str(row.get("question_id")), str(row.get("source_id"))) not in generated_keys
        ]
    )
    # Keep a deterministic, duplicate-free order when an auto row is already
    # materialized in the workbook and therefore absent from the missing-row
    # projection above.
    generated_review_rows = list({tuple(row): row for row in generated_review_rows}.values())
    generated_review_rows.sort(key=lambda row: (str(row[1]), str(row[2]), str(row[3]), str(row[0])))
    topics = sorted({_text(question.get("primary_topic")).strip() for question in questions if _text(question.get("primary_topic")).strip()})
    if not questions and taxonomy and all(item.get("status") == "BLOCKED" for item in taxonomy.values()):
        topics = sorted(topic for topic in taxonomy if _text(topic).strip())
    source_years = {
        sid: source.get("_year")
        for sid, source in registry.items()
        if source.get("_year") is not None
    }
    canonical_years = {
        sid: source_years[sid]
        for sid in canonical
        if sid in source_years
    }
    all_years = sorted(set(source_years.values()))
    eligible_years = set(canonical_years.values())
    by_topic: dict[str, list[dict[str, object]]] = defaultdict(list)
    for question in eligible:
        by_topic[_text(question.get("primary_topic")).strip()].append(question)
    all_points = float(sum(float(question["_points"]) for question in eligible))
    raw: dict[str, dict[str, Any]] = {}
    for topic in topics:
        rows = by_topic.get(topic, [])
        points = [float(question["_points"]) for question in rows]
        covered_sources = {str(question["source_id"]) for question in rows}
        covered_years = {canonical_years[sid] for sid in covered_sources}
        type_distribution = dict(sorted(Counter(str(question["question_type"]) for question in rows).items()))
        type_point_totals: dict[str, float] = defaultdict(float)
        for question in rows:
            type_point_totals[str(question["question_type"])] += float(question["_points"])
        raw[topic] = {
            "topic": topic,
            "question_count": len(rows),
            "paper_count": len(covered_sources),
            "year_count": len(covered_years),
            "eligible_paper_count": len(canonical),
            "eligible_year_count": len(eligible_years),
            "paper_coverage": _safe_divide(len(covered_sources), len(canonical)),
            "year_coverage": _safe_divide(len(covered_years), len(eligible_years)),
            "density": _safe_divide(len(rows), len(canonical)),
            "cumulative_points": sum(points),
            "average_points": _safe_divide(sum(points), len(points)),
            "max_points": max(points, default=0.0),
            "point_share": _safe_divide(sum(points), all_points),
            "type_distribution": type_distribution,
            "type_point_totals": dict(sorted(type_point_totals.items())),
            "type_diversity": len(type_distribution),
            "most_recent_year": max(covered_years, default=None),
            "continuity_years": sorted(covered_years),
            "repeated_pattern_ids": sorted({str(question["repeated_pattern_id"]) for question in rows if not _blank(question.get("repeated_pattern_id"))}),
            "question_ids": sorted(str(question["question_id"]) for question in rows),
            "evidence_ids": _evidence_ids(rows),
        }
    for field, normalized in (("density", "density_norm"), ("point_share", "point_share_norm"), ("average_points", "average_points_norm"), ("max_points", "max_points_norm"), ("type_diversity", "type_diversity_norm")):
        maximum = max((float(item[field]) for item in raw.values()), default=0.0)
        for item in raw.values():
            item[normalized] = _safe_divide(float(item[field]), maximum)

    year_rows: dict[str, list[dict[str, Any]]] = {}
    metric_weights = config["trend_settings"]["metric_weights"]
    for topic in topics:
        previous_form: str | None = None
        has_preceding = False
        items: list[dict[str, Any]] = []
        for year in all_years:
            source_ids = {sid for sid, source_year in canonical_years.items() if source_year == year}
            available = bool(source_ids)
            year_questions = [question for question in eligible if str(question["source_id"]) in source_ids]
            topic_questions = [question for question in year_questions if _text(question["primary_topic"]).strip() == topic]
            total_points = sum(float(question["_points"]) for question in year_questions)
            topic_points = sum(float(question["_points"]) for question in topic_questions)
            distribution = dict(sorted(Counter(str(question["question_type"]) for question in topic_questions).items()))
            dominant_form = _dominant(distribution)
            transition = None
            if available and has_preceding and dominant_form != previous_form:
                transition = f"{previous_form} -> {dominant_form}"
            if available:
                previous_form = dominant_form
                has_preceding = True
            question_share = _safe_divide(len(topic_questions), len(year_questions)) if available else None
            point_share = _safe_divide(topic_points, total_points) if available else None
            items.append({
                "topic": topic,
                "year": year,
                "eligible": available,
                "availability": "eligible" if available else "unavailable",
                "eligible_paper_count": len(source_ids),
                "total_eligible_question_count": len(year_questions) if available else None,
                "topic_question_count": len(topic_questions) if available else None,
                "question_share": question_share,
                "total_known_paper_points": total_points if available else None,
                "topic_known_points": topic_points if available else None,
                "point_share": point_share,
                "type_distribution": distribution,
                "form_distribution": distribution,
                "dominant_form": dominant_form,
                "form_transition": transition,
                "question_ids": sorted(str(question["question_id"]) for question in topic_questions),
                "evidence_ids": _evidence_ids(topic_questions),
                "trend_value": float(metric_weights["question_share"]) * question_share + float(metric_weights["point_share"]) * point_share if available else None,
            })
        observed = sorted((item for item in items if item["eligible"] and item["trend_value"] is not None), key=lambda item: item["year"])
        values = [(float(item["year"]), float(item["trend_value"])) for item in observed]
        if len(values) < 2:
            slope = 0.0
        else:
            mean_x = sum(x for x, _ in values) / len(values)
            mean_y = sum(y for _, y in values) / len(values)
            denominator = sum((x - mean_x) ** 2 for x, _ in values)
            slope = _safe_divide(sum((x - mean_x) * (y - mean_y) for x, y in values), denominator)
        nonzero_indices = [index for index, (_, value) in enumerate(values) if value > 0]
        intermittent = bool(nonzero_indices and any(value <= 0 for _, value in values))
        minimum = int(config["trend_settings"]["minimum_observed_years"])
        threshold = float(config["trend_settings"]["slope_threshold"])
        if len(values) < minimum:
            label = "样本不足"
        elif intermittent:
            label = "间歇"
        elif slope >= threshold:
            label = "上升"
        elif slope <= -threshold:
            label = "下降"
        else:
            label = "稳定"
        year_rows[topic] = items
        raw[topic]["slope"] = slope
        raw[topic]["trend_label"] = label
        raw[topic]["observed_year_count"] = len(values)
        raw[topic]["trend_observed_years"] = [int(year) for year, _ in values]
        raw[topic]["trend_form_transitions"] = [{"year": item["year"], "transition": item["form_transition"]} for item in observed if item.get("form_transition")]

    for topic, item in raw.items():
        item["cumulative_points"] = float(item["cumulative_points"])
        point_total = float(item["cumulative_points"])
        type_weights = config["question_type_weights"]
        point_totals = item["type_point_totals"]
        known_points = sum(float(value) for form, value in point_totals.items() if form in type_weights)
        item["unknown_question_types"] = sorted(form for form in point_totals if form not in type_weights)
        item["form_complexity"] = _safe_divide(sum(float(value) * float(type_weights[form]) for form, value in point_totals.items() if form in type_weights), point_total) if known_points else 0.0
        item["advanced_form_share"] = _safe_divide(sum(float(value) for form, value in point_totals.items() if form in type_weights and float(type_weights[form]) >= float(config["advanced_form_minimum"])), point_total)
        frequency = config["frequency_weights"]
        points = config["point_weights"]
        forms = config["form_weights"]
        item["frequency_score"] = float(config["score_weights"]["frequency"]) * (float(frequency["paper_coverage"]) * float(item["paper_coverage"]) + float(frequency["year_coverage"]) * float(item["year_coverage"]) + float(frequency["density_norm"]) * float(item["density_norm"]))
        item["point_score"] = float(config["score_weights"]["points"]) * (float(points["point_share_norm"]) * float(item["point_share_norm"]) + float(points["average_points_norm"]) * float(item["average_points_norm"]) + float(points["max_points_norm"]) * float(item["max_points_norm"]))
        item["form_score"] = float(config["score_weights"]["forms"]) * (float(forms["form_complexity"]) * float(item["form_complexity"]) + float(forms["type_diversity_norm"]) * float(item["type_diversity_norm"]) + float(forms["advanced_form_share"]) * float(item["advanced_form_share"]))
        item["importance_score"] = item["frequency_score"] + item["point_score"] + item["form_score"]
        item["published_scores"] = {key: round(float(item[key]), 2) for key in ("frequency_score", "point_score", "form_score", "importance_score")}
        thresholds = config["tier_thresholds"]
        item["tier"] = next(label for label in ("核心必掌握", "高优先级", "中优先级", "低频补漏") if item["importance_score"] >= float(thresholds[label]))
        topic_reasons: set[str] = set()
        for question in questions:
            if _text(question.get("primary_topic")).strip() != topic:
                continue
            row_reasons = reasons.get(str(question["question_id"]), [])
            if not _resolved_duplicate_exclusion(question, row_reasons, registry):
                topic_reasons.update(row_reasons)
        topic_reasons.update(f"unknown_question_type:{kind}" for kind in item["unknown_question_types"])
        question_topics = {
            str(question.get("question_id")): _text(question.get("primary_topic")).strip()
            for question in questions
        }
        review_issue_types = set(CUSTOM_REVIEW_ISSUES)
        if not eligible:
            review_issue_types.update(EXPLICIT_REVIEW_ISSUES)
        for review in reviews or []:
            if review.get("status") == "OPEN" and review.get("issue_type") in review_issue_types:
                if question_topics.get(str(review.get("question_id"))) == topic:
                    topic_reasons.add(f"review_required:{review.get('issue_type')}")
        item["review_reasons"] = sorted(topic_reasons)
        low = config["low_confidence_minimums"]
        low_confidence = int(item["paper_count"]) < int(low["papers"]) or int(item["year_count"]) < int(low["years"])
        item["analysis_confidence"] = "LOW" if low_confidence else "HIGH"
        explicit_review = any(reason.startswith("review_required:") for reason in item["review_reasons"])
        if not eligible:
            # Match the compute contract: absent usable evidence is BLOCKED;
            # an explicitly recorded OPEN review overrides that state only
            # for its referenced topic.
            item["score_status"] = "REVIEW_REQUIRED" if explicit_review else "BLOCKED"
        elif "taxonomy_blocked" in item["review_reasons"]:
            item["score_status"] = "BLOCKED"
        elif not item["question_count"]:
            item["score_status"] = "REVIEW_REQUIRED" if item["review_reasons"] else "BLOCKED"
        elif item["review_reasons"]:
            item["score_status"] = "REVIEW_REQUIRED"
        elif low_confidence:
            item["score_status"] = "LOW_CONFIDENCE"
        else:
            item["score_status"] = "SCORED"
        item["year_series"] = year_rows[topic]
        item["trend"] = {"slope": item["slope"], "label": item["trend_label"], "observed_years": item["trend_observed_years"], "form_transitions": item["trend_form_transitions"]}
    topic_order = sorted(raw, key=lambda topic: (-float(raw[topic]["importance_score"]), -float(raw[topic]["cumulative_points"]), -float(raw[topic]["paper_coverage"]), -int(raw[topic]["question_count"]), topic))
    for rank, topic in enumerate(topic_order, 1):
        raw[topic]["rank"] = rank
    analysis_topics: dict[str, dict[str, Any]] = {}
    for topic, item in raw.items():
        analysis_topics[topic] = {
            key: item[key] for key in (
                "topic", "question_count", "paper_count", "year_count", "eligible_paper_count", "eligible_year_count", "paper_coverage", "year_coverage", "density", "cumulative_points", "average_points", "max_points", "point_share", "type_distribution", "type_point_totals", "type_diversity", "most_recent_year", "continuity_years", "repeated_pattern_ids", "question_ids", "evidence_ids", "density_norm", "point_share_norm", "average_points_norm", "max_points_norm", "type_diversity_norm", "unknown_question_types", "form_complexity", "advanced_form_share", "frequency_score", "point_score", "form_score", "importance_score", "tier", "published_scores", "score_status", "analysis_confidence", "review_reasons", "year_series", "trend", "rank",
            )
        }
    analysis = {
        "analysis_config": config,
        "topics": {topic: analysis_topics[topic] for topic in topics},
        "topic_order": topic_order,
        "eligible_source_ids": sorted(canonical),
        "eligibility_exclusions": {qid: reasons[qid] for qid in sorted(reasons) if reasons[qid]},
        "analysis_state": (
            "BLOCKED"
            if not raw or all(item["score_status"] in {"BLOCKED", "NOT_SCORED"} for item in raw.values())
            else "REVIEW_REQUIRED"
            if any(item["score_status"] in {"BLOCKED", "REVIEW_REQUIRED"} for item in raw.values())
            else "VERIFIED"
        ),
    }
    if generated_review_rows:
        analysis["generated_review_rows"] = generated_review_rows
    return {"analysis": analysis, "raw": raw, "year_rows": year_rows, "questions": questions, "registry": registry, "taxonomy": taxonomy, "reviews": reviews or [], "generated_review_rows": generated_review_rows, "reasons": reasons, "eligible": eligible, "canonical": canonical, "topics": topics, "all_years": all_years}


def _expected_evidence(state: dict[str, Any]) -> list[list[object]]:
    rows: list[list[object]] = []
    taxonomy = state["taxonomy"]
    for topic in sorted(taxonomy):
        item = taxonomy[topic]
        for evidence_id in _semi(item.get("explanation_evidence_ids")):
            rows.append([
                evidence_id, topic, "taxonomy-explanation", EVIDENCE_TAXONOMY_CLAIM_TEXT, _text(item.get("evidence_scope")), "", "",
                "Knowledge Taxonomy!explanation_evidence_ids", "BLOCKED" if item.get("status") == "BLOCKED" else "DECLARED", EVIDENCE_TAXONOMY_NOTES, "", "", None, "", "", None, "", "taxonomy-declared", 0, 0,
            ])
    eligible_ids = {str(question["question_id"]) for question in state["eligible"]}
    for question in state["questions"]:
        associations = [(_text(question.get("primary_topic")), "primary-topic")]
        associations.extend((topic, "secondary-topic") for topic in _semi(question.get("secondary_topics")))
        for index, (topic, relationship) in enumerate(associations, 1):
            formal = relationship == "primary-topic" and str(question["question_id"]) in eligible_ids
            rows.append([
                f"EVID-{question['question_id']}-{index}", topic, "question-record", EVIDENCE_CLAIM_TEXT, _text(question.get("evidence_scope")) or "exam-set",
                _text(question.get("question_id")), _text(question.get("source_id")), EVIDENCE_CALCULATION_REFERENCE,
                "VERIFIED" if formal else "NON_FORMAL", EVIDENCE_SECONDARY_NOTES if relationship == "secondary-topic" else "",
                question.get("question_id"), question.get("question_text"), question.get("points"), question.get("question_type"), question.get("source_file"), question.get("source_page"), question.get("source_anchor"),
                relationship, int(formal), float(question["_points"]) if formal else 0,
            ])
    return rows


_REVIEW_EVIDENCE = {
    "missing_question_text": "Question text unavailable",
    "missing_source_page": "Source page unavailable",
    "missing_source_anchor": "Source anchor unavailable",
    "invalid_value_source_page": "Source page value invalid",
    "invalid_value_source_anchor": "Source anchor value invalid",
    "missing_primary_topic": "Primary topic unavailable",
    "missing_question_type": "Question type unavailable",
    "missing_points": "Points unreadable",
    "invalid_value_points": "Points must be a finite positive value",
    "missing_evidence_scope": "Evidence scope unavailable",
    "non_exam_evidence_scope": "Question evidence is not exam-set formal evidence",
}


def _expected_review_rows(state: dict[str, Any]) -> list[list[object]]:
    """Project deterministic review records from independently found defects.

    Review Required is not a free-form derived appendix: only unresolved
    formal-field defects produce canonical rows.  Duplicate-source and
    non-verified metadata remain represented in eligibility exclusions but do
    not invent a review row unless a formal question field is unreadable.
    """
    rows: list[list[object]] = list(state.get("generated_review_rows", []))
    # With no usable formal evidence, BLOCKED is the source-derived release
    # state.  Missing-field diagnostics remain in eligibility_exclusions but
    # do not force a generated Review Required row; an explicitly supplied
    # OPEN review can still override the affected topic.
    if not state["eligible"]:
        return rows
    ordinal = 0
    questions = {str(question["question_id"]): question for question in state["questions"]}
    for question_id in sorted(state["reasons"]):
        for reason in sorted(state["reasons"][question_id]):
            if reason not in _REVIEW_EVIDENCE:
                continue
            ordinal += 1
            question = questions[question_id]
            rows.append([
                f"REV-{ordinal}", question_id, question.get("source_id"), reason,
                _REVIEW_EVIDENCE[reason], "OPEN", None,
            ])
    return rows


def _validate_review_projection(
    actual: list[dict[str, object]],
    expected: list[list[object]],
    errors: list[str],
    *,
    allow_unusable_formal_reviews: bool = False,
) -> None:
    """Require unresolved formal defects while preserving source review history.

    Generated formal-field rows are matched by ``question_id`` and
    ``issue_type``; review IDs may remain stable across incremental runs.  Any
    additional row is allowed only after the row-level status/reference checks
    and the explicit custom-issue policy have passed.
    """
    headers = HEADERS["Review Required"]
    expected_by_key = {(str(row[1]), str(row[3])): row for row in expected}
    actual_by_key = {(str(row.get("question_id")), str(row.get("issue_type"))): row for row in actual}
    for key, wanted in expected_by_key.items():
        got = actual_by_key.get(key)
        if got is None:
            _error(errors, "REVIEW_REQUIRED_ROW_SET_MISMATCH")
            continue
        if got.get("status") != "OPEN" or _text(got.get("evidence")) != _text(wanted[4]) or not _blank(got.get("resolution")):
            _error(errors, "REVIEW_REQUIRED_ROW_SET_MISMATCH")
    for row in actual:
        key = (str(row.get("question_id")), str(row.get("issue_type")))
        if key in expected_by_key:
            continue
        if row.get("status") == "OPEN" and (
            row.get("issue_type") not in CUSTOM_REVIEW_ISSUES
            and not (allow_unusable_formal_reviews and row.get("issue_type") in _REVIEW_EVIDENCE)
        ):
            _error(errors, "REVIEW_REQUIRED_UNSUPPORTED")
            # Keep the earlier diagnostic for callers that treated Review
            # Required as an exact projection, while the custom issue policy
            # above permits legitimate incremental rows.
            _error(errors, "REVIEW_REQUIRED_ROW_SET_MISMATCH")


def _expected_topic_evidence_ids(state: dict[str, Any], evidence_rows: list[list[object]]) -> dict[str, list[str]]:
    topic_index = HEADERS["Topic Evidence"].index("canonical_topic")
    id_index = HEADERS["Topic Evidence"].index("evidence_id")
    relation_index = HEADERS["Topic Evidence"].index("relationship")
    formal_index = HEADERS["Topic Evidence"].index("formal_question_contribution")
    values: dict[str, list[str]] = defaultdict(list)
    for row in evidence_rows:
        if row[relation_index] == "primary-topic" and row[formal_index] == 1:
            values[str(row[topic_index])].append(str(row[id_index]))
    return {topic: sorted(values.get(topic, [])) for topic in state["topics"]}


def _evidence_index(evidence_rows: list[list[object]]) -> tuple[dict[str, list[list[object]]], dict[str, list[list[object]]]]:
    """Index expected evidence by declared ID and linked question ID."""
    id_index = HEADERS["Topic Evidence"].index("evidence_id")
    question_index = HEADERS["Topic Evidence"].index("question_id")
    by_id: dict[str, list[list[object]]] = defaultdict(list)
    by_question: dict[str, list[list[object]]] = defaultdict(list)
    for row in evidence_rows:
        by_id[str(row[id_index])].append(row)
        if not _blank(row[question_index]):
            by_question[str(row[question_index])].append(row)
    return by_id, by_question


def _question_evidence_aliases(question: dict[str, object]) -> set[str]:
    """Return the stable legacy aliases emitted by the question-bank schema.

    Older packages store question evidence IDs such as ``EV-2023-1`` while
    the claim-level Topic Evidence row has the deterministic ``EVID-<qid>-n``
    ID.  These aliases are accepted only when they are derivable from the
    immutable source identity; arbitrary self-declared IDs remain orphaned.
    """
    year = str(question.get("_year"))
    exam = _text(question.get("exam_version")).strip()
    number = _text(question.get("question_number")).strip()
    qid = _text(question.get("question_id")).strip()
    source_id = _text(question.get("source_id")).strip()
    source_tail = source_id[4:] if source_id.startswith("SRC-") else source_id
    return {
        f"EV-{year}-{number}",
        f"EV-{year}-{exam}-{number}",
        f"EV-{source_tail}-{number}",
        f"EV-{source_tail}",
        f"EV-{qid}",
    }


def _question_associations(question: dict[str, object]) -> list[tuple[str, str]]:
    associations = [(_text(question.get("primary_topic")).strip(), "primary-topic")]
    associations.extend((topic, "secondary-topic") for topic in _semi(question.get("secondary_topics")))
    return [(topic, relationship) for topic, relationship in associations if topic]


def _validate_question_evidence_resolution(state: dict[str, Any], evidence_rows: list[list[object]], errors: list[str]) -> None:
    """Resolve every source question evidence ID to a real claim row.

    The generated EVID rows are the canonical claim records.  Source sheets
    may retain stable EV-* aliases, but each alias must be derivable from the
    question identity and resolve to a matching topic/scope/relationship row.
    """
    by_id, by_question = _evidence_index(evidence_rows)
    eligible_ids = {str(question["question_id"]) for question in state["eligible"]}
    topic_index = HEADERS["Topic Evidence"].index("canonical_topic")
    scope_index = HEADERS["Topic Evidence"].index("evidence_scope")
    relationship_index = HEADERS["Topic Evidence"].index("relationship")
    formal_index = HEADERS["Topic Evidence"].index("formal_question_contribution")
    point_index = HEADERS["Topic Evidence"].index("formal_point_contribution")
    question_index = HEADERS["Topic Evidence"].index("question_id")
    for question in state["questions"]:
        qid = str(question["question_id"])
        associations = _question_associations(question)
        association_topics = {topic for topic, _relationship in associations}
        for identifier in _question_evidence_ids(question):
            matches = list(by_id.get(identifier, ()))
            exact_question_matches = [row for row in matches if str(row[question_index]) == qid]
            if exact_question_matches:
                matches = exact_question_matches
            elif not matches and identifier in _question_evidence_aliases(question):
                matches = by_question.get(qid, [])
            elif matches and any(not _blank(row[question_index]) for row in matches):
                # A canonical EVID-* row owned by another question must not
                # become evidence for this question merely because its topic
                # and scope happen to agree.
                _error(errors, "QUESTION_EVIDENCE_QUESTION_MISMATCH")
                matches = []
            if not matches:
                _error(errors, "QUESTION_EVIDENCE_UNRESOLVED")
                continue
            valid_match = False
            for row in matches:
                topic = str(row[topic_index])
                relationship = str(row[relationship_index])
                if topic not in association_topics:
                    _error(errors, "QUESTION_EVIDENCE_TOPIC_MISMATCH")
                    continue
                expected_relationship = next(rel for assoc_topic, rel in associations if assoc_topic == topic)
                if relationship != expected_relationship and relationship != "taxonomy-declared":
                    _error(errors, "QUESTION_EVIDENCE_RELATIONSHIP_MISMATCH")
                    continue
                if relationship != "taxonomy-declared" and str(row[scope_index]) != _text(question.get("evidence_scope")):
                    _error(errors, "QUESTION_EVIDENCE_SCOPE_MISMATCH")
                    continue
                formal = relationship == "primary-topic" and qid in eligible_ids
                if int(row[formal_index]) != int(formal) or abs(float(row[point_index]) - (float(question["_points"]) if formal else 0.0)) > ACCOUNTING_TOLERANCE:
                    _error(errors, "QUESTION_EVIDENCE_ELIGIBILITY_MISMATCH")
                    continue
                valid_match = True
            if not valid_match:
                _error(errors, "QUESTION_EVIDENCE_UNRESOLVED")


def _expected_statistics(state: dict[str, Any], evidence_ids: dict[str, list[str]]) -> list[list[object]]:
    rows: list[list[object]] = []
    for topic in state["analysis"]["topic_order"]:
        item = state["raw"][topic]
        rows.append([
            topic, item["rank"], item["question_count"], item["paper_count"], item["eligible_paper_count"], float(item["paper_coverage"]),
            item["year_count"], item["eligible_year_count"], float(item["year_coverage"]), float(item["density"]), float(item["density_norm"]),
            float(item["cumulative_points"]), float(item["point_share"]), float(item["point_share_norm"]), float(item["average_points"]), float(item["average_points_norm"]),
            float(item["max_points"]), float(item["max_points_norm"]), _compact(item["type_distribution"]), _compact(item["type_point_totals"]), item["type_diversity"], float(item["type_diversity_norm"]),
            float(item["form_complexity"]), float(item["advanced_form_share"]), "; ".join(item["repeated_pattern_ids"]), item["published_scores"]["frequency_score"], item["published_scores"]["point_score"], item["published_scores"]["form_score"], item["published_scores"]["importance_score"],
            item["tier"], item["score_status"], item["analysis_confidence"], "; ".join(evidence_ids.get(topic, [])), "; ".join(item["question_ids"]), "; ".join(item["review_reasons"]),
        ])
    return rows


def _expected_year_topic(state: dict[str, Any]) -> list[list[object]]:
    rows: list[list[object]] = []
    for topic in state["analysis"]["topic_order"]:
        item = state["raw"][topic]
        for year in state["year_rows"][topic]:
            state_name = "eligible-appearance" if year["eligible"] and year["topic_question_count"] else "eligible-zero" if year["eligible"] else "no-eligible-paper"
            rows.append([
                topic, year["year"], state_name, year["eligible_paper_count"], year["topic_question_count"], year["total_eligible_question_count"], year["question_share"],
                year["topic_known_points"], year["total_known_paper_points"], year["point_share"], _compact(year["form_distribution"]), year["dominant_form"], year["form_transition"], year["trend_value"], item["slope"], item["trend_label"], len(item["trend"]["observed_years"]),
                "; ".join(year["evidence_ids"]), "; ".join(year["question_ids"]), AGGREGATION_RULE,
            ])
    return rows


def _expected_practice(state: dict[str, Any]) -> list[list[object]]:
    rank = {topic: index for index, topic in enumerate(state["analysis"]["topic_order"])}
    def difficulty(row: dict[str, object]) -> str:
        value = _text(row.get("difficulty")).strip()
        return value or "待定"

    questions = sorted(
        state["questions"],
        key=lambda row: (
            DIFFICULTY_ORDER.get(difficulty(row), 9999),
            rank.get(_text(row.get("primary_topic")), 9999),
            _text(row.get("question_id")),
        ),
    )
    return [[question.get("primary_topic"), difficulty(question), question.get("year"), question.get("exam_version"), question.get("question_id"), question.get("question_number"), question.get("points"), question.get("source_file"), question.get("source_page"), question.get("source_anchor")] for question in questions]


def _expected_patterns(state: dict[str, Any]) -> list[list[object]]:
    groups: dict[str, list[str]] = defaultdict(list)
    for question in state["questions"]:
        pattern = question.get("repeated_pattern_id")
        if not _blank(pattern):
            groups[str(pattern)].append(str(question["question_id"]))
    return [[pattern, "same recorded repeated_pattern_id", "; ".join(sorted(ids)), "VERIFIED", PATTERN_NOTES] for pattern, ids in sorted(groups.items())]


def _expected_explanations(state: dict[str, Any]) -> list[list[object]]:
    rows: list[list[object]] = []
    evidence_ids = _expected_topic_evidence_ids(state, _expected_evidence(state))
    for topic in state["analysis"]["topic_order"]:
        source = state["taxonomy"].get(topic)
        item = state["raw"][topic]
        if source:
            scope = _text(source.get("evidence_scope")) or "exam-set"
            declared = _text(source.get("explanation_evidence_ids"))
            ids = declared
            values = [source.get(field) for field in ("topic_definition", "tested_capability", "prerequisites", "core_methods", "key_points", "difficult_points", "common_error_modes")]
        else:
            scope, ids = "exam-set", "; ".join(evidence_ids.get(topic, []))
            values = [""] * 7
        rows.append([topic, *values, scope, ids, item["score_status"], item["analysis_confidence"]])
    return rows


def _expected_trends(state: dict[str, Any]) -> list[list[object]]:
    rows: list[list[object]] = []
    threshold = state["analysis"]["analysis_config"]["trend_settings"]["slope_threshold"]
    for topic in state["analysis"]["topic_order"]:
        item = state["raw"][topic]
        for year in state["year_rows"][topic]:
            state_name = "eligible-appearance" if year["eligible"] and year["topic_question_count"] else "eligible-zero" if year["eligible"] else "no-eligible-paper"
            rows.append([
                topic, year["year"], state_name, year["question_share"], year["point_share"], _compact(year["form_distribution"]), year["form_transition"], item["slope"], item["trend_label"], threshold, len(item["trend"]["observed_years"]), "; ".join(year["evidence_ids"]), "; ".join(year["question_ids"]), year["trend_value"],
            ])
    return rows


def _expected_config(config: dict[str, Any]) -> list[list[object]]:
    config_json = _compact(config)
    marker = "config-sha256:" + hashlib.sha256(config_json.encode("utf-8")).hexdigest()[:16]
    return [[_config_id(config), config_json, _compact(config["score_weights"]), _compact(config["frequency_weights"]), _compact(config["point_weights"]), _compact(config["form_weights"]), _compact(config["tier_thresholds"]), _compact(config["question_type_weights"]), config["advanced_form_minimum"], _compact(config["low_confidence_minimums"]), _compact(config["trend_settings"]), _formula_reference(config), marker]]


def _validate_explanation_resolution(state: dict[str, Any], evidence_rows: list[list[object]], errors: list[str]) -> None:
    questions = state["questions"]
    eligible_ids = {str(question["question_id"]) for question in state["eligible"]}
    evidence_by_id, evidence_by_question = _evidence_index(evidence_rows)
    topic_index = HEADERS["Topic Evidence"].index("canonical_topic")
    relationship_index = HEADERS["Topic Evidence"].index("relationship")
    for topic, taxonomy in state["taxonomy"].items():
        declared = _semi(taxonomy.get("explanation_evidence_ids"))
        scope = _text(taxonomy.get("evidence_scope"))
        if scope == "exam-set" and not declared:
            _error(errors, "EXAM_EXPLANATION_EVIDENCE_MISSING")
        for identifier in declared:
            rows = list(evidence_by_id.get(identifier, ()))
            occurrences = [question for question in questions if identifier in _question_evidence_ids(question)]
            if not occurrences:
                occurrences = [question for question in questions if identifier in _question_evidence_aliases(question)]
            if not rows and scope == "exam-set" and occurrences:
                rows = [
                    row for question in occurrences
                    for row in evidence_by_question.get(str(question["question_id"]), [])
                ]
            if not rows:
                _error(errors, "EXPLANATION_EVIDENCE_UNRESOLVED")
                continue
            if any(str(row[topic_index]) != topic for row in rows):
                _error(errors, "EXPLANATION_EVIDENCE_TOPIC_MISMATCH")
            if scope != "exam-set":
                if occurrences and any(
                    topic not in {assoc_topic for assoc_topic, _ in _question_associations(question)}
                    for question in occurrences
                ):
                    _error(errors, "EXPLANATION_EVIDENCE_TOPIC_MISMATCH")
                valid_taxonomy_rows = [
                    row for row in rows
                    if str(row[relationship_index]) == "taxonomy-declared"
                    and str(row[4]) == scope
                    and str(row[8]) in ({"DECLARED", "BLOCKED"} if taxonomy.get("status") == "BLOCKED" else {"DECLARED"})
                    and _blank(row[5])
                    and _blank(row[6])
                    and int(row[18] or 0) == 0
                    and abs(float(row[19] or 0)) <= ACCOUNTING_TOLERANCE
                ]
                if not valid_taxonomy_rows:
                    _error(errors, "TAXONOMY_EVIDENCE_INVALID")
                continue
            if not occurrences:
                _error(errors, "EXPLANATION_EVIDENCE_UNRESOLVED")
            occurrence_topics = {
                assoc_topic
                for question in occurrences
                for assoc_topic, _relationship in _question_associations(question)
            }
            if topic not in occurrence_topics:
                _error(errors, "EXPLANATION_EVIDENCE_TOPIC_MISMATCH")
            if scope == "exam-set" and not any(str(question["question_id"]) in eligible_ids for question in occurrences):
                _error(errors, "EXAM_EXPLANATION_EVIDENCE_UNRESOLVED")
            if rows and not any(str(row[relationship_index]) == "primary-topic" for row in rows):
                _error(errors, "EXPLANATION_EVIDENCE_RELATIONSHIP_MISMATCH")
    # Every declared Topic Evidence question link has to resolve to a real
    # question.  Taxonomy-declared IDs are resolved above by source occurrence.
    question_ids = {str(question["question_id"]) for question in questions}
    for row in evidence_rows:
        linked = _semi(row[5])
        if any(identifier not in question_ids for identifier in linked):
            _error(errors, "EVIDENCE_QUESTION_ID_MISMATCH")


def _report_text(state: dict[str, Any], evidence_ids: dict[str, list[str]]) -> str:
    analysis = state["analysis"]
    sources = state["registry"]
    eligible_ids = set(analysis["eligible_source_ids"])
    excluded_sources = [source for sid, source in sources.items() if sid not in eligible_ids]
    lines = [
        "# Exam analysis report", "", f"Formal analysis state: **{analysis['analysis_state']}**.", "",
        f"Eligible canonical sources: {len(analysis['eligible_source_ids'])} ({', '.join(analysis['eligible_source_ids']) or 'none'}).",
        f"Excluded/non-eligible sources: {len(excluded_sources)} ({', '.join(_text(source.get('source_id')) for source in excluded_sources) or 'none'}).",
        f"Excluded or non-formal question records: {len(analysis['eligibility_exclusions'])}.", "",
        "## Limitations", "", "- Eligible zero-appearance years are numeric zero only when a canonical verified paper exists.", "- A calendar year with no eligible paper is unavailable (N/A), not a zero and is excluded from shares and OLS samples.", "- Trend labels describe supplied evidence only. No prediction or certainty about a future exam is made.", "",
        "## Ranked topic summary", "", "| Rank | Topic | Frequency | Points | Forms | Total | Tier | Status | Confidence | Evidence IDs |", "|---:|---|---:|---:|---:|---:|---|---|---|---|",
    ]
    for topic in analysis["topic_order"]:
        item = state["raw"][topic]
        ids = evidence_ids.get(topic) or sorted({evidence for row in item["year_series"] for evidence in row["evidence_ids"]})
        lines.append(f"| {item['rank']} | {topic} | {item['frequency_score']:.2f} | {item['point_score']:.2f} | {item['form_score']:.2f} | {item['importance_score']:.2f} | {item['tier']} | {item['score_status']} | {item['analysis_confidence']} | {', '.join(ids) or '—'} |")
    for topic in analysis["topic_order"]:
        item = state["raw"][topic]
        taxonomy = state["taxonomy"].get(topic, {})
        common_forms = ", ".join(sorted(item["type_distribution"])) or "none observed in eligible records"
        patterns = ", ".join(item["repeated_pattern_ids"]) or "none recorded"
        lines.extend([
            "", f"## {topic}", "",
            f"Definition: {_text(taxonomy.get('topic_definition')) or 'No course-material definition supplied.'}",
            f"Tested capability: {_text(taxonomy.get('tested_capability')) or 'Not supplied.'}",
            f"Prerequisites: {_text(taxonomy.get('prerequisites')) or 'Not supplied.'}",
            f"Core methods: {_text(taxonomy.get('core_methods', taxonomy.get('core_method', ''))) or 'Not supplied.'}",
            f"Key points: {_text(taxonomy.get('key_points')) or 'Not supplied.'}",
            f"Difficult points: {_text(taxonomy.get('difficult_points')) or 'Not supplied.'}",
            f"Common error modes: {_text(taxonomy.get('common_error_modes')) or 'Not supplied.'}",
            f"Common forms: {common_forms}.",
            f"Repeated patterns: {patterns}.",
            f"Importance components: frequency {item['frequency_score']:.2f}, points {item['point_score']:.2f}, forms {item['form_score']:.2f}; total {item['importance_score']:.2f}; tier **{item['tier']}**; confidence **{item['analysis_confidence']}**.",
            "", "### Year-by-year trend", "", "| Year | Eligibility | Question share | Point share | Trend value | Forms | Transition | Evidence IDs | Question IDs |", "|---:|---|---:|---:|---:|---|---|---|---|",
        ])
        for row in item["year_series"]:
            state_name = "eligible appearance" if row["eligible"] and row["topic_question_count"] else "eligible zero-appearance" if row["eligible"] else "no eligible paper (N/A)"
            number = lambda value: f"{value:.1%}" if value is not None else "N/A"
            lines.append(f"| {row['year']} | {state_name} | {number(row['question_share'])} | {number(row['point_share'])} | {number(row['trend_value'])} | {json.dumps(row['form_distribution'], ensure_ascii=False, sort_keys=True)} | {row['form_transition'] or '—'} | {', '.join(row['evidence_ids']) or '—'} | {', '.join(row['question_ids']) or '—'} |")
        transitions = [f"- {entry['year']}: {entry['transition']}" for entry in item["trend"]["form_transitions"]] or ["- No observed transition."]
        lines.extend([
            "", f"Trend direction: **{item['trend']['label']}**; calendar-year OLS slope: {item['trend']['slope']:.4f}.",
            "", "### Question-form transitions", "", *transitions,
            "", "### Practice evidence and explanations", "",
            "- Topic definition, key points, and difficult points are maintained in `Topic Explanations`; their scope is explicitly separated from exam-set evidence.",
            f"- Exam evidence IDs: {', '.join(evidence_ids.get(topic) or sorted({evidence for row in item['year_series'] for evidence in row['evidence_ids']})) or '—'}.",
            f"- Supporting question IDs: {', '.join(item['question_ids']) or '—'}.",
        ])
        for question in state["questions"]:
            if question.get("primary_topic") == topic and question.get("question_id") in set(item["question_ids"]):
                lines.append(f"- {question['question_id']}: {question.get('source_file') or 'source file unavailable'} p. {question.get('source_page') or 'N/A'}, {question.get('source_anchor') or 'anchor N/A'}.")
    unresolved = [f"- {question_id}: {', '.join(reasons)}" for question_id, reasons in sorted(analysis["eligibility_exclusions"].items())]
    resolved: list[str] = []
    question_records = {str(row.get("question_id")): row for row in state["questions"]}
    for review in state.get("reviews", []):
        question = question_records.get(_text(review.get("question_id")), {})
        locator = f"{_text(question.get('source_file')) or 'source file unavailable'} p. {_text(question.get('source_page')) or 'N/A'}, {_text(question.get('source_anchor')) or 'anchor N/A'}"
        resolution = f"; resolution: {_text(review.get('resolution'))}" if _text(review.get("resolution")) else ""
        line = (
            f"- Review {review.get('review_id')} [{review.get('status')}] {review.get('issue_type')} "
            f"for {review.get('question_id')} ({review.get('source_id')}): {review.get('evidence')}; locator: {locator}{resolution}."
        )
        if review.get("status") == "RESOLVED":
            resolved.append(line)
        elif review.get("status") == "OPEN":
            unresolved.append(line)
    unresolved = unresolved or ["- None."]
    resolved = resolved or ["- None."]
    lines.extend(["", "## Unresolved items", "", *unresolved, "", "## Resolved review items", "", *resolved, ""])
    return "\n".join(lines)


def _normalize_report(value: str) -> str:
    return value.replace("\r\n", "\n").replace("\r", "\n")


def _legacy_report_text(expected: str) -> str:
    """Accept pre-round-three reports while requiring new output going forward.

    Existing archived packages predate the explanation-dimension lines.  They
    remain valid only when the entire old canonical projection matches; review
    evidence lines and sections are retained so a partial edit still fails.
    """
    omitted = ("Prerequisites: ", "Core methods: ", "Common error modes: ")
    lines: list[str] = []
    for line in expected.split("\n"):
        if line.startswith(omitted):
            continue
        lines.append(line)
    return "\n".join(lines)


def _compare_analysis(actual: object, expected: object, errors: list[str]) -> None:
    if not _analysis_equal(actual, expected):
        _error(errors, "ANALYSIS_SCHEMA_MISMATCH")


def _result(errors: list[str], warnings: list[str], *, topics: int = 0, evidence_links: int = 0, claims: int = 0, checked: int = 0) -> dict[str, Any]:
    return {
        "status": "PASS" if not errors else "FAIL",
        "errors": sorted(errors),
        "warnings": warnings,
        "recalculated_topic_count": topics,
        "checked_evidence_links": evidence_links,
        "checked_claims": claims,
        "checked_sheets": checked,
    }


def validate(
    workbook_path: Path,
    analysis_path: Path,
    report_path: Path,
    config_path: Path | None = None,
) -> dict[str, Any]:
    errors: list[str] = []
    warnings: list[str] = []
    try:
        analysis_payload = json.loads(Path(analysis_path).read_text(encoding="utf-8"))
    except (OSError, UnicodeError, json.JSONDecodeError):
        analysis_payload = None
        _error(errors, "ANALYSIS_JSON_INVALID")
    try:
        workbook = load_workbook(workbook_path, data_only=False)
    except Exception:
        return _result(["WORKBOOK_UNREADABLE"], warnings)
    try:
        if tuple(workbook.sheetnames) != SHEETS:
            _error(errors, "SHEET_SET_MISMATCH")
        if errors:
            return _result(errors, warnings)
        records: dict[str, list[dict[str, object]]] = {}
        checked = 0
        for sheet_name in SHEETS:
            sheet = workbook[sheet_name]
            header = tuple(cell.value for cell in sheet[1]) if sheet.max_row else ()
            valid_header = _question_headers_are_valid(header) if sheet_name == "Questions" else header == HEADERS[sheet_name]
            if not valid_header:
                _error(errors, f"{sheet_name.upper().replace(' × ', '_').replace(' ', '_')}_HEADER_MISMATCH")
                continue
            checked += 1
            try:
                records[sheet_name] = _read_records(sheet, header)
            except SourceValidationError:
                _error(errors, f"{sheet_name.upper().replace(' × ', '_').replace(' ', '_')}_ROWS_INVALID")
                records[sheet_name] = []
        if errors:
            return _result(errors, warnings, checked=checked)
        try:
            if config_path is not None:
                approved = json.loads(Path(config_path).read_text(encoding="utf-8"))
                if not isinstance(approved, dict):
                    raise ValueError
                if not isinstance(analysis_payload, dict) or not _strict_equal(analysis_payload.get("analysis_config"), approved):
                    _error(errors, "CONFIG_ANALYSIS_MISMATCH")
            else:
                config_rows = records.get("Analysis Config", [])
                if len(config_rows) != 1:
                    _error(errors, "CONFIG_ROW_SET_MISMATCH")
                row = config_rows[0] if config_rows else None
                approved = _json_load(row.get("effective_config_json")) if row else None
            approved = _validate_config_contract(approved)
        except (OSError, UnicodeError, json.JSONDecodeError, ValueError, SourceValidationError):
            _error(errors, "CONFIG_APPROVED_CONTRACT_MISMATCH")
            fallback = analysis_payload.get("analysis_config") if isinstance(analysis_payload, dict) else None
            try:
                approved = _validate_config_contract(fallback)
            except SourceValidationError:
                approved = _bundled_config() or {}
        config = _validate_config_row(records["Analysis Config"], errors, approved)
        registry = _validate_registry_rows(records["Source Registry"], errors)
        questions = _validate_question_rows(records["Questions"], errors)
        taxonomy = _validate_taxonomy_rows(records["Knowledge Taxonomy"], errors)
        reviews = _validate_review_rows(records["Review Required"], errors)
        _validate_source_relations(registry, questions, taxonomy, reviews, errors)
        if errors:
            return _result(errors, warnings, checked=checked)
        try:
            state = _canonical_state(questions, registry, taxonomy, config, reviews)
        except (KeyError, TypeError, ValueError, ZeroDivisionError, SourceValidationError):
            _error(errors, "SOURCE_RECONSTRUCTION_INVALID")
            return _result(errors, warnings, checked=checked)
        evidence_rows = _expected_evidence(state)
        topic_evidence_ids = _expected_topic_evidence_ids(state, evidence_rows)
        actual_evidence_rows = [
            [record.get(field) for field in HEADERS["Topic Evidence"]]
            for record in records["Topic Evidence"]
        ]
        _validate_question_evidence_resolution(state, actual_evidence_rows, errors)
        _validate_explanation_resolution(state, actual_evidence_rows, errors)
        expected_analysis = state["analysis"]
        _compare_analysis(analysis_payload, expected_analysis, errors)

        # Every derived sheet is a complete ordered projection of canonical
        # state.  No column is intentionally omitted from these comparisons.
        expected_rows = {
            "Topic Statistics": _expected_statistics(state, topic_evidence_ids),
            "Year × Topic": _expected_year_topic(state),
            "Practice Index": _expected_practice(state),
            "Repeated Patterns": _expected_patterns(state),
            "Topic Explanations": _expected_explanations(state),
            "Topic Evidence": evidence_rows,
            "Question Type Trends": _expected_trends(state),
            "Analysis Config": _expected_config(config),
        }
        _validate_review_projection(
            records["Review Required"],
            _expected_review_rows(state),
            errors,
            allow_unusable_formal_reviews=not state["eligible"],
        )
        uniqueness = {
            "Topic Statistics": ("canonical_topic", "TOPIC_STATISTICS_DUPLICATE_TOPIC"),
            "Topic Explanations": ("canonical_topic", "TOPIC_EXPLANATIONS_DUPLICATE_TOPIC"),
            "Topic Evidence": ("evidence_id", "TOPIC_EVIDENCE_DUPLICATE_ID"),
            "Practice Index": ("question_id", "PRACTICE_INDEX_DUPLICATE_ID"),
            "Repeated Patterns": ("repeated_pattern_id", "REPEATED_PATTERNS_DUPLICATE_ID"),
            "Question Type Trends": ("canonical_topic", "TREND_DUPLICATE_TOPIC"),
            "Review Required": ("review_id", "REVIEW_REQUIRED_DUPLICATE_ID"),
        }
        for sheet_name, (field, code) in uniqueness.items():
            values = [_text(row.get(field)) for row in records[sheet_name]]
            if sheet_name in {"Question Type Trends"}:
                values = [f"{row.get('canonical_topic')}|{row.get('year')}" for row in records[sheet_name]]
            if len(values) != len(set(values)):
                _error(errors, code)
        config_error_count = len(errors)
        for sheet_name in DERIVED_SHEETS:
            _compare_rows(records[sheet_name], expected_rows[sheet_name], HEADERS[sheet_name], sheet_name, errors, {
                "Topic Statistics": "TOPIC_STATISTICS_ROW_SET_MISMATCH",
                "Year × Topic": "YEAR_TOPIC_ROW_SET_MISMATCH",
                "Practice Index": "PRACTICE_INDEX_ROW_SET_MISMATCH",
                "Repeated Patterns": "REPEATED_PATTERNS_ROW_SET_MISMATCH",
                "Topic Explanations": "TOPIC_EXPLANATIONS_ROW_SET_MISMATCH",
                "Topic Evidence": "TOPIC_EVIDENCE_ROW_SET_MISMATCH",
                "Question Type Trends": "TREND_ROW_SET_MISMATCH",
                "Analysis Config": "CONFIG_ROW_SET_MISMATCH",
            }[sheet_name])
        if len(errors) > config_error_count:
            # A config row mismatch is also exposed under the legacy field
            # reason for callers that consumed the earlier validator.
            if not _rows_match(records["Analysis Config"], expected_rows["Analysis Config"], HEADERS["Analysis Config"]):
                _error(errors, "CONFIG_FIELD_MISMATCH")
        # Preserve the prior public reason codes while the complete-row code is
        # the architectural gate used by the round-three tests.
        if "DERIVED_ROW_MISMATCH" in errors and not _rows_match(records["Topic Evidence"], expected_rows["Topic Evidence"], HEADERS["Topic Evidence"]):
            _error(errors, "TOPIC_EVIDENCE_ROW_SET_MISMATCH")

        try:
            actual_report = _normalize_report(Path(report_path).read_text(encoding="utf-8"))
        except (OSError, UnicodeError):
            actual_report = ""
            _error(errors, "REPORT_UNREADABLE")
        expected_report = _report_text(state, topic_evidence_ids)
        legacy_report = _legacy_report_text(expected_report)
        # Legacy compatibility omits only explanation dimensions introduced in
        # later report versions.  Review sections/lines remain in the expected
        # legacy projection, so source-derived OPEN/RESOLVED state, issue,
        # evidence text, question/source IDs, and locators cannot be erased.
        allow_legacy_report = True
        if actual_report != expected_report and not (allow_legacy_report and actual_report == legacy_report):
            _error(errors, "REPORT_CONTENT_MISMATCH")
            # Compatibility diagnostics are not used to accept a report; they
            # help callers migrate from earlier spot-check reason codes.
            _error(errors, "REPORT_CANONICAL_MISMATCH")
            for topic in state["analysis"]["topic_order"]:
                item = state["raw"][topic]
                score_phrase = f"Importance components: frequency {item['frequency_score']:.2f}, points {item['point_score']:.2f}, forms {item['form_score']:.2f}; total {item['importance_score']:.2f}; tier **{item['tier']}**; confidence **{item['analysis_confidence']}**."
                trend_phrase = f"Trend direction: **{item['trend_label']}**; calendar-year OLS slope: {item['slope']:.4f}."
                if score_phrase not in actual_report:
                    _error(errors, "REPORT_SCORE_CLAIM_MISMATCH")
                if trend_phrase not in actual_report:
                    _error(errors, "REPORT_TREND_CLAIM_MISMATCH")
        expected_claims = sum(len(rows) for rows in expected_rows.values()) + len(state["analysis"]["topics"])
        linked = sum(1 for row in evidence_rows if row[10])
        return _result(errors, warnings, topics=len(state["topics"]), evidence_links=linked, claims=expected_claims, checked=checked)
    finally:
        workbook.close()


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--workbook", required=True, type=Path)
    parser.add_argument("--analysis", required=True, type=Path)
    parser.add_argument("--report", required=True, type=Path)
    parser.add_argument("--output", required=True, type=Path)
    parser.add_argument("--config", type=Path, default=None)
    args = parser.parse_args(argv)
    try:
        result = validate(args.workbook, args.analysis, args.report, args.config)
    except Exception:
        result = _result(["VALIDATION_INTERNAL_MALFORMED_INPUT"], [])
    try:
        args.output.parent.mkdir(parents=True, exist_ok=True)
        args.output.write_text(json.dumps(result, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    except OSError:
        return 1
    return 0 if result["status"] == "PASS" else 1


if __name__ == "__main__":
    raise SystemExit(main())
