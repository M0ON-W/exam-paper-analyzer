#!/usr/bin/env python3
"""Compute traceable, primary-topic-only statistics for an exam question bank."""

from __future__ import annotations

import argparse
import json
import math
import sys
from collections import Counter, defaultdict
from pathlib import Path
from typing import Any, Mapping

ACCOUNTING_ABS_TOLERANCE = 1e-9

# A review row is an explicit unresolved condition only when its issue type
# is one the source contract recognizes.  Eligibility exclusions such as
# ``question_not_verified`` remain useful diagnostics, but do not by
# themselves upgrade a package with no usable formal evidence to
# REVIEW_REQUIRED.
EXPLICIT_REVIEW_ISSUES = {
    "missing_question_text", "missing_source_page", "missing_source_anchor", "missing_primary_topic",
    "missing_question_type", "missing_points", "invalid_value_points", "missing_evidence_scope",
    "non_exam_evidence_scope", "classification", "classification_status", "metadata", "metadata_mismatch",
    "source_metadata", "duplicate", "duplicate_upload", "taxonomy", "resolution",
}
CUSTOM_REVIEW_ISSUES = {
    "classification", "classification_status", "metadata", "metadata_mismatch", "source_metadata",
    "duplicate", "duplicate_upload", "taxonomy", "resolution",
}

SCRIPT_DIR = Path(__file__).resolve().parent
if str(SCRIPT_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPT_DIR))

from _analysis_common import (  # noqa: E402
    canonical_sources,
    eligibility_exclusion_reasons,
    eligible_questions,
    load_questions,
    load_source_registry,
    load_taxonomy,
    load_review_required,
    generated_metadata_reviews,
)


def _number(
    value: object, name: str, *, minimum: float | None = None, maximum: float | None = None
) -> float:
    if isinstance(value, bool) or not isinstance(value, (int, float)):
        raise ValueError(f"{name} must be a finite number")
    parsed = float(value)
    if (
        not math.isfinite(parsed)
        or (minimum is not None and parsed < minimum)
        or (maximum is not None and parsed > maximum)
    ):
        bounds = []
        if minimum is not None:
            bounds.append(f">= {minimum}")
        if maximum is not None:
            bounds.append(f"<= {maximum}")
        raise ValueError(f"{name} must be a finite number" + (f" {' and '.join(bounds)}" if bounds else ""))
    return parsed


def _mapping(value: object, name: str) -> Mapping[str, Any]:
    if not isinstance(value, Mapping):
        raise ValueError(f"{name} must be an object")
    return value


def _weights(
    config: Mapping[str, Any], name: str, expected: set[str], total: float, *, unit_interval: bool = True
) -> dict[str, float]:
    values = _mapping(config.get(name), name)
    if set(values) != expected:
        raise ValueError(f"{name} must contain exactly: {', '.join(sorted(expected))}")
    result = {
        key: _number(values[key], f"{name}.{key}", minimum=0, maximum=1 if unit_interval else None)
        for key in expected
    }
    if not math.isclose(sum(result.values()), total, rel_tol=0, abs_tol=1e-9):
        raise ValueError(f"{name} weights must sum to {total}")
    return result


def _positive_integer(value: object, name: str) -> int:
    if isinstance(value, bool) or not isinstance(value, int) or value < 1:
        raise ValueError(f"{name} must be a positive integer")
    return value


def validate_config(config: object) -> dict[str, Any]:
    """Validate configuration before any computation changes a formal result."""
    config = dict(_mapping(config, "config"))
    expected_sections = {
        "score_weights", "frequency_weights", "point_weights", "form_weights", "tier_thresholds",
        "question_type_weights", "advanced_form_minimum", "low_confidence_minimums", "trend_settings",
    }
    if set(config) != expected_sections:
        raise ValueError("config contains missing or unexpected settings")
    _weights(config, "score_weights", {"frequency", "points", "forms"}, 100.0, unit_interval=False)
    _weights(config, "frequency_weights", {"paper_coverage", "year_coverage", "density_norm"}, 1.0)
    _weights(config, "point_weights", {"point_share_norm", "average_points_norm", "max_points_norm"}, 1.0)
    _weights(config, "form_weights", {"form_complexity", "type_diversity_norm", "advanced_form_share"}, 1.0)
    tiers = _mapping(config.get("tier_thresholds"), "tier_thresholds")
    required_tiers = ("核心必掌握", "高优先级", "中优先级", "低频补漏")
    if set(tiers) != set(required_tiers):
        raise ValueError("tier_thresholds must contain all four configured tiers")
    tier_values = [_number(tiers[tier], f"tier_thresholds.{tier}", minimum=0, maximum=100) for tier in required_tiers]
    if not all(left > right for left, right in zip(tier_values, tier_values[1:])):
        raise ValueError("tier_thresholds must be strictly descending")
    type_weights = _mapping(config.get("question_type_weights"), "question_type_weights")
    if not type_weights:
        raise ValueError("question_type_weights must not be empty")
    for key, value in type_weights.items():
        if not isinstance(key, str) or not key.strip():
            raise ValueError("question_type_weights keys must be non-empty strings")
        _number(value, f"question_type_weights.{key}", minimum=0, maximum=1)
    _number(config.get("advanced_form_minimum"), "advanced_form_minimum", minimum=0, maximum=1)
    low = _mapping(config.get("low_confidence_minimums"), "low_confidence_minimums")
    if set(low) != {"papers", "years"}:
        raise ValueError("low_confidence_minimums must contain papers and years")
    for field in ("papers", "years"):
        _positive_integer(low.get(field), f"low_confidence_minimums.{field}")
    trend = _mapping(config.get("trend_settings"), "trend_settings")
    if set(trend) != {"minimum_observed_years", "slope_threshold", "metric_weights"}:
        raise ValueError("trend_settings contains missing or unexpected settings")
    _positive_integer(trend.get("minimum_observed_years"), "trend_settings.minimum_observed_years")
    _number(trend.get("slope_threshold"), "trend_settings.slope_threshold", minimum=0, maximum=1)
    _weights(trend, "metric_weights", {"question_share", "point_share"}, 1.0)
    return config


def _safe_divide(numerator: float, denominator: float) -> float:
    return numerator / denominator if denominator else 0.0


def _derived_unit_interval(value: object, name: str) -> float:
    """Validate a derived share, allowing only tiny floating-point boundary noise."""
    parsed = _number(
        value,
        name,
        minimum=-ACCOUNTING_ABS_TOLERANCE,
        maximum=1 + ACCOUNTING_ABS_TOLERANCE,
    )
    # Division of equal floating sums can produce values such as 1.0000000000000002.
    if parsed < 0:
        return 0.0
    if parsed > 1:
        return 1.0
    return parsed


def _calendar_year(value: object) -> int:
    if isinstance(value, bool):
        raise ValueError("source year must be an integer calendar year")
    if isinstance(value, int) and 1000 <= value <= 9999:
        return value
    if isinstance(value, float) and value.is_integer():
        integer = int(value)
        if 1000 <= integer <= 9999:
            return integer
    if isinstance(value, str) and value.strip().isdigit():
        integer = int(value.strip())
        if 1000 <= integer <= 9999:
            return integer
    raise ValueError("source year must be an integer calendar year")


def _try_calendar_year(value: object) -> int | None:
    """Return a calendar year when usable, without aborting on review-only rows."""
    try:
        return _calendar_year(value)
    except ValueError:
        return None


def _topics(
    questions: list[dict[str, Any]], taxonomy: dict[str, dict[str, Any]] | None = None
) -> list[str]:
    topics = {
        topic.strip()
        for row in questions
        if isinstance((topic := row.get("primary_topic")), str) and topic.strip()
    }
    # A no-question package is a valid BLOCKED boundary only when its
    # taxonomy explicitly says every retained topic is BLOCKED.  Do not
    # infer topics from unsupported/verified taxonomy rows: the validator
    # must continue to reject those as orphan taxonomy declarations.
    if not questions and taxonomy and all(item.get("status") == "BLOCKED" for item in taxonomy.values()):
        topics.update(topic for topic in taxonomy if isinstance(topic, str) and topic.strip())
    return sorted(topics)


def _evidence_ids(rows: list[dict[str, Any]]) -> list[str]:
    values: set[str] = set()
    for row in rows:
        supplied = row.get("explanation_evidence_ids") or []
        if isinstance(supplied, str):
            supplied = [item.strip() for item in supplied.split(";") if item.strip()]
        if isinstance(supplied, list):
            values.update(item for item in supplied if isinstance(item, str) and item)
    return sorted(values)


def compute_raw_topic_metrics(
    questions: list[dict],
    sources: dict,
    taxonomy: dict[str, dict[str, Any]] | None = None,
) -> dict[str, dict]:
    """Calculate un-normalized, primary-topic-only metrics from formal eligible records."""
    eligible = eligible_questions(questions, sources, taxonomy)
    source_ids = canonical_sources(sources)
    eligible_sources = {
        source_id: sources[source_id]
        for source_id in source_ids
        if _try_calendar_year(sources[source_id].get("year")) is not None
    }
    source_years = {
        source_id: _calendar_year(source["year"])
        for source_id, source in eligible_sources.items()
    }
    paper_total = len(eligible_sources)
    year_total = len(set(source_years.values()))
    all_points = sum(float(row["points"]) for row in eligible)
    all_by_topic: dict[str, list[dict[str, Any]]] = defaultdict(list)
    for row in eligible:
        topic = row["primary_topic"].strip()
        all_by_topic[topic].append(row)

    metrics: dict[str, dict] = {}
    for topic in _topics(questions, taxonomy):
        rows = all_by_topic.get(topic, [])
        points = [float(row["points"]) for row in rows]
        covered_sources = {str(row["source_id"]) for row in rows}
        covered_years = {source_years[str(row["source_id"])] for row in rows}
        counts = Counter(str(row["question_type"]) for row in rows)
        points_by_type: dict[str, float] = defaultdict(float)
        for row in rows:
            points_by_type[str(row["question_type"])] += float(row["points"])
        pattern_occurrences = Counter(
            str(row["repeated_pattern_id"]) for row in rows if row.get("repeated_pattern_id")
        )
        metrics[topic] = {
            "topic": topic,
            "question_count": len(rows),
            "paper_count": len(covered_sources),
            "year_count": len(covered_years),
            "eligible_paper_count": paper_total,
            "eligible_year_count": year_total,
            "paper_coverage": _safe_divide(len(covered_sources), paper_total),
            "year_coverage": _safe_divide(len(covered_years), year_total),
            "density": _safe_divide(len(rows), paper_total),
            "cumulative_points": sum(points),
            "average_points": _safe_divide(sum(points), len(points)),
            "max_points": max(points, default=0.0),
            "point_share": _safe_divide(sum(points), all_points),
            "type_distribution": dict(sorted(counts.items())),
            "type_point_totals": dict(sorted(points_by_type.items())),
            "type_diversity": len(counts),
            "most_recent_year": max(covered_years, default=None),
            "continuity_years": sorted(covered_years),
            "repeated_pattern_ids": sorted(pattern_occurrences),
            "question_ids": sorted(str(row["question_id"]) for row in rows),
            "evidence_ids": _evidence_ids(rows),
        }
    return metrics


def normalize_topic_metrics(raw: dict[str, dict]) -> dict[str, dict]:
    """Normalize cross-topic comparators with zero-denominator protection."""
    fields = ("density", "point_share", "average_points", "max_points", "type_diversity")
    maxima = {field: max((float(item.get(field, 0.0)) for item in raw.values()), default=0.0) for field in fields}
    result: dict[str, dict] = {}
    for topic, item in raw.items():
        result[topic] = dict(item)
        result[topic].update({
            "density_norm": _safe_divide(float(item["density"]), maxima["density"]),
            "point_share_norm": _safe_divide(float(item["point_share"]), maxima["point_share"]),
            "average_points_norm": _safe_divide(float(item["average_points"]), maxima["average_points"]),
            "max_points_norm": _safe_divide(float(item["max_points"]), maxima["max_points"]),
            "type_diversity_norm": _safe_divide(float(item["type_diversity"]), maxima["type_diversity"]),
        })
    return result


def _tier(score: float, config: Mapping[str, Any]) -> str:
    tiers = config["tier_thresholds"]
    for label in ("核心必掌握", "高优先级", "中优先级", "低频补漏"):
        if score >= float(tiers[label]):
            return label
    return "低频补漏"


def score_topic(metrics: dict, config: dict) -> dict:
    """Apply 35/40/25 weights, retaining each unrounded component and input."""
    config = validate_config(config)
    if not isinstance(metrics, Mapping):
        raise ValueError("metrics must be an object")
    result = dict(metrics)
    formula_fields = {
        "paper_coverage", "year_coverage", "density_norm", "point_share_norm",
        "average_points_norm", "max_points_norm", "type_diversity_norm",
        "cumulative_points", "type_point_totals",
    }
    supplied_formula_fields = formula_fields.intersection(metrics)
    if "importance_score" in metrics and not supplied_formula_fields:
        score = _number(metrics["importance_score"], "importance_score", minimum=0, maximum=100)
        result["tier"] = _tier(score, config)
        return result
    if "importance_score" in metrics:
        raise ValueError("importance_score cannot be combined with full scoring metrics")
    missing_fields = formula_fields - set(metrics)
    if missing_fields:
        raise ValueError(f"missing full scoring metrics: {', '.join(sorted(missing_fields))}")
    normalized_fields = (
        "paper_coverage", "year_coverage", "density_norm", "point_share_norm",
        "average_points_norm", "max_points_norm", "type_diversity_norm",
    )
    for field in normalized_fields:
        result[field] = _number(result[field], field, minimum=0, maximum=1)
    total_points = _number(result["cumulative_points"], "cumulative_points", minimum=0)
    point_totals = result["type_point_totals"]
    if not isinstance(point_totals, Mapping):
        raise ValueError("type_point_totals must be an object")
    validated_point_totals: dict[str, float] = {}
    for form, points in point_totals.items():
        if not isinstance(form, str) or not form.strip():
            raise ValueError("type_point_totals keys must be non-empty strings")
        validated_point_totals[form] = _number(points, f"type_point_totals.{form}", minimum=0)
    # Point totals are accounting facts: tolerance is absolute, never scaled by paper size.
    if not math.isclose(
        sum(validated_point_totals.values()), total_points, rel_tol=0, abs_tol=ACCOUNTING_ABS_TOLERANCE
    ):
        raise ValueError("type_point_totals must sum to cumulative_points")
    result["cumulative_points"] = total_points
    result["type_point_totals"] = validated_point_totals
    type_weights = {key: float(value) for key, value in config["question_type_weights"].items()}
    point_totals = validated_point_totals
    known_points = sum(float(value) for form, value in point_totals.items() if form in type_weights)
    result["unknown_question_types"] = sorted(form for form in point_totals if form not in type_weights)
    result["form_complexity"] = _derived_unit_interval(
        _safe_divide(
            sum(float(points) * type_weights[form] for form, points in point_totals.items() if form in type_weights),
            total_points,
        ) if known_points else 0.0,
        "form_complexity",
    )
    result["advanced_form_share"] = _derived_unit_interval(
        _safe_divide(
            sum(
                float(points)
                for form, points in point_totals.items()
                if form in type_weights and type_weights[form] >= float(config["advanced_form_minimum"])
            ),
            total_points,
        ),
        "advanced_form_share",
    )
    frequency = config["frequency_weights"]
    points = config["point_weights"]
    forms = config["form_weights"]
    result["frequency_score"] = float(config["score_weights"]["frequency"]) * (
        float(frequency["paper_coverage"]) * float(result.get("paper_coverage", 0.0))
        + float(frequency["year_coverage"]) * float(result.get("year_coverage", 0.0))
        + float(frequency["density_norm"]) * float(result.get("density_norm", 0.0))
    )
    result["point_score"] = float(config["score_weights"]["points"]) * (
        float(points["point_share_norm"]) * float(result.get("point_share_norm", 0.0))
        + float(points["average_points_norm"]) * float(result.get("average_points_norm", 0.0))
        + float(points["max_points_norm"]) * float(result.get("max_points_norm", 0.0))
    )
    result["form_score"] = float(config["score_weights"]["forms"]) * (
        float(forms["form_complexity"]) * float(result["form_complexity"])
        + float(forms["type_diversity_norm"]) * float(result.get("type_diversity_norm", 0.0))
        + float(forms["advanced_form_share"]) * float(result["advanced_form_share"])
    )
    result["importance_score"] = result["frequency_score"] + result["point_score"] + result["form_score"]
    if result["importance_score"] > 100 + 1e-9:
        raise ValueError("calculated importance_score exceeds 100")
    result["tier"] = _tier(float(result["importance_score"]), config)
    result["published_scores"] = {key: round(float(result[key]), 2) for key in ("frequency_score", "point_score", "form_score", "importance_score")}
    return result


def rank_topics(topics: Mapping[str, Mapping[str, Any]]) -> list[str]:
    """Return deterministic ranking; status never changes the evidence-based tie breakers."""
    return sorted(topics, key=lambda topic: (
        -float(topics[topic].get("importance_score", 0.0)),
        -float(topics[topic].get("cumulative_points", 0.0)),
        -float(topics[topic].get("paper_coverage", 0.0)),
        -int(topics[topic].get("question_count", 0)),
        topic,
    ))


def _dominant_form(distribution: Mapping[str, int]) -> str | None:
    return sorted(distribution, key=lambda form: (-int(distribution[form]), form))[0] if distribution else None


def compute_year_topic_metrics(
    questions: list[dict],
    sources: dict,
    config: dict,
    taxonomy: dict[str, dict[str, Any]] | None = None,
) -> list[dict]:
    """Build complete topic × calendar-year rows, preserving unavailable years explicitly."""
    config = validate_config(config)
    eligible = eligible_questions(questions, sources, taxonomy)
    canonical = canonical_sources(sources)
    canonical_years = {
        source_id: _calendar_year(sources[source_id]["year"])
        for source_id in canonical
        if _try_calendar_year(sources[source_id].get("year")) is not None
    }
    all_years = sorted(
        {
            year
            for source in sources.values()
            if (year := _try_calendar_year(source.get("year"))) is not None
        }
    )
    eligible_years = set(canonical_years.values())
    topic_names = _topics(questions, taxonomy)
    rows: list[dict] = []
    metric_weights = config["trend_settings"]["metric_weights"]
    for topic in topic_names:
        previous_form: str | None = None
        has_preceding_eligible_observation = False
        for year in all_years:
            source_ids = {source_id for source_id, source_year in canonical_years.items() if source_year == year}
            is_eligible = bool(source_ids)
            year_questions = [row for row in eligible if str(row["source_id"]) in source_ids]
            topic_questions = [row for row in year_questions if row["primary_topic"].strip() == topic]
            total_points = sum(float(row["points"]) for row in year_questions)
            topic_points = sum(float(row["points"]) for row in topic_questions)
            distribution = Counter(str(row["question_type"]) for row in topic_questions)
            dominant = _dominant_form(distribution)
            transition = None
            if is_eligible and has_preceding_eligible_observation and dominant != previous_form:
                transition = f"{previous_form} -> {dominant}"
            if is_eligible:
                previous_form = dominant
                has_preceding_eligible_observation = True
            question_share = _safe_divide(len(topic_questions), len(year_questions)) if is_eligible else None
            point_share = _safe_divide(topic_points, total_points) if is_eligible else None
            row = {
                "topic": topic,
                "year": year,
                "eligible": is_eligible,
                "availability": "eligible" if is_eligible else "unavailable",
                "eligible_paper_count": len(source_ids),
                "total_eligible_question_count": len(year_questions) if is_eligible else None,
                "topic_question_count": len(topic_questions) if is_eligible else None,
                "question_share": question_share,
                "total_known_paper_points": total_points if is_eligible else None,
                "topic_known_points": topic_points if is_eligible else None,
                "point_share": point_share,
                "type_distribution": dict(sorted(distribution.items())),
                "form_distribution": dict(sorted(distribution.items())),
                "dominant_form": dominant,
                "form_transition": transition,
                "question_ids": sorted(str(row["question_id"]) for row in topic_questions),
                "evidence_ids": _evidence_ids(topic_questions),
                "trend_value": (
                    float(metric_weights["question_share"]) * question_share + float(metric_weights["point_share"]) * point_share
                    if is_eligible else None
                ),
            }
            rows.append(row)
    return rows


def classify_topic_trend(year_rows: list[dict], config: dict) -> dict:
    """Fit OLS to actual eligible calendar years; never extrapolate a future exam."""
    config = validate_config(config)
    observed = sorted((row for row in year_rows if row.get("eligible") and row.get("trend_value") is not None), key=lambda row: row["year"])
    values = [(float(row["year"]), float(row["trend_value"])) for row in observed]
    if len(values) < 2:
        slope = 0.0
    else:
        mean_x = sum(x for x, _ in values) / len(values)
        mean_y = sum(y for _, y in values) / len(values)
        denominator = sum((x - mean_x) ** 2 for x, _ in values)
        slope = _safe_divide(sum((x - mean_x) * (y - mean_y) for x, y in values), denominator)
    minimum = int(config["trend_settings"]["minimum_observed_years"])
    nonzero_indices = [index for index, (_, value) in enumerate(values) if value > 0]
    has_zero = any(value <= 0 for _, value in values)
    intermittent = bool(nonzero_indices and has_zero)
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
    transitions = [
        {"year": row["year"], "transition": row["form_transition"]}
        for row in observed if row.get("form_transition")
    ]
    return {"slope": slope, "label": label, "observed_years": [int(x) for x, _ in values], "form_transitions": transitions}


def _is_resolved_duplicate_exclusion(
    row: Mapping[str, Any], reasons: tuple[str, ...], sources: Mapping[str, Mapping[str, Any]]
) -> bool:
    """A selected canonical counterpart resolves a duplicate upload without invalidating the topic."""
    if reasons != ("source_not_canonical",):
        return False
    group = row.get("source_duplicate_group")
    if group is None:
        return False
    source_id = row.get("source_id")
    own_source = sources.get(source_id)
    if not isinstance(own_source, Mapping):
        return False
    if (
        own_source.get("status") != "VERIFIED"
        or own_source.get("processed_state") != "DUPLICATE"
        or own_source.get("source_duplicate_group") != group
    ):
        return False
    canonical_matches = [
        source_id
        for source_id, source in sources.items()
        if source_id != row.get("source_id")
        and source.get("source_duplicate_group") == group
        and source.get("status") == "VERIFIED"
        and source.get("processed_state") == "CANONICAL"
    ]
    return len(canonical_matches) == 1


def _topic_review_reasons(
    questions: list[dict],
    sources: dict,
    taxonomy: dict[str, dict[str, Any]] | None = None,
    reviews: list[dict[str, Any]] | None = None,
    *,
    include_formal_reviews: bool = False,
) -> dict[str, list[str]]:
    reasons = eligibility_exclusion_reasons(questions, sources, taxonomy)
    grouped: dict[str, set[str]] = defaultdict(set)
    for row in questions:
        topic = row.get("primary_topic")
        if not isinstance(topic, str) or not topic.strip():
            continue
        row_reasons = reasons.get(str(row.get("question_id")), ())
        if not _is_resolved_duplicate_exclusion(row, row_reasons, sources):
            grouped[topic.strip()].update(row_reasons)
    question_topics = {
        str(row.get("question_id")): str(row.get("primary_topic")).strip()
        for row in questions
        if isinstance(row.get("primary_topic"), str) and row.get("primary_topic").strip()
    }
    review_issue_types = set(CUSTOM_REVIEW_ISSUES)
    if include_formal_reviews:
        review_issue_types.update(EXPLICIT_REVIEW_ISSUES)
    for review in reviews or []:
        if review.get("status") == "OPEN" and review.get("issue_type") in review_issue_types:
            topic = question_topics.get(str(review.get("question_id")))
            if topic:
                grouped[topic].add(f"review_required:{review.get('issue_type')}")
    return {topic: sorted(reason for reason in values if reason) for topic, values in grouped.items()}


def compute_analysis(workbook_path: Path, config_path: Path) -> dict:
    """Load a workbook and return a JSON-ready, fully traceable analysis object."""
    workbook_path = Path(workbook_path)
    config_path = Path(config_path)
    if not workbook_path.is_file():
        raise ValueError(f"workbook does not exist: {workbook_path}")
    if not config_path.is_file():
        raise ValueError(f"config does not exist: {config_path}")
    try:
        config = validate_config(json.loads(config_path.read_text(encoding="utf-8")))
    except json.JSONDecodeError as error:
        raise ValueError("config must be valid JSON") from error
    sources = load_source_registry(workbook_path)
    questions = load_questions(workbook_path)
    taxonomy = load_taxonomy(workbook_path)
    reviews = load_review_required(workbook_path)
    generated_reviews = generated_metadata_reviews(questions, sources, reviews)
    all_reviews = reviews + [
        {
            "review_id": row[0], "question_id": row[1], "source_id": row[2], "issue_type": row[3],
            "evidence": row[4], "status": row[5], "resolution": row[6],
        }
        for row in generated_reviews
    ]
    usable_eligible_evidence = bool(eligible_questions(questions, sources, taxonomy))
    raw = compute_raw_topic_metrics(questions, sources, taxonomy)
    normalized = normalize_topic_metrics(raw)
    review = _topic_review_reasons(
        questions,
        sources,
        taxonomy,
        all_reviews,
        include_formal_reviews=not usable_eligible_evidence,
    )
    topics: dict[str, dict] = {}
    year_rows = compute_year_topic_metrics(questions, sources, config, taxonomy)
    low = config["low_confidence_minimums"]
    for topic, metrics in normalized.items():
        scored = score_topic(metrics, config)
        review_reasons = list(review.get(topic, []))
        review_reasons.extend(f"unknown_question_type:{form}" for form in scored["unknown_question_types"])
        review_reasons = sorted(set(review_reasons))
        low_confidence = (
            int(scored["paper_count"]) < int(low["papers"])
            or int(scored["year_count"]) < int(low["years"])
        )
        explicit_review = any(reason.startswith("review_required:") for reason in review_reasons)
        if not usable_eligible_evidence:
            # BLOCKED is the strongest source-derived state when no formal
            # evidence can be used.  An explicitly recorded OPEN review is a
            # deliberate override for the affected topic only.
            score_status = "REVIEW_REQUIRED" if explicit_review else "BLOCKED"
        elif "taxonomy_blocked" in review_reasons:
            score_status = "BLOCKED"
        elif not scored["question_count"]:
            score_status = "REVIEW_REQUIRED" if review_reasons else "BLOCKED"
        elif review_reasons:
            score_status = "REVIEW_REQUIRED"
        elif low_confidence:
            score_status = "LOW_CONFIDENCE"
        else:
            score_status = "SCORED"
        topic_rows = [row for row in year_rows if row["topic"] == topic]
        scored.update({
            "score_status": score_status,
            "analysis_confidence": "LOW" if low_confidence else "HIGH",
            "review_reasons": review_reasons,
            "year_series": topic_rows,
            "trend": classify_topic_trend(topic_rows, config),
        })
        topics[topic] = scored
    order = rank_topics(topics)
    for rank, topic in enumerate(order, start=1):
        topics[topic]["rank"] = rank
    exclusions = eligibility_exclusion_reasons(questions, sources, taxonomy)
    statuses = [topic["score_status"] for topic in topics.values()]
    if not statuses or all(status in {"BLOCKED", "NOT_SCORED"} for status in statuses):
        analysis_state = "BLOCKED"
    elif any(status in {"BLOCKED", "REVIEW_REQUIRED"} for status in statuses):
        analysis_state = "REVIEW_REQUIRED"
    else:
        analysis_state = "VERIFIED"
    result = {
        "analysis_config": config,
        "topics": topics,
        "topic_order": order,
        "eligible_source_ids": sorted(canonical_sources(sources)),
        "eligibility_exclusions": {question_id: list(reasons) for question_id, reasons in exclusions.items() if reasons},
        "analysis_state": analysis_state,
    }
    if generated_reviews:
        result["generated_review_rows"] = generated_reviews
    return result


def safe_output_path(workbook_parent: Path, output_path: Path) -> Path:
    """Require output to stay under a caller-selected existing result directory."""
    parent = Path(workbook_parent).resolve()
    candidate = Path(output_path).resolve()
    try:
        candidate.relative_to(parent)
    except ValueError as error:
        raise ValueError("output path must remain within the workbook directory") from error
    if candidate.suffix.lower() != ".json":
        raise ValueError("output path must use a .json suffix")
    return candidate


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--workbook", required=True, type=Path)
    parser.add_argument("--config", required=True, type=Path)
    parser.add_argument("--output", required=True, type=Path)
    arguments = parser.parse_args(argv)
    output = safe_output_path(arguments.workbook.resolve().parent, arguments.output)
    output.parent.mkdir(parents=True, exist_ok=True)
    output.write_text(json.dumps(compute_analysis(arguments.workbook, arguments.config), ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
