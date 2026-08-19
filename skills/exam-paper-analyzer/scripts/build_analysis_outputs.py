#!/usr/bin/env python3
"""Write the traceable derived workbook sheets and accompanying Markdown report."""

from __future__ import annotations

import argparse
import hashlib
import json
import sys
from collections import defaultdict
from pathlib import Path
from typing import Any, Iterable

from openpyxl import load_workbook
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

SCRIPT_DIR = Path(__file__).resolve().parent
if str(SCRIPT_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPT_DIR))

from _analysis_common import (  # noqa: E402
    eligibility_exclusion_reasons,
    load_questions,
    load_source_registry,
    load_taxonomy,
    _normalize_review_text,
    _normalize_review_year,
)


SOURCE_SHEETS = ("Questions", "Knowledge Taxonomy", "Review Required", "Source Registry")
SHEET_ORDER = (
    "Questions", "Knowledge Taxonomy", "Topic Statistics", "Year × Topic", "Practice Index", "Repeated Patterns",
    "Review Required", "Source Registry", "Topic Explanations", "Topic Evidence", "Question Type Trends", "Analysis Config",
)

STATISTICS_HEADERS = (
    "canonical_topic", "rank", "question_count", "covered_paper_count", "eligible_paper_count", "paper_coverage",
    "covered_year_count", "eligible_year_count", "year_coverage", "density", "density_norm", "cumulative_points", "point_share", "point_share_norm",
    "average_points", "average_points_norm", "maximum_points", "maximum_points_norm", "question_types", "type_point_totals", "type_diversity", "type_diversity_norm",
    "form_complexity", "advanced_form_share", "repeated_pattern_ids", "frequency_component", "points_component", "forms_component", "importance_score",
    "priority_tier", "score_status", "confidence", "evidence_ids", "question_ids", "review_reasons",
)
YEAR_TOPIC_HEADERS = (
    "canonical_topic", "year", "eligibility_state", "eligible_paper_count", "topic_question_count",
    "total_eligible_question_count", "question_share", "topic_known_points", "total_known_paper_points", "point_share",
    "form_distribution", "dominant_form", "form_transition", "trend_value", "ols_slope", "trend_label", "observed_year_count",
    "evidence_ids", "question_ids", "aggregation_rule",
)
PRACTICE_HEADERS = (
    "canonical_topic", "difficulty", "year", "exam_version", "question_id", "original_number", "points", "source_file", "source_page", "source_anchor",
)
DIFFICULTY_ORDER = {"基础": 0, "中等": 1, "综合": 2}
PATTERN_HEADERS = ("repeated_pattern_id", "similarity_basis", "question_ids", "review_state", "notes")
EXPLANATION_HEADERS = (
    "canonical_topic", "topic_definition", "tested_capability", "prerequisites", "core_methods", "key_points", "difficult_points",
    "common_error_modes", "evidence_scope", "explanation_evidence_ids", "score_status", "confidence",
)
EVIDENCE_HEADERS = (
    "evidence_id", "canonical_topic", "claim_type", "claim_text", "evidence_scope", "question_ids", "source_ids",
    "calculation_reference", "status", "notes", "question_id", "original_text", "points", "question_type", "source_file",
    "source_page", "source_anchor", "relationship", "formal_question_contribution", "formal_point_contribution",
)
TRENDS_HEADERS = (
    "canonical_topic", "year", "eligibility_state", "question_share", "point_share", "form_distribution", "form_transition",
    "ols_slope", "trend_label", "slope_threshold", "observed_year_count", "evidence_ids", "question_ids", "trend_value",
)
CONFIG_HEADERS = (
    "config_id", "effective_config_json", "score_weights", "frequency_weights", "point_weights", "form_weights", "tier_thresholds",
    "question_type_weights", "advanced_form_minimum", "low_confidence_minimums", "trend_settings", "formula_reference", "effective_at",
)

HEADER_FILL = PatternFill("solid", fgColor="1F4E78")
HEADER_FONT = Font(color="FFFFFF", bold=True)
TIER_FILLS = {
    "核心必掌握": "C6E0B4", "高优先级": "FFE699", "中优先级": "FCE4D6", "低频补漏": "D9EAF7",
}


def _string(value: object) -> str:
    if value is None:
        return ""
    if isinstance(value, list):
        return "; ".join(str(item) for item in value)
    if isinstance(value, dict):
        return json.dumps(value, ensure_ascii=False, sort_keys=True)
    return str(value)


def _declared_evidence_ids(value: object) -> list[str]:
    if not isinstance(value, str):
        return []
    return [part.strip() for part in value.split(";") if part.strip()]


def _bundled_default_config() -> dict[str, Any]:
    """Load the bundled default only to choose its stable display ID."""
    path = SCRIPT_DIR.parent / "assets" / "default-analysis-config.json"
    try:
        value = json.loads(path.read_text(encoding="utf-8"))
    except (OSError, UnicodeError, json.JSONDecodeError):
        return {}
    return value if isinstance(value, dict) else {}


def _formula_reference(config: dict[str, Any]) -> str:
    weights = config.get("score_weights", {})
    if weights == {"frequency": 35, "points": 40, "forms": 25}:
        return "importance_score = 0.35 frequency + 0.40 points + 0.25 forms; OLS uses calendar years"
    return (
        f"importance_score = {float(weights.get('frequency', 0)) / 100:.6g} frequency + "
        f"{float(weights.get('points', 0)) / 100:.6g} points + "
        f"{float(weights.get('forms', 0)) / 100:.6g} forms; OLS uses calendar years"
    )


def _header_index(sheet) -> dict[str, int]:
    return {str(cell.value).strip(): index for index, cell in enumerate(sheet[1], start=1) if cell.value is not None}


def _source_records(workbook, sheet_name: str) -> list[dict[str, Any]]:
    sheet = workbook[sheet_name]
    headers = _header_index(sheet)
    records: list[dict[str, Any]] = []
    for values in sheet.iter_rows(min_row=2, values_only=True):
        if not any(value is not None and (not isinstance(value, str) or value.strip()) for value in values):
            continue
        record = {header: values[column - 1] if column <= len(values) else None for header, column in headers.items()}
        if sheet_name == "Source Registry":
            status = record.get("status")
            metadata_issues: list[str] = []
            record["year"] = _normalize_review_year(record.get("year"), status, metadata_issues)
            for field in ("source_file", "exam_version", "semester", "last_processed_at"):
                record[field] = _normalize_review_text(record.get(field), field, status, metadata_issues)
        elif sheet_name == "Questions":
            status = record.get("digitization_status")
            metadata_issues = []
            record["year"] = _normalize_review_year(record.get("year"), status, metadata_issues)
            for field in ("exam_version", "source_file", "question_number"):
                record[field] = _normalize_review_text(record.get(field), field, status, metadata_issues)
        records.append(record)
    return records


def _taxonomy_by_topic(workbook) -> dict[str, dict[str, Any]]:
    if "Knowledge Taxonomy" not in workbook.sheetnames:
        return {}
    return {
        str(row["canonical_topic"]).strip(): row
        for row in _source_records(workbook, "Knowledge Taxonomy")
        if row.get("canonical_topic") is not None and str(row["canonical_topic"]).strip()
    }


def _remove_derived_sheets(workbook) -> None:
    for name in SHEET_ORDER:
        if name not in SOURCE_SHEETS and name in workbook.sheetnames:
            del workbook[name]


def _create_sheet(workbook, name: str, headers: Iterable[str]):
    sheet = workbook.create_sheet(name)
    sheet.append(list(headers))
    return sheet


def _eligible_lookup(workbook_path: Path) -> tuple[set[str], dict[str, dict[str, Any]]]:
    questions = load_questions(workbook_path)
    sources = load_source_registry(workbook_path)
    taxonomy = load_taxonomy(workbook_path)
    exclusions = eligibility_exclusion_reasons(questions, sources, taxonomy)
    return {question["question_id"] for question in questions if not exclusions.get(question["question_id"])}, sources


def _append_generated_reviews(workbook, analysis: dict[str, Any]) -> None:
    """Materialize compute's deterministic metadata reviews idempotently."""
    rows = analysis.get("generated_review_rows", [])
    if not rows or "Review Required" not in workbook.sheetnames:
        return
    sheet = workbook["Review Required"]
    headers = _header_index(sheet)
    existing = {
        (str(sheet.cell(row, headers["question_id"]).value), str(sheet.cell(row, headers["source_id"]).value), str(sheet.cell(row, headers["issue_type"]).value))
        for row in range(2, sheet.max_row + 1)
    }
    for review in rows:
        key = (str(review[1]), str(review[2]), str(review[3]))
        if key in existing:
            continue
        sheet.append(list(review))
        existing.add(key)


def _topic_evidence_ids(workbook, analysis: dict) -> dict[str, list[str]]:
    output: dict[str, list[str]] = defaultdict(list)
    for row in _source_records(workbook, "Topic Evidence"):
        if row.get("relationship") == "primary-topic" and row.get("formal_question_contribution"):
            output[_string(row.get("canonical_topic"))].append(_string(row.get("evidence_id")))
    for topic in analysis["topics"]:
        output[topic] = sorted(output[topic])
    return output


def _style_sheet(sheet, *, percentage_headers: set[str] = frozenset(), decimal_headers: set[str] = frozenset(), tier_header: str | None = None) -> None:
    sheet.freeze_panes = "A2"
    sheet.auto_filter.ref = f"A1:{get_column_letter(sheet.max_column)}{max(sheet.max_row, 1)}"
    headers = _header_index(sheet)
    for cell in sheet[1]:
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    for row in sheet.iter_rows(min_row=2):
        for cell in row:
            cell.alignment = Alignment(vertical="top", wrap_text=True)
    for header, column in headers.items():
        values = [_string(sheet.cell(row=row, column=column).value) for row in range(1, min(sheet.max_row, 100) + 1)]
        width = 24 if column == 1 else min(48, max(12, max((len(value) for value in values), default=12) + 2))
        sheet.column_dimensions[get_column_letter(column)].width = width
        if header in percentage_headers:
            for row in range(2, sheet.max_row + 1):
                sheet.cell(row=row, column=column).number_format = "0.0%"
        elif header in decimal_headers:
            for row in range(2, sheet.max_row + 1):
                sheet.cell(row=row, column=column).number_format = "0.00"
    sheet.row_dimensions[1].height = 32
    if tier_header and tier_header in headers and sheet.max_row > 1:
        letter = get_column_letter(headers[tier_header])
        target = f"A2:{get_column_letter(sheet.max_column)}{sheet.max_row}"
        for tier, color in TIER_FILLS.items():
            sheet.conditional_formatting.add(target, FormulaRule(formula=[f'${letter}2="{tier}"'], fill=PatternFill("solid", fgColor=color)))


def write_topic_statistics(workbook, analysis: dict) -> None:
    sheet = _create_sheet(workbook, "Topic Statistics", STATISTICS_HEADERS)
    evidence_ids = _topic_evidence_ids(workbook, analysis)
    for topic in analysis["topic_order"]:
        metrics = analysis["topics"][topic]
        sheet.append([
            topic, metrics["rank"], metrics["question_count"], metrics["paper_count"], metrics["eligible_paper_count"], float(metrics["paper_coverage"]),
            metrics["year_count"], metrics["eligible_year_count"], float(metrics["year_coverage"]), float(metrics["density"]), float(metrics["density_norm"]),
            float(metrics["cumulative_points"]), float(metrics["point_share"]), float(metrics["point_share_norm"]), float(metrics["average_points"]), float(metrics["average_points_norm"]),
            float(metrics["max_points"]), float(metrics["max_points_norm"]), _string(metrics["type_distribution"]), _string(metrics["type_point_totals"]), metrics["type_diversity"], float(metrics["type_diversity_norm"]),
            float(metrics["form_complexity"]), float(metrics["advanced_form_share"]), _string(metrics["repeated_pattern_ids"]), round(float(metrics["frequency_score"]), 2), round(float(metrics["point_score"]), 2), round(float(metrics["form_score"]), 2), round(float(metrics["importance_score"]), 2),
            metrics["tier"], metrics["score_status"], metrics["analysis_confidence"], "; ".join(evidence_ids[topic]), "; ".join(metrics["question_ids"]), "; ".join(metrics["review_reasons"]),
        ])
    _style_sheet(sheet, percentage_headers={"paper_coverage", "year_coverage", "point_share", "point_share_norm", "advanced_form_share"}, decimal_headers={"density", "density_norm", "average_points", "average_points_norm", "maximum_points", "maximum_points_norm", "form_complexity", "type_diversity_norm", "frequency_component", "points_component", "forms_component", "importance_score"}, tier_header="priority_tier")


def write_year_topic(workbook, analysis: dict) -> None:
    sheet = _create_sheet(workbook, "Year × Topic", YEAR_TOPIC_HEADERS)
    for topic in analysis["topic_order"]:
        metrics = analysis["topics"][topic]
        trend = metrics["trend"]
        for row in metrics["year_series"]:
            state = "eligible-appearance" if row["eligible"] and row["topic_question_count"] else "eligible-zero" if row["eligible"] else "no-eligible-paper"
            sheet.append([
                topic, row["year"], state, row["eligible_paper_count"], row["topic_question_count"], row["total_eligible_question_count"], row["question_share"],
                row["topic_known_points"], row["total_known_paper_points"], row["point_share"], _string(row["form_distribution"]), row["dominant_form"], row["form_transition"],
                row["trend_value"], trend["slope"], trend["label"], len(trend["observed_years"]), "; ".join(row["evidence_ids"]), "; ".join(row["question_ids"]),
                "primary-topic-only; eligible zero is numeric 0; no eligible paper is unavailable",
            ])
    _style_sheet(sheet, percentage_headers={"question_share", "point_share", "trend_value"}, decimal_headers={"ols_slope"})


def write_practice_index(workbook, analysis: dict) -> None:
    sheet = _create_sheet(workbook, "Practice Index", PRACTICE_HEADERS)
    questions = _source_records(workbook, "Questions")
    rank = {topic: index for index, topic in enumerate(analysis["topic_order"])}
    def difficulty(row: dict[str, Any]) -> str:
        value = row.get("difficulty")
        return _string(value).strip() if value is not None and _string(value).strip() else "待定"

    def sort_key(row: dict[str, Any]) -> tuple[int, int, str]:
        value = difficulty(row)
        return (DIFFICULTY_ORDER.get(value, 9999), rank.get(_string(row.get("primary_topic")), 9999), _string(row.get("question_id")))

    for question in sorted(questions, key=sort_key):
        difficulty_value = difficulty(question)
        sheet.append([
            question.get("primary_topic"), difficulty_value, question.get("year"), question.get("exam_version"), question.get("question_id"), question.get("question_number"), question.get("points"),
            question.get("source_file"), question.get("source_page"), question.get("source_anchor"),
        ])
    _style_sheet(sheet)


def write_repeated_patterns(workbook, analysis: dict) -> None:
    sheet = _create_sheet(workbook, "Repeated Patterns", PATTERN_HEADERS)
    groups: dict[str, list[str]] = defaultdict(list)
    for question in _source_records(workbook, "Questions"):
        pattern = question.get("repeated_pattern_id")
        if pattern:
            groups[str(pattern)].append(_string(question.get("question_id")))
    for pattern, identifiers in sorted(groups.items()):
        sheet.append([pattern, "same recorded repeated_pattern_id", "; ".join(sorted(identifiers)), "VERIFIED", "Cross-paper identity is preserved; duplicate uploads do not contribute formal totals."])
    _style_sheet(sheet)


def write_topic_evidence(workbook, analysis: dict) -> None:
    sheet = _create_sheet(workbook, "Topic Evidence", EVIDENCE_HEADERS)
    # The caller attaches the formal eligibility set to avoid trusting display values in the source sheet.
    eligible_ids = getattr(workbook, "_analysis_eligible_ids", set())
    for topic, taxonomy in sorted(_taxonomy_by_topic(workbook).items()):
        scope = _string(taxonomy.get("evidence_scope"))
        for evidence_id in _declared_evidence_ids(taxonomy.get("explanation_evidence_ids")):
            sheet.append([
                evidence_id, topic, "taxonomy-explanation", "Declared taxonomy explanation evidence", scope, "", "",
                "Knowledge Taxonomy!explanation_evidence_ids", "BLOCKED" if taxonomy.get("status") == "BLOCKED" else "DECLARED", "Declared provenance retained from Knowledge Taxonomy; no source locator was supplied.",
                "", "", None, "", "", None, "", "taxonomy-declared", 0, 0,
            ])
    for question in _source_records(workbook, "Questions"):
        primary = _string(question.get("primary_topic"))
        associations = [(primary, "primary-topic")]
        secondary = question.get("secondary_topics")
        if isinstance(secondary, str):
            associations.extend((part.strip(), "secondary-topic") for part in secondary.split(";") if part.strip())
        for index, (topic, relationship) in enumerate(associations, start=1):
            formal = relationship == "primary-topic" and question.get("question_id") in eligible_ids
            scope = _string(question.get("evidence_scope")) or "exam-set"
            sheet.append([
                f"EVID-{_string(question.get('question_id'))}-{index}", topic, "question-record", "Original question record supporting topic association", scope,
                _string(question.get("question_id")), _string(question.get("source_id")), "Questions!question_id; primary-topic-only formal aggregation",
                "VERIFIED" if formal else "NON_FORMAL", "Secondary associations preserve context but add zero formal contribution." if relationship == "secondary-topic" else "",
                question.get("question_id"), question.get("question_text"), question.get("points"), question.get("question_type"), question.get("source_file"), question.get("source_page"), question.get("source_anchor"),
                relationship, int(formal), float(question.get("points") or 0) if formal else 0,
            ])
    _style_sheet(sheet, decimal_headers={"points", "formal_point_contribution"})


def write_topic_explanations(workbook, analysis: dict) -> None:
    sheet = _create_sheet(workbook, "Topic Explanations", EXPLANATION_HEADERS)
    taxonomy = _taxonomy_by_topic(workbook)
    evidence_ids = _topic_evidence_ids(workbook, analysis)
    for topic in analysis["topic_order"]:
        item = taxonomy.get(topic, {})
        metrics = analysis["topics"][topic]
        scope = _string(item.get("evidence_scope")) or "exam-set"
        declared_ids = _string(item.get("explanation_evidence_ids"))
        sheet.append([
            topic, item.get("topic_definition", ""), item.get("tested_capability", ""), item.get("prerequisites", ""), item.get("core_methods", item.get("core_method", "")),
            item.get("key_points", ""), item.get("difficult_points", ""), item.get("common_error_modes", ""), scope,
            declared_ids if item else "; ".join(evidence_ids[topic]), metrics["score_status"], metrics["analysis_confidence"],
        ])
    _style_sheet(sheet)


def write_question_type_trends(workbook, analysis: dict) -> None:
    sheet = _create_sheet(workbook, "Question Type Trends", TRENDS_HEADERS)
    threshold = analysis["analysis_config"]["trend_settings"]["slope_threshold"]
    for topic in analysis["topic_order"]:
        metrics = analysis["topics"][topic]
        trend = metrics["trend"]
        for row in metrics["year_series"]:
            state = "eligible-appearance" if row["eligible"] and row["topic_question_count"] else "eligible-zero" if row["eligible"] else "no-eligible-paper"
            sheet.append([
                topic, row["year"], state, row["question_share"], row["point_share"], _string(row["form_distribution"]), row["form_transition"],
                trend["slope"], trend["label"], threshold, len(trend["observed_years"]), "; ".join(row["evidence_ids"]), "; ".join(row["question_ids"]), row["trend_value"],
            ])
    _style_sheet(sheet, percentage_headers={"question_share", "point_share", "trend_value", "slope_threshold"}, decimal_headers={"ols_slope"})


def write_analysis_config(workbook, analysis: dict) -> None:
    sheet = _create_sheet(workbook, "Analysis Config", CONFIG_HEADERS)
    config = analysis["analysis_config"]
    compact = lambda value: json.dumps(value, ensure_ascii=False, sort_keys=True)
    config_json = compact(config)
    effective_at = "config-sha256:" + hashlib.sha256(config_json.encode("utf-8")).hexdigest()[:16]
    config_id = analysis.get("analysis_config_id") or ("default-analysis-config" if config == _bundled_default_config() else "course-specific-analysis-config")
    sheet.append([
        config_id, config_json, compact(config["score_weights"]), compact(config["frequency_weights"]), compact(config["point_weights"]), compact(config["form_weights"]),
        compact(config["tier_thresholds"]), compact(config["question_type_weights"]), config["advanced_form_minimum"], compact(config["low_confidence_minimums"]), compact(config["trend_settings"]),
        _formula_reference(config), effective_at,
    ])
    _style_sheet(sheet)


def _reorder_sheets(workbook) -> None:
    workbook._sheets = [workbook[name] for name in SHEET_ORDER]


def write_markdown_report(path: Path, analysis: dict) -> None:
    sources = analysis.get("_source_records", [])
    excluded_sources = [source for source in sources if source.get("source_id") not in set(analysis["eligible_source_ids"])]
    lines = [
        "# Exam analysis report", "", f"Formal analysis state: **{analysis['analysis_state']}**.", "",
        f"Eligible canonical sources: {len(analysis['eligible_source_ids'])} ({', '.join(analysis['eligible_source_ids']) or 'none'}).",
        f"Excluded/non-eligible sources: {len(excluded_sources)} ({', '.join(_string(source.get('source_id')) for source in excluded_sources) or 'none'}).",
        f"Excluded or non-formal question records: {len(analysis['eligibility_exclusions'])}.", "",
        "## Limitations", "", "- Eligible zero-appearance years are numeric zero only when a canonical verified paper exists.", "- A calendar year with no eligible paper is unavailable (N/A), not a zero and is excluded from shares and OLS samples.", "- Trend labels describe supplied evidence only. No prediction or certainty about a future exam is made.", "",
        "## Ranked topic summary", "", "| Rank | Topic | Frequency | Points | Forms | Total | Tier | Status | Confidence | Evidence IDs |", "|---:|---|---:|---:|---:|---:|---|---|---|---|",
    ]
    for topic in analysis["topic_order"]:
        metrics = analysis["topics"][topic]
        ids = analysis.get("_topic_evidence_ids", {}).get(topic) or sorted({evidence for row in metrics["year_series"] for evidence in row["evidence_ids"]})
        lines.append(f"| {metrics['rank']} | {topic} | {metrics['frequency_score']:.2f} | {metrics['point_score']:.2f} | {metrics['form_score']:.2f} | {metrics['importance_score']:.2f} | {metrics['tier']} | {metrics['score_status']} | {metrics['analysis_confidence']} | {', '.join(ids) or '—'} |")
    for topic in analysis["topic_order"]:
        metrics = analysis["topics"][topic]
        taxonomy = analysis.get("_taxonomy", {}).get(topic, {})
        common_forms = ", ".join(sorted(metrics["type_distribution"])) or "none observed in eligible records"
        patterns = ", ".join(metrics["repeated_pattern_ids"]) or "none recorded"
        lines.extend([
            "", f"## {topic}", "",
            f"Definition: {_string(taxonomy.get('topic_definition')) or 'No course-material definition supplied.'}",
            f"Tested capability: {_string(taxonomy.get('tested_capability')) or 'Not supplied.'}",
            f"Prerequisites: {_string(taxonomy.get('prerequisites')) or 'Not supplied.'}",
            f"Core methods: {_string(taxonomy.get('core_methods', taxonomy.get('core_method', ''))) or 'Not supplied.'}",
            f"Key points: {_string(taxonomy.get('key_points')) or 'Not supplied.'}",
            f"Difficult points: {_string(taxonomy.get('difficult_points')) or 'Not supplied.'}",
            f"Common error modes: {_string(taxonomy.get('common_error_modes')) or 'Not supplied.'}",
            f"Common forms: {common_forms}.",
            f"Repeated patterns: {patterns}.",
            f"Importance components: frequency {metrics['frequency_score']:.2f}, points {metrics['point_score']:.2f}, forms {metrics['form_score']:.2f}; total {metrics['importance_score']:.2f}; tier **{metrics['tier']}**; confidence **{metrics['analysis_confidence']}**.",
            "", "### Year-by-year trend", "", "| Year | Eligibility | Question share | Point share | Trend value | Forms | Transition | Evidence IDs | Question IDs |", "|---:|---|---:|---:|---:|---|---|---|---|",
        ])
        for row in metrics["year_series"]:
            state = "eligible appearance" if row["eligible"] and row["topic_question_count"] else "eligible zero-appearance" if row["eligible"] else "no eligible paper (N/A)"
            number = lambda value: f"{value:.1%}" if value is not None else "N/A"
            lines.append(f"| {row['year']} | {state} | {number(row['question_share'])} | {number(row['point_share'])} | {number(row['trend_value'])} | {json.dumps(row['form_distribution'], ensure_ascii=False, sort_keys=True)} | {row['form_transition'] or '—'} | {', '.join(row['evidence_ids']) or '—'} | {', '.join(row['question_ids']) or '—'} |")
        transitions = [f"- {item['year']}: {item['transition']}" for item in metrics["trend"]["form_transitions"]] or ["- No observed transition."]
        lines.extend([
            "", f"Trend direction: **{metrics['trend']['label']}**; calendar-year OLS slope: {metrics['trend']['slope']:.4f}.",
            "", "### Question-form transitions", "", *transitions,
            "", "### Practice evidence and explanations", "",
            "- Topic definition, key points, and difficult points are maintained in `Topic Explanations`; their scope is explicitly separated from exam-set evidence.",
            f"- Exam evidence IDs: {', '.join(analysis.get('_topic_evidence_ids', {}).get(topic) or sorted({evidence for row in metrics['year_series'] for evidence in row['evidence_ids']})) or '—'}.",
            f"- Supporting question IDs: {', '.join(metrics['question_ids']) or '—'}.",
        ])
        for question in analysis.get("_question_records", []):
            if question.get("primary_topic") == topic and question.get("question_id") in set(metrics["question_ids"]):
                lines.append(
                    f"- {question['question_id']}: {question.get('source_file') or 'source file unavailable'} p. {question.get('source_page') or 'N/A'}, {question.get('source_anchor') or 'anchor N/A'}."
                )
    unresolved = [f"- {question_id}: {', '.join(reasons)}" for question_id, reasons in sorted(analysis["eligibility_exclusions"].items())]
    resolved: list[str] = []
    question_records = {str(row.get("question_id")): row for row in analysis.get("_question_records", [])}
    for review in analysis.get("_review_records", []):
        question = question_records.get(_string(review.get("question_id")), {})
        locator = f"{_string(question.get('source_file')) or 'source file unavailable'} p. {_string(question.get('source_page')) or 'N/A'}, {_string(question.get('source_anchor')) or 'anchor N/A'}"
        resolution = f"; resolution: {_string(review.get('resolution'))}" if _string(review.get("resolution")) else ""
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
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text("\n".join(lines), encoding="utf-8")


def build_outputs(workbook_path: Path, analysis: dict, report_path: Path) -> None:
    missing = [name for name in SOURCE_SHEETS if name not in load_workbook(workbook_path, read_only=True).sheetnames]
    if missing:
        raise ValueError(f"workbook is missing source sheet(s): {', '.join(missing)}")
    eligible_ids, _ = _eligible_lookup(workbook_path)
    workbook = load_workbook(workbook_path)
    _remove_derived_sheets(workbook)
    _append_generated_reviews(workbook, analysis)
    workbook._analysis_eligible_ids = eligible_ids
    # Evidence comes first logically so downstream sheets can reference its generated IDs.
    write_topic_evidence(workbook, analysis)
    analysis["_topic_evidence_ids"] = _topic_evidence_ids(workbook, analysis)
    analysis["_question_records"] = _source_records(workbook, "Questions")
    analysis["_source_records"] = _source_records(workbook, "Source Registry")
    analysis["_review_records"] = _source_records(workbook, "Review Required")
    analysis["_taxonomy"] = _taxonomy_by_topic(workbook)
    write_topic_statistics(workbook, analysis)
    write_year_topic(workbook, analysis)
    write_practice_index(workbook, analysis)
    write_repeated_patterns(workbook, analysis)
    write_topic_explanations(workbook, analysis)
    write_question_type_trends(workbook, analysis)
    write_analysis_config(workbook, analysis)
    _reorder_sheets(workbook)
    workbook.save(workbook_path)
    write_markdown_report(report_path, analysis)


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--workbook", required=True, type=Path)
    parser.add_argument("--analysis", required=True, type=Path)
    parser.add_argument("--report", required=True, type=Path)
    arguments = parser.parse_args(argv)
    if not arguments.analysis.is_file():
        raise ValueError(f"analysis does not exist: {arguments.analysis}")
    try:
        analysis = json.loads(arguments.analysis.read_text(encoding="utf-8"))
    except json.JSONDecodeError as error:
        raise ValueError("analysis must be valid JSON") from error
    build_outputs(arguments.workbook, analysis, arguments.report)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
