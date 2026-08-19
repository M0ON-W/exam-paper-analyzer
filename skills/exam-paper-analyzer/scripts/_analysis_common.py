from __future__ import annotations

from collections import Counter, defaultdict
from math import isfinite
from pathlib import Path
from typing import Any

from openpyxl import load_workbook


REQUIRED_COLUMNS = {
    "Source Registry": {
        "source_id",
        "source_file",
        "year",
        "semester",
        "exam_version",
        "status",
        "processed_state",
        "source_duplicate_group",
        "question_count",
        "total_points",
        "last_processed_at",
    },
    "Questions": {
        "question_id",
        "source_id",
        "year",
        "exam_version",
        "question_number",
        "points",
        "question_text",
        "primary_topic",
        "secondary_topics",
        "question_type",
        "source_file",
        "source_page",
        "source_anchor",
        "digitization_status",
        "source_duplicate_group",
        "repeated_pattern_id",
        "evidence_scope",
        "explanation_evidence_ids",
    },
    "Knowledge Taxonomy": {
        "canonical_topic",
        "status",
        "evidence_scope",
        "explanation_evidence_ids",
    },
}

FORMAL_QUESTION_FIELDS = (
    "question_text",
    "source_file",
    "source_page",
    "source_anchor",
    "primary_topic",
    "question_type",
    "points",
    "evidence_scope",
)

STRING_EVIDENCE_FIELDS = ("question_text", "source_file", "primary_topic", "question_type")


def _header_name(value: Any) -> str:
    if not isinstance(value, str):
        raise ValueError("workbook header cells must be non-empty strings")
    header = value.strip()
    if not header:
        raise ValueError("workbook header cells must be non-empty strings")
    return header


def _normal_cell(value: Any) -> object:
    if isinstance(value, str) and not value.strip():
        return None
    return value


def _is_blank(value: object) -> bool:
    return value is None or (isinstance(value, str) and not value.strip())


def _is_finite_number(value: object) -> bool:
    if isinstance(value, bool) or not isinstance(value, (int, float)):
        return False
    try:
        return isfinite(value)
    except OverflowError:
        return False


def _formal_field_reason(field_name: str, value: object) -> str | None:
    if _is_blank(value):
        return f"missing_{field_name}"
    if field_name in STRING_EVIDENCE_FIELDS:
        return None if isinstance(value, str) else f"invalid_type_{field_name}"
    if field_name == "source_page":
        if isinstance(value, str):
            return None
        if isinstance(value, bool) or not isinstance(value, (int, float)):
            return "invalid_type_source_page"
        if not _is_finite_number(value) or value <= 0 or not float(value).is_integer():
            return "invalid_value_source_page"
        return None
    if field_name == "source_anchor":
        if isinstance(value, str):
            return None
        if isinstance(value, bool) or not isinstance(value, (int, float)):
            return "invalid_type_source_anchor"
        return None if _is_finite_number(value) else "invalid_value_source_anchor"
    if field_name == "points":
        if isinstance(value, bool) or not isinstance(value, (int, float)):
            return "invalid_type_points"
        if not _is_finite_number(value) or value <= 0:
            return "invalid_value_points"
    if field_name == "evidence_scope":
        if not isinstance(value, str):
            return "invalid_type_evidence_scope"
        if value not in {"exam-set", "course-material", "analyst-inference"}:
            return "invalid_value_evidence_scope"
        if value != "exam-set":
            return "non_exam_evidence_scope"
    return None


def _stable_id(value: object, field_name: str) -> str:
    if value is None:
        raise ValueError(f"{field_name} must be a non-blank stable ID")
    if isinstance(value, bool):
        raise ValueError(f"{field_name} must be a non-blank stable ID")
    if isinstance(value, (int, float)):
        try:
            finite = isfinite(float(value))
        except (OverflowError, TypeError, ValueError):
            finite = False
        if not finite:
            raise ValueError(f"{field_name} must be a finite stable ID")
    text = str(value)
    if not text.strip():
        raise ValueError(f"{field_name} must be a non-blank stable ID")
    return text


def _stable_group_id(value: object, field_name: str) -> str:
    """Normalize a duplicate-group scalar while rejecting malformed cells."""
    if value is None or isinstance(value, bool):
        raise ValueError(f"{field_name} must be a non-blank stable ID")
    if not isinstance(value, (str, int, float)):
        raise ValueError(f"{field_name} must be a scalar stable ID")
    if isinstance(value, (int, float)):
        try:
            finite = isfinite(float(value))
        except (OverflowError, TypeError, ValueError):
            finite = False
        if not finite:
            raise ValueError(f"{field_name} must be a finite stable ID")
    text = str(value)
    if not text.strip():
        raise ValueError(f"{field_name} must be a non-blank stable ID")
    return text


def _review_only(status: object) -> bool:
    return status in {"DRAFT-UNVERIFIED", "BLOCKED"}


def _normalize_review_text(
    value: object,
    field_name: str,
    status: object,
    issues: list[str],
) -> str | None:
    """Normalize scalar text metadata on review-only rows.

    Excel commonly exposes an accidentally numeric version/file cell as an
    ``int`` or ``float``.  Such a value is safe to retain as review evidence
    only when it is a finite scalar; containers, booleans, and non-finite
    numbers remain malformed input.  Verified rows keep the strict text
    contract and are rejected instead of silently changing formal identity.
    """
    if _is_blank(value):
        if _review_only(status):
            if field_name not in issues:
                issues.append(field_name)
            return None
        return None
    if isinstance(value, str):
        return value
    if isinstance(value, bool) or not isinstance(value, (int, float)):
        raise ValueError(f"{field_name} must be text or a finite scalar on review-only rows")
    if not _is_finite_number(value):
        raise ValueError(f"{field_name} must be a finite scalar on review-only rows")
    if not _review_only(status):
        raise ValueError(f"{field_name} must be text")
    if field_name not in issues:
        issues.append(field_name)
    return str(value)


def _normalize_review_year(value: object, status: object, issues: list[str]) -> object:
    """Normalize a four-digit calendar year while preserving review evidence."""
    if _is_blank(value):
        if _review_only(status) and "year" not in issues:
            issues.append("year")
        return None
    if isinstance(value, bool) or isinstance(value, (list, tuple, dict)):
        raise ValueError("year must be a scalar")
    if isinstance(value, int):
        if 1000 <= value <= 9999:
            return value
        if _review_only(status):
            if "year" not in issues:
                issues.append("year")
            return value
        raise ValueError("year must be a four-digit calendar year")
    if isinstance(value, float):
        if not _is_finite_number(value):
            raise ValueError("year must be finite")
        if value.is_integer():
            integer = int(value)
            if 1000 <= integer <= 9999:
                return integer
            if _review_only(status):
                if "year" not in issues:
                    issues.append("year")
                return integer
            raise ValueError("year must be a four-digit calendar year")
        if _review_only(status):
            if "year" not in issues:
                issues.append("year")
            return None
        raise ValueError("year must be an integer calendar year")
    if isinstance(value, str):
        text = value.strip()
        if text.isdigit():
            integer = int(text)
            if _review_only(status):
                # Numeric text is retained as an integer for review evidence,
                # but its source-cell type remains a metadata issue.
                if "year" not in issues:
                    issues.append("year")
                return integer
            if 1000 <= integer <= 9999:
                raise ValueError("year must be an integer calendar year")
            raise ValueError("year must be a four-digit calendar year")
        if _review_only(status):
            if "year" not in issues:
                issues.append("year")
            return text
        raise ValueError("year must be an integer calendar year")
    raise ValueError("year must be an integer calendar year")


def _metadata_issues(record: dict[str, object]) -> list[str]:
    issues = record.get("_metadata_normalization_issues")
    return list(issues) if isinstance(issues, list) else []


def _numeric_points(value: object) -> float | None:
    """Parse Excel numeric cells; Decimal-like objects are rejected rather than coerced."""
    if value is None:
        return None
    if isinstance(value, bool):
        raise ValueError("points must be numeric or blank")
    if isinstance(value, (int, float)):
        parsed = float(value)
    elif isinstance(value, str):
        try:
            parsed = float(value.strip())
        except ValueError as error:
            raise ValueError("points must be numeric or blank") from error
    else:
        raise ValueError("points must be numeric or blank")
    if not isfinite(parsed):
        raise ValueError("points must be finite")
    return parsed


def _semicolon_list(value: object) -> list[str] | None:
    if value is None:
        return None
    if not isinstance(value, str):
        raise ValueError("semicolon-separated values must be strings or blank")
    return [part.strip() for part in value.split(";") if part.strip()]


def read_sheet_records(workbook_path: Path, sheet_name: str) -> list[dict[str, object]]:
    """Read one worksheet, validate its headers, and normalize blank cells."""
    workbook = load_workbook(workbook_path, read_only=True, data_only=False)
    try:
        if sheet_name not in workbook.sheetnames:
            raise ValueError(f"workbook is missing required sheet: {sheet_name}")
        sheet = workbook[sheet_name]
        rows = sheet.iter_rows(values_only=True)
        try:
            header_values = next(rows)
        except StopIteration as error:
            raise ValueError(f"worksheet {sheet_name!r} is empty") from error
        headers = [_header_name(value) for value in header_values]
        duplicate_headers = sorted(header for header, count in Counter(headers).items() if count > 1)
        if duplicate_headers:
            raise ValueError(f"duplicate header(s) in {sheet_name}: {', '.join(duplicate_headers)}")
        missing = sorted(REQUIRED_COLUMNS.get(sheet_name, set()) - set(headers))
        if missing:
            raise ValueError(f"missing required columns in {sheet_name}: {', '.join(missing)}")
        records: list[dict[str, object]] = []
        for values in rows:
            if all(value is None or (isinstance(value, str) and not value.strip()) for value in values):
                continue
            records.append({header: _normal_cell(value) for header, value in zip(headers, values)})
        return records
    finally:
        workbook.close()


def load_source_registry(workbook_path: Path) -> dict[str, dict[str, object]]:
    """Load the Source Registry keyed by its stable source IDs."""
    registry: dict[str, dict[str, object]] = {}
    for record in read_sheet_records(workbook_path, "Source Registry"):
        status = record.get("status")
        metadata_issues: list[str] = []
        record["year"] = _normalize_review_year(record.get("year"), status, metadata_issues)
        for field in ("source_file", "exam_version", "semester", "last_processed_at"):
            record[field] = _normalize_review_text(record.get(field), field, status, metadata_issues)
        record["_metadata_normalization_issues"] = metadata_issues
        source_id = _stable_id(record["source_id"], "source_id")
        if source_id in registry:
            raise ValueError(f"duplicate source_id: {source_id}")
        record["source_id"] = source_id
        record["source_duplicate_group"] = _stable_group_id(
            record["source_duplicate_group"], "source_duplicate_group"
        )
        registry[source_id] = record
    return registry


def load_questions(workbook_path: Path) -> list[dict[str, object]]:
    """Load question records without dropping review-only source material."""
    questions: list[dict[str, object]] = []
    question_ids: set[str] = set()
    for record in read_sheet_records(workbook_path, "Questions"):
        status = record.get("digitization_status")
        metadata_issues: list[str] = []
        record["year"] = _normalize_review_year(record.get("year"), status, metadata_issues)
        for field in ("exam_version", "source_file", "question_number"):
            record[field] = _normalize_review_text(record.get(field), field, status, metadata_issues)
        record["_metadata_normalization_issues"] = metadata_issues
        question_id = _stable_id(record["question_id"], "question_id")
        if question_id in question_ids:
            raise ValueError(f"duplicate question_id: {question_id}")
        question_ids.add(question_id)
        record["question_id"] = question_id
        record["source_id"] = _stable_id(record["source_id"], "source_id")
        if not _is_blank(record["source_duplicate_group"]):
            record["source_duplicate_group"] = _stable_group_id(
                record["source_duplicate_group"], "source_duplicate_group"
            )
        record["points"] = _numeric_points(record["points"])
        record["secondary_topics"] = _semicolon_list(record["secondary_topics"])
        record["explanation_evidence_ids"] = _semicolon_list(record["explanation_evidence_ids"])
        questions.append(record)
    return questions


def load_taxonomy(workbook_path: Path) -> dict[str, dict[str, object]]:
    """Load the optional course taxonomy without dropping source extensions.

    Older question-bank fixtures predate the taxonomy sheet, so absence is an
    empty taxonomy rather than a loader failure.  When present, the sheet is
    still schema-checked and keyed by its stable canonical topic.
    """
    workbook = load_workbook(workbook_path, read_only=True, data_only=False)
    try:
        if "Knowledge Taxonomy" not in workbook.sheetnames:
            return {}
    finally:
        workbook.close()
    taxonomy: dict[str, dict[str, object]] = {}
    for record in read_sheet_records(workbook_path, "Knowledge Taxonomy"):
        topic = _stable_id(record.get("canonical_topic"), "canonical_topic")
        if topic in taxonomy:
            raise ValueError(f"duplicate canonical_topic: {topic}")
        status = record.get("status")
        if status not in {"VERIFIED", "DRAFT-UNVERIFIED", "BLOCKED"}:
            raise ValueError(f"invalid taxonomy status for {topic}")
        scope = record.get("evidence_scope")
        if scope not in {"exam-set", "course-material", "analyst-inference"}:
            raise ValueError(f"invalid taxonomy evidence_scope for {topic}")
        record["canonical_topic"] = topic
        record["explanation_evidence_ids"] = _semicolon_list(record.get("explanation_evidence_ids"))
        taxonomy[topic] = record
    return taxonomy


def load_review_required(workbook_path: Path) -> list[dict[str, object]]:
    """Load source review rows when the workbook carries the optional sheet."""
    workbook = load_workbook(workbook_path, read_only=True, data_only=False)
    try:
        if "Review Required" not in workbook.sheetnames:
            return []
    finally:
        workbook.close()
    return read_sheet_records(workbook_path, "Review Required")


def _calendar_year(value: object) -> int | None:
    if isinstance(value, bool):
        return None
    if isinstance(value, int) and 1000 <= value <= 9999:
        return value
    if isinstance(value, float) and isfinite(value) and value.is_integer() and 1000 <= int(value) <= 9999:
        return int(value)
    if isinstance(value, str) and value.strip().isdigit() and 1000 <= int(value.strip()) <= 9999:
        return int(value.strip())
    return None


def generated_metadata_reviews(
    questions: list[dict[str, object]],
    registry: dict[str, dict[str, object]],
    existing_reviews: list[dict[str, object]] | None = None,
) -> list[list[object]]:
    """Create deterministic OPEN metadata reviews for malformed source rows.

    Review Required rows are question-linked by schema.  A source-level
    metadata defect is therefore projected onto each linked question and is
    emitted only when no existing OPEN metadata review already covers it.
    """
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
        source_year = _calendar_year(source.get("year"))
        for question in sorted(by_source.get(source_id, []), key=lambda row: str(row.get("question_id"))):
            fields: list[str] = list(_metadata_issues(source))
            fields.extend(field for field in _metadata_issues(question) if field not in fields)
            if source_year is None:
                if "year" not in fields:
                    fields.append("year")
            else:
                question_year = _calendar_year(question.get("year"))
                if (question_year is None or question_year != source_year) and "year" not in fields:
                    fields.append("year")
            for question_field, source_field in (
                ("exam_version", "exam_version"),
                ("source_file", "source_file"),
            ):
                if question.get(question_field) != source.get(source_field) and source_field not in fields:
                    fields.append(source_field)
            if "question_number" in _metadata_issues(question) and "question_number" not in fields:
                fields.append("question_number")
            if source.get("status") in {"DRAFT-UNVERIFIED", "BLOCKED"}:
                for field in ("source_file", "exam_version"):
                    if _is_blank(source.get(field)) and field not in fields:
                        fields.append(field)
            if not fields:
                continue
            key = (str(question.get("question_id")), source_id)
            if key in existing:
                continue
            evidence = f"Source metadata mismatch for {source_id}: {', '.join(sorted(set(fields)))}."
            generated.append([
                f"REV-AUTO-METADATA-{source_id}-{question.get('question_id')}",
                question.get("question_id"), source_id, "metadata", evidence, "OPEN", None,
            ])
    return generated


def canonical_sources(registry: dict[str, dict[str, object]]) -> set[str]:
    """Return formal-statistics source IDs: verified, explicitly canonical registry entries."""
    candidates_by_group: dict[str, list[str]] = {}
    for source_id, source in registry.items():
        if source.get("status") == "VERIFIED" and source.get("processed_state") == "CANONICAL":
            group = str(source["source_duplicate_group"])
            candidates_by_group.setdefault(group, []).append(source_id)
    return {
        candidates[0]
        for candidates in candidates_by_group.values()
        if len(candidates) == 1
    }


def eligibility_exclusion_reasons(
    questions: list[dict[str, object]],
    registry: dict[str, dict[str, object]],
    taxonomy: dict[str, dict[str, object]] | None = None,
) -> dict[str, tuple[str, ...]]:
    """Return ordered, question-level reasons that prevent formal-statistics eligibility."""
    canonical = canonical_sources(registry)
    results: dict[str, tuple[str, ...]] = {}
    for question in questions:
        question_id = _stable_id(question.get("question_id"), "question_id")
        reasons: list[str] = []
        for field_name in FORMAL_QUESTION_FIELDS:
            # Public pure-statistics callers may provide the historical
            # in-memory row shape without an evidence_scope key.  Workbook
            # rows always carry the declared scope and are checked strictly.
            if field_name in {"evidence_scope", "source_file"} and field_name not in question:
                continue
            reason = _formal_field_reason(field_name, question.get(field_name))
            if reason is not None:
                reasons.append(reason)
        if question.get("digitization_status") != "VERIFIED":
            reasons.append("question_not_verified")

        question_group = question.get("source_duplicate_group")
        if _is_blank(question_group):
            reasons.append("missing_source_duplicate_group")
        source_id = question.get("source_id")
        source = registry.get(str(source_id)) if source_id is not None else None
        if source is None:
            reasons.append("source_not_in_registry")
        else:
            if source.get("status") != "VERIFIED":
                reasons.append("source_not_verified")
            if not _is_blank(question_group) and question_group != source.get("source_duplicate_group"):
                reasons.append("source_duplicate_group_mismatch")
            if source_id not in canonical:
                reasons.append("source_not_canonical")
        if taxonomy is not None:
            topic = question.get("primary_topic")
            taxonomy_row = taxonomy.get(topic) if isinstance(topic, str) else None
            if taxonomy_row and taxonomy_row.get("status") == "BLOCKED":
                reasons.append("taxonomy_blocked")
        results[question_id] = tuple(reasons)
    return results


def eligible_questions(
    questions: list[dict[str, object]],
    registry: dict[str, dict[str, object]],
    taxonomy: dict[str, dict[str, object]] | None = None,
) -> list[dict[str, object]]:
    """Filter formal records while leaving all loaded rows available to review reporting."""
    reasons = eligibility_exclusion_reasons(questions, registry, taxonomy)
    return [
        question
        for question in questions
        if not reasons[_stable_id(question.get("question_id"), "question_id")]
    ]
