#!/usr/bin/env python3
"""Aggregate an agent-reviewed question table into per-paper and cross-year views."""

from __future__ import annotations

import argparse
from collections import defaultdict
from pathlib import Path
from typing import Any

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font


COLUMNS = (
    "year",
    "paper",
    "question_id",
    "source_locator",
    "score",
    "primary_topic",
    "secondary_topics",
    "difficulty",
    "difficulty_reason",
)
DIFFICULTIES = ("基础", "中等", "困难", "待确认")


def text(value: Any) -> str:
    return "" if value is None else str(value).strip()


def score(value: Any, row_number: int) -> float | None:
    if value is None or text(value) == "":
        return None
    try:
        number = float(value)
    except (TypeError, ValueError) as exc:
        raise ValueError(f"Row {row_number}: score must be numeric or blank") from exc
    if number < 0:
        raise ValueError(f"Row {row_number}: score must not be negative")
    return number


def year_key(value: str) -> tuple[int, int | str]:
    try:
        return (0, int(value))
    except ValueError:
        return (1, value)


def load_questions(path: Path, sheet_name: str) -> list[dict[str, Any]]:
    workbook = load_workbook(path, data_only=True)
    if sheet_name not in workbook.sheetnames:
        raise ValueError(f"Worksheet not found: {sheet_name}")
    sheet = workbook[sheet_name]
    headers = [text(cell.value) for cell in sheet[1]]
    missing = [name for name in COLUMNS if name not in headers]
    if missing:
        raise ValueError("Missing columns: " + ", ".join(missing))

    index = {name: headers.index(name) for name in COLUMNS}
    questions: list[dict[str, Any]] = []
    seen: set[tuple[str, str, str]] = set()
    for row_number, values in enumerate(sheet.iter_rows(min_row=2, values_only=True), start=2):
        if not any(value is not None and text(value) for value in values):
            continue
        item = {name: values[position] if position < len(values) else None for name, position in index.items()}
        for required in ("year", "paper", "question_id", "source_locator", "primary_topic"):
            item[required] = text(item[required])
            if not item[required]:
                raise ValueError(f"Row {row_number}: {required} is required")
        key = (item["year"], item["paper"], item["question_id"])
        if key in seen:
            raise ValueError(f"Row {row_number}: duplicate question key {key}")
        seen.add(key)

        item["score"] = score(item["score"], row_number)
        item["secondary_topics"] = text(item["secondary_topics"])
        item["difficulty_reason"] = text(item["difficulty_reason"])
        difficulty = text(item["difficulty"])
        if difficulty in ("", "[待人工确认]"):
            difficulty = "待确认"
        if difficulty not in DIFFICULTIES:
            raise ValueError(
                f"Row {row_number}: difficulty must be 基础, 中等, 困难, or 待确认"
            )
        item["difficulty"] = difficulty
        questions.append(item)

    if not questions:
        raise ValueError("No question rows found")
    return questions


def add_sheet(workbook: Workbook, title: str, headers: tuple[str, ...], rows: list[tuple[Any, ...]]) -> None:
    sheet = workbook.create_sheet(title)
    sheet.append(headers)
    for cell in sheet[1]:
        cell.font = Font(bold=True)
    for row in rows:
        sheet.append(row)
    sheet.freeze_panes = "A2"
    sheet.auto_filter.ref = sheet.dimensions


def build_output(questions: list[dict[str, Any]], output: Path) -> None:
    paper_topic: dict[tuple[str, str, str], dict[str, Any]] = defaultdict(
        lambda: {"count": 0, "score": 0.0, "difficulty": defaultdict(int), "ids": []}
    )
    paper_known_score: dict[tuple[str, str], float] = defaultdict(float)
    topic_year: dict[tuple[str, str], dict[str, Any]] = defaultdict(
        lambda: {
            "count": 0,
            "score": 0.0,
            "difficulty": defaultdict(int),
            "papers": set(),
            "ids": [],
        }
    )
    topic_total: dict[str, dict[str, Any]] = defaultdict(
        lambda: {
            "count": 0,
            "score": 0.0,
            "difficulty": defaultdict(int),
            "papers": set(),
            "years": set(),
            "ids": [],
        }
    )

    for item in questions:
        year = item["year"]
        paper = item["paper"]
        topic = item["primary_topic"]
        difficulty = item["difficulty"]
        evidence_id = f"{year}/{paper}/{item['question_id']}"

        paper_record = paper_topic[(year, paper, topic)]
        paper_record["count"] += 1
        paper_record["difficulty"][difficulty] += 1
        paper_record["ids"].append(evidence_id)

        year_record = topic_year[(topic, year)]
        year_record["count"] += 1
        year_record["difficulty"][difficulty] += 1
        year_record["papers"].add(paper)
        year_record["ids"].append(evidence_id)

        total_record = topic_total[topic]
        total_record["count"] += 1
        total_record["difficulty"][difficulty] += 1
        total_record["papers"].add((year, paper))
        total_record["years"].add(year)
        total_record["ids"].append(evidence_id)

        if item["score"] is not None:
            value = item["score"]
            paper_known_score[(year, paper)] += value
            paper_record["score"] += value
            year_record["score"] += value
            total_record["score"] += value

    paper_rows: list[tuple[Any, ...]] = []
    for year, paper, topic in sorted(paper_topic, key=lambda key: (year_key(key[0]), key[1], key[2])):
        record = paper_topic[(year, paper, topic)]
        denominator = paper_known_score[(year, paper)]
        share = record["score"] / denominator if denominator else None
        paper_rows.append(
            (
                year,
                paper,
                topic,
                record["count"],
                record["score"],
                share,
                record["difficulty"]["基础"],
                record["difficulty"]["中等"],
                record["difficulty"]["困难"],
                record["difficulty"]["待确认"],
                ", ".join(record["ids"]),
            )
        )

    trend_rows: list[tuple[Any, ...]] = []
    for topic, year in sorted(topic_year, key=lambda key: (key[0], year_key(key[1]))):
        record = topic_year[(topic, year)]
        trend_rows.append(
            (
                topic,
                year,
                record["count"],
                record["score"],
                len(record["papers"]),
                record["difficulty"]["基础"],
                record["difficulty"]["中等"],
                record["difficulty"]["困难"],
                record["difficulty"]["待确认"],
                ", ".join(record["ids"]),
            )
        )

    ordered_topics = sorted(
        topic_total,
        key=lambda topic: (
            -len(topic_total[topic]["years"]),
            -topic_total[topic]["score"],
            -topic_total[topic]["count"],
            -topic_total[topic]["difficulty"]["困难"],
            topic,
        ),
    )
    importance_rows: list[tuple[Any, ...]] = []
    for rank, topic in enumerate(ordered_topics, start=1):
        record = topic_total[topic]
        importance_rows.append(
            (
                rank,
                topic,
                record["count"],
                record["score"],
                len(record["papers"]),
                len(record["years"]),
                ", ".join(sorted(record["years"], key=year_key)),
                record["difficulty"]["基础"],
                record["difficulty"]["中等"],
                record["difficulty"]["困难"],
                record["difficulty"]["待确认"],
                "按覆盖年份、已知分值、题量、困难题数量依次排序",
                ", ".join(record["ids"]),
            )
        )

    workbook = Workbook()
    workbook.remove(workbook.active)
    add_sheet(
        workbook,
        "Questions",
        COLUMNS,
        [tuple(item[name] for name in COLUMNS) for item in questions],
    )
    add_sheet(
        workbook,
        "Paper Summary",
        (
            "year",
            "paper",
            "primary_topic",
            "question_count",
            "known_score",
            "known_score_share",
            "基础",
            "中等",
            "困难",
            "待确认",
            "evidence_questions",
        ),
        paper_rows,
    )
    add_sheet(
        workbook,
        "Topic Trends",
        (
            "primary_topic",
            "year",
            "question_count",
            "known_score",
            "paper_count",
            "基础",
            "中等",
            "困难",
            "待确认",
            "evidence_questions",
        ),
        trend_rows,
    )
    add_sheet(
        workbook,
        "Topic Importance",
        (
            "importance_rank",
            "primary_topic",
            "question_count",
            "known_score",
            "paper_count",
            "year_count",
            "years",
            "基础",
            "中等",
            "困难",
            "待确认",
            "ranking_basis",
            "evidence_questions",
        ),
        importance_rows,
    )

    output.parent.mkdir(parents=True, exist_ok=True)
    workbook.save(output)


def main() -> int:
    parser = argparse.ArgumentParser(
        description="Build per-paper summaries and cross-year topic evidence from a reviewed question table."
    )
    parser.add_argument("input", type=Path, help="Input .xlsx containing a Questions worksheet")
    parser.add_argument("output", type=Path, help="Output .xlsx")
    parser.add_argument("--sheet", default="Questions", help="Input worksheet name")
    args = parser.parse_args()

    try:
        questions = load_questions(args.input, args.sheet)
        build_output(questions, args.output)
    except (OSError, ValueError) as exc:
        parser.error(str(exc))
    print(f"Wrote {args.output} from {len(questions)} question rows")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())

