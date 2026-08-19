---
name: exam-paper-analyzer
description: Organize and analyze multi-year university final exam papers into a traceable question bank, course-specific knowledge taxonomy, topic statistics, repeated-pattern register, and topic-based practice index. Use for building or incrementally updating a course exam archive; analyzing high-frequency topics, score and question-type trends, or cross-year repetitions; and sorting original questions by knowledge point. Do not use for OCR/digitizing scanned papers, solving a single problem, general course tutoring, or generating answers by default.
---

# Exam Paper Analyzer

## Core contract

Build conclusions from a structured Master Question Bank, not model memory. Every factual claim about frequency, trends, repetitions, scores, or priority must be traceable to `question_id` and its original source. Default evidence is only the user-provided exam set; never present general course importance as school-specific exam evidence.

Do not OCR or silently reconstruct unreliable scans. If a source lacks a trustworthy text layer or formula/question readability, recommend `scan-exam-digitizer` first. Preserve original wording and do not provide answers or solutions unless explicitly requested.

## Choose the workflow

| Request | Load first |
|---|---|
| First course archive / new workbook | `question-bank-schema.md`, `taxonomy-rules.md`, `workbook-schema.md`, `evidence-and-explanations.md`, `qa-checklist.md` |
| Add or revise an exam year | `question-bank-schema.md`, `taxonomy-rules.md`, `qa-checklist.md` |
| Recompute frequency, trends, scores, or priorities | `statistics-rules.md`, `importance-scoring.md`, `evidence-and-explanations.md`, `qa-checklist.md` |
| Create or refresh practice index | Read existing Questions and Knowledge Taxonomy; load `workbook-schema.md` only as needed |

Read only the references needed for the current task. If an existing workbook is available, treat it as the system of record and inspect Source Registry before opening historical source files.

## Input quality gate

Use these source states exactly:

- `VERIFIED`: may support formal statistics.
- `DRAFT-UNVERIFIED`: may be recorded only as `provisional / 待确认`; keep it visibly separate from verified conclusions.
- `BLOCKED`: retain in Review Required if useful, but exclude from formal statistics.

When no `Questions` record is usable for formal statistics, the source-derived
state is `BLOCKED`; an explicit `OPEN` Review Required row may override only
its referenced topic to `REVIEW_REQUIRED`. Duplicate-group identity reviews
and metadata reviews are field-specific and must not mutually exempt source
corruption. A no-question taxonomy-only package is valid only when all
retained taxonomy topics are `BLOCKED`.

Year metadata is formally usable only as a finite, scalar, four-digit
nonnegative calendar year (`1000`–`9999`). Boolean, container, and non-finite
values remain malformed input. On `DRAFT-UNVERIFIED` or `BLOCKED` records,
other scalar year values are retained as review evidence and automatically
projected to a grounded `OPEN` metadata review; they must not wait for a
validator-only failure.

Formal eligibility also requires a nonblank `source_file` locator. A blank
locator is excluded from computed statistics even when the other metadata and
status fields look verified. Numeric `source_duplicate_group` values are
accepted as finite scalar IDs and normalized to their string form by both the
raw workbook loader and the validator; booleans, non-finite values, containers,
and blank IDs are rejected. `DRAFT-UNVERIFIED` and `BLOCKED` sources with bad
year, version, or file metadata automatically produce a grounded `OPEN`
metadata review for each linked question, so the normal compute/build path
cannot succeed while leaving a validator-only failure. Duplicate-group
identity mismatches remain the separate domain of duplicate reviews.

Never guess unreadable question text, points, metadata, or classification. Mark the specific uncertainty for review.

## Main workflow

1. Inventory sources: course, year, semester, exam version, status, pages, total points, and probable duplicate uploads.
2. Load the existing Question Bank and Source Registry when present. Detect same-paper duplicates before extraction; one `source_duplicate_group` contributes only once to formal totals.
3. Establish or reuse a course-specific taxonomy. Prefer syllabus, textbook contents, and course materials, then actual exam patterns. Normalize aliases to one `canonical_topic`.
4. Create one record per independently answerable subquestion. Retain parent linkage, verbatim question text, points, source file/page/anchor, and status. Assign one `primary_topic` plus optional `secondary_topics`; multiple labels never create multiple question records.
5. Preserve genuine cross-year similarities as separate questions and connect them with `repeated_pattern_id`. Do not delete them as duplicates.
6. Recompute all statistics directly from eligible Questions. Use the 35/40/25 frequency/points/forms components and record component inputs, score status, confidence, explanation, and question-level traceability. Then generate/update the workbook and Markdown analysis report.
7. Run every applicable QA check before publishing. Downgrade the final state to `REVIEW_REQUIRED` or `BLOCKED` whenever unresolved evidence affects conclusions. Preserve the Questions `difficulty` extension in Practice Index and sort deterministically by `基础`, `中等`, `综合`, then canonical topic and question ID; validate the derived rows against that same ordering and source locators.

## Incremental update rule

For a newly added paper, first read the existing workbook and Source Registry. Process only new or changed sources, reuse stable taxonomy names, and open an old source only to resolve an evidence, duplicate, or taxonomy conflict. Then recompute derived sheets and the report from the structured bank. Never substitute chat history for the database or reread all historic PDFs by default.

## Required deliverables

When the environment supports spreadsheets, first run `scripts/check_dependencies.py --output <report-path>`. If it returns `BLOCKED`, do not claim spreadsheet delivery; state the exact install hint. Otherwise maintain `exam-question-bank.xlsx` using the required twelve-sheet schema in `workbook-schema.md`; otherwise create equivalent structured tables and state the limitation. Also maintain `exam-analysis-report.md` containing included sources, data completeness, traceable frequency and score findings, module/year trends, repeated patterns, topic-based practice index, review priorities with evidence, and unresolved items.

Finish each formal run with this audit summary:

```text
处理试卷：
新增试卷：
新增题目：
题库总题目：
知识点数量：
存在待确认分类：
重复上传：
跨年份重复题：
统计已重新计算：是/否
分类一致性检查：通过/需复核
最终状态：VERIFIED / REVIEW_REQUIRED / BLOCKED
```

Every Markdown report must include each topic's definition, key points, core
methods, difficult points, common error modes, and prerequisites. Its review
section must list unresolved review evidence and question/source locators. A
`RESOLVED` review is valid only when its issue-specific resolution is
independently grounded in the current source/question state and the underlying
mismatch is gone; an arbitrary resolution string never hides an open mismatch.
Auto-generated metadata review IDs use the `REV-AUTO-METADATA-...` prefix and
remain visible in the workbook and report.

## Non-negotiable checks

Before making high-frequency, key-topic, continuity, typical-question, high-score, or repeated-pattern claims:

- Recalculate the metric from Questions; do not reuse a chat summary.
- Show the relevant counts and identify supporting `question_id` values on request.
- Count each question once for total-question statistics, even with secondary topics.
- Keep duplicate uploads distinct from cross-year repeated questions.
- Do not predict that a topic or original problem "will definitely appear" next year.
- Distinguish an eligible year with zero appearance from a year with no eligible paper; report observed trends, never future predictions.

Use `qa-checklist.md` for the complete release gate and final-status criteria.
