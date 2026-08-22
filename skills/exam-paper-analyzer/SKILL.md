---
name: exam-paper-analyzer
description: Analyze digitized university exam papers question by question, summarize each paper by topic, score, and difficulty, and identify evidence-based topic importance and year-to-year trends. Use after the papers are readable and digitized; do not use for scan transcription or solving questions.
---

# Exam Paper Analyzer

## Required result

Use the supplied digitized papers to produce three connected views:

1. A question-level table containing the year and paper, question number, source page or locator, printed score, primary knowledge point, optional secondary knowledge points, difficulty, and a short reason for the difficulty judgment.
2. A per-paper summary of question count and score by knowledge point, plus the difficulty distribution.
3. A cross-year summary ranking knowledge-point importance and describing how each knowledge point changes over time.

## Runtime and helper

Required runtime:

- Python 3.10 or newer.
- `openpyxl>=3.1`, installable with `python -m pip install -r requirements.txt`.

After the agent has reviewed every question, place the records in an `.xlsx` worksheet named `Questions` with these columns:

`year`, `paper`, `question_id`, `source_locator`, `score`, `primary_topic`, `secondary_topics`, `difficulty`, `difficulty_reason`.

Run:

```text
python scripts/summarize_exam_bank.py reviewed-questions.xlsx exam-analysis.xlsx
```

The helper copies the reviewed question rows and builds `Paper Summary`, `Topic Trends`, and `Topic Importance`. It performs only arithmetic aggregation and a transparent evidence ordering; the agent remains responsible for understanding the questions, assigning topics and difficulty, and explaining the observed yearly pattern.



## Analyze each question

- Process every independently answerable question or subquestion once.
- Copy the printed score. If a score is missing or only a parent-question total is given, record that fact instead of inventing a split.
- Assign one primary knowledge point. Add secondary knowledge points only when they are genuinely needed to solve the question.
- Judge difficulty as `基础`, `中等`, or `困难` from the concepts involved, reasoning steps, calculation burden, and degree of integration. Do not use score alone as the difficulty judgment.
- Keep every result traceable to its paper, question number, and source page or other stable locator. Mark unreadable or ambiguous source content `[待人工确认]` and exclude it from affected statistics.

## Summarize each paper

For each paper, report:

- question count and known score total for each primary knowledge point;
- each knowledge point's share of the paper's known score;
- counts of `基础`, `中等`, and `困难` questions;
- questions whose score, topic, or difficulty still needs confirmation.

Use the primary knowledge point for score totals so a multi-topic question is not counted twice. If some scores are unknown, label totals as based on known scores rather than presenting them as complete.

## Compare years

- Evaluate importance from the observed combination of appearance frequency, score weight, persistence across years, and the difficulty or integration of the questions. Explain the evidence instead of applying a hidden or fixed formula.
- For each knowledge point, show the supporting years, question counts, known scores, and difficulty mix.
- Describe the observed year-to-year pattern as rising, falling, stable, intermittent, newly appearing, or no longer appearing when the supplied papers support that description.
- Distinguish a year in which the topic scored zero from a year for which no usable paper was supplied. Describe observed patterns only; do not predict a future exam with certainty.

## Workflow and stopping point

Read the existing question table first when updating an archive, add only new or changed papers, then recompute the requested summaries from the complete table. Reuse the user's format when provided; otherwise use a simple question table, per-paper summary, and cross-year importance/trend table. Do not generate solutions, extra teaching materials, or additional deliverables unless requested. Stop after the three required views are complete and their totals and source locators agree.
