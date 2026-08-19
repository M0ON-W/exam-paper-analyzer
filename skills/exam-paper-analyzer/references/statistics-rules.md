# Statistics and priority rules

Compute every statistic from the Master Question Bank after applying source eligibility: include `VERIFIED` data in formal results; separate `DRAFT-UNVERIFIED`; exclude `BLOCKED`. Within each same-paper `source_duplicate_group`, count only the selected canonical occurrence.

## Per-topic measures

Report at least:

- number of question records;
- number of covered years / total eligible years and coverage rate;
- cumulative points, average points per appearance, and highest single-question points;
- most recent year and consecutive-year pattern;
- observed question types and parent/subquestion distribution;
- number of linked cross-year repeated patterns.

Use one unique `question_id` for each total-question count. A question with secondary topics is counted once in total counts; topic-association views may state explicitly whether they use primary-only or all-topic tagging.

## Year × Topic matrix

Use eligible years as columns and canonical topics as rows. Prefer the topic's points in that year in each cell; use `—` for no appearance. State whether a multi-topic question contributes its points to primary topic only or is shown separately to prevent double-counting in aggregate score totals.

## Year-by-year topic trends

Apply this contract exactly. A canonical eligible paper is the selected non-duplicate paper with `VERIFIED` source status.

| Rule | Contract |
|---|---|
| `eligible-zero` | A `VERIFIED` calendar year with at least one canonical eligible paper but no eligible appearance of a topic records numeric `0`. |
| `no-eligible-paper` | A calendar year without a canonical eligible paper is `unavailable` (`N/A`), not numeric zero; exclude it from denominators and slope samples. |
| `yearly-shares` | For each eligible year, `question_share` = topic eligible questions / all eligible questions and `point_share` = topic eligible points / all eligible points; `trend_metric` = `0.40 × question_share + 0.60 × point_share`. |
| `forms-and-evidence` | For each eligible year retain `form_distribution`, `form_transition` against the preceding eligible calendar year, `question_ids`, and `evidence_ids`. |
| `ols-calendar-years` | OLS regresses `trend_metric` on actual integer calendar years, never ordinal observation positions. |
| `trend-labels` | If observed eligible years are below `minimum_observed_years`, label `样本不足`; otherwise label `间歇` when both numeric zero and nonzero appearances occur, `上升` when slope ≥ `slope_threshold`, `下降` when slope ≤ `-slope_threshold`, and `稳定` otherwise. |
| `no-prediction` | Labels are descriptive of supplied evidence only; never predict a future exam appearance. |

## Repeated patterns

`source_duplicate_group` means the same uploaded paper and must not increase counts. `repeated_pattern_id` links distinct years or distinct papers with identical/highly similar questions or a fixed examinable pattern; preserve every occurrence as evidence.

## Review priority

Calculate the configured 35/40/25 score with the detailed formulas in `importance-scoring.md`. Assign `核心必掌握`, `高优先级`, `中优先级`, or `低频补漏` by preserving the frequency, points, and forms components alongside the evidence, score status, confidence, and `question_id` values. Never reduce this to an opaque score or say a future exam is certain to test a topic.

If the eligible question set is empty, the package and topics are `BLOCKED`
unless an independently recorded OPEN review condition explicitly names a
topic; that topic is then `REVIEW_REQUIRED`. A blocked question's exclusion
reason alone is not an unresolved review row. Duplicate-group identity reviews
and metadata reviews are field-specific: neither may waive the other's
mismatch.
