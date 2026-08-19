# Workbook schema

Prefer `exam-question-bank.xlsx` when spreadsheet support is available. Use these sheets and preserve stable column names after the first release.

| Sheet | Purpose |
|---|---|
| `Questions` | Master Question Bank: all schema fields, one independently answerable record per row. |
| `Knowledge Taxonomy` | Level 1–3 hierarchy, canonical topic, aliases, status, and notes. |
| `Topic Statistics` | Recomputed frequency, year coverage, points, patterns, types, and evidence-based priority. |
| `Year × Topic` | Year/topic matrix, preferably point values by year and coverage rate. |
| `Practice Index` | Original-question locator organized by difficulty tier `基础 → 中等 → 综合`, then canonical topic and stable question ID; no answers by default. |
| `Repeated Patterns` | `repeated_pattern_id`, similarity basis, linked question IDs, and review state. |
| `Review Required` | Unreadable text, points, metadata, classification, taxonomy, and duplicate conflicts with evidence. |
| `Source Registry` | `source_file`, year, semester, version, status, processed state, duplicate group, question count, total points, and last processed time. |
| `Topic Explanations` | Topic definition, tested capability, prerequisites, core methods, key/difficult points, common error modes, evidence scope/IDs, score status, and confidence. |
| `Topic Evidence` | Claim-level evidence ID, evidence scope, supporting `question_id` values/source IDs, calculation reference, status, and notes. |
| `Question Type Trends` | Topic/year eligibility state, question share, point share, form distribution/transition, OLS slope, label, threshold, observed years, and evidence IDs. |
| `Analysis Config` | Versioned effective scoring and trend configuration, including 35/40/25 weights, thresholds, confidence minimums, and formula reference. |

## Required columns by sheet

Use the following stable minimum columns; append course-specific fields rather than renaming these fields.

| Sheet | Required columns |
|---|---|
| `Questions` | `question_id`, source metadata, question text/points, taxonomy fields, `core_method`, `tested_capability`, `prerequisites`, teaching notes, source locator/status, `evidence_scope`, `explanation_evidence_ids`, score component/status/confidence fields. |
| `Knowledge Taxonomy` | `topic_level_1`, `topic_level_2`, `topic_level_3`, `canonical_topic`, `aliases`, `status`, `rationale`, `notes`. |
| `Topic Statistics` | `canonical_topic`, counts/coverage, raw and normalized 35/40/25 component inputs (`density`, `density_norm`, `point_share`, `point_share_norm`, `average_points`, `average_points_norm`, `maximum_points`, `maximum_points_norm`, `form_complexity`, `type_diversity`, `type_diversity_norm`, `advanced_form_share`), type/pattern measures, `frequency_component`, `points_component`, `forms_component`, `importance_score`, `priority_tier`, `score_status`, `confidence`, `evidence_ids`. Inputs retain full finite float precision; components and total use Python `round(value, 2)` from the stored inputs and effective configuration. |
| `Year × Topic` | `canonical_topic`, eligible-year columns, `coverage_rate`, `aggregation_rule`, `evidence_ids`. |
| `Practice Index` | `canonical_topic`, `difficulty`, `year`, `exam_version`, `question_id`, `original_number`, `points`, `source_file`, `source_page`, `source_anchor`. |
| `Repeated Patterns` | `repeated_pattern_id`, `similarity_basis`, `question_ids`, `review_state`, `notes`. |
| `Review Required` | `review_id`, `question_id`, `source_id`, `issue_type`, `evidence`, `status`, `resolution`. |
| `Source Registry` | `source_id`, `source_file`, `year`, `semester`, `exam_version`, `status`, `processed_state`, `source_duplicate_group`, `question_count`, `total_points`, `last_processed_at`. |
| `Topic Explanations` | `canonical_topic`, `topic_definition`, `tested_capability`, `prerequisites`, `core_methods`, `key_points`, `difficult_points`, `common_error_modes`, `evidence_scope`, `explanation_evidence_ids`, `score_status`, `confidence`. |
| `Topic Evidence` | `evidence_id`, `canonical_topic`, `claim_type`, `claim_text`, `evidence_scope`, `question_ids`, `source_ids`, `calculation_reference`, `status`, `notes`. |
| `Question Type Trends` | `canonical_topic`, `year`, `eligibility_state`, `question_share`, `point_share`, `form_distribution`, `form_transition`, `ols_slope`, `trend_label`, `slope_threshold`, `observed_year_count`, `evidence_ids`. |
| `Analysis Config` | `config_id`, `effective_config_json`, `score_weights`, `frequency_weights`, `point_weights`, `form_weights`, `tier_thresholds`, `question_type_weights`, `advanced_form_minimum`, `low_confidence_minimums`, `trend_settings`, `formula_reference`, `effective_at`. |

## Review and boundary-state precedence

When no `Questions` row is usable for formal statistics (for example, every
row has `digitization_status = BLOCKED`), the source-derived state is
`BLOCKED`. Eligibility-exclusion diagnostics do not by themselves upgrade it
to `REVIEW_REQUIRED`. An explicitly recorded `OPEN` row in `Review Required`
is a deliberate override for its referenced topic; that topic is
`REVIEW_REQUIRED` while unaffected topics remain `BLOCKED`.

`source_duplicate_group` is an identity field, not a generic locator. An OPEN
`duplicate`/`duplicate_upload` review may cover only a question/source
`source_duplicate_group` mismatch. An OPEN metadata review covers year,
exam-version, or source-file mismatches. These review types do not mutually
exempt one another, and unrelated mismatches remain validation failures.

Formal eligibility requires a nonblank `source_file` locator in addition to a
verified status. Raw numeric `source_duplicate_group` IDs are normalized to
finite scalar strings by both workbook loading and validation; malformed,
blank, boolean, non-finite, or container values are rejected consistently.
Malformed year, exam-version, or source-file metadata on a linked
`DRAFT-UNVERIFIED` or `BLOCKED` source generates a deterministic
`REV-AUTO-METADATA-...` `OPEN` row in `Review Required`. Existing OPEN review
coverage is retained without creating a duplicate auto row, but it does not
exempt unrelated metadata mismatches; duplicate-group identity mismatches use
the separate duplicate-review issue type.
Year values used for formal or trend calculations must be finite scalar
four-digit nonnegative calendar years (`1000`–`9999`); other scalar review-only
values remain visible in the grounded metadata review.

For a boundary workbook with no `Questions` rows, a taxonomy containing only
`BLOCKED` topics is retained as a `BLOCKED` taxonomy-only package. A taxonomy
topic with no supporting question is otherwise unsupported and must fail
closed.

Practice Index ordering contract: difficulty tier comes first (`基础 → 中等 → 综合`), followed by canonical topic and stable question ID. Practice Index entries must include year, exam version, original number, points, difficulty, source file, and page/source anchor. The Questions `difficulty` extension is copied into the index (blank values become `待定`), and rows are stably ordered first by difficulty tier, then by canonical topic and question ID. The validator recomputes this derived ordering and values from Questions. When an existing workbook is present, update it instead of rebuilding historic extraction from PDFs.

Topic report output must expose definition, key points, core methods, difficult
points, common error modes, and prerequisites. Unresolved review rows must
retain their status, issue type, evidence text, question/source IDs, and source
page/anchor locator. `RESOLVED` rows require a deterministic,
issue-specific resolution that matches the current source/question facts and
must fail closed when the mismatch remains.
