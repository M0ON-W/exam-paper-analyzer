# QA release checklist

Run the checks that apply to the operation before releasing formal findings.

## Check 1 — Input completeness

Verify processed source count, year, semester, version, total question count, total points, duplicate status, and unconfirmed sources.

Accept only finite scalar four-digit nonnegative years (`1000`–`9999`) for
formal/trend calculations. For `DRAFT-UNVERIFIED` or `BLOCKED` rows, retain
other scalar year values as evidence and verify that compute/build emits a
grounded `OPEN` metadata review; booleans, containers, and non-finite values
must remain rejected.

For every formally eligible question/source pair, verify a nonblank
`source_file` locator. Normalize finite numeric `source_duplicate_group` IDs
the same way in the raw loader and validator, and reject blank, boolean,
non-finite, or container values.

## Check 2 — Question bank completeness

Check for omitted questions/subquestions, numbering errors, incorrect points, and missing `source_file`, `source_page`, or `source_anchor`.

## Check 3 — Classification consistency

Check accidental synonym splitting, consistent taxonomy reuse, reasonable primary topics, missing secondary topics for integrated questions, and unresolved taxonomy conflicts. Put uncertain cases in Review Required.

## Check 4 — Recalculation

Recalculate question counts, covered years, coverage rates, points, ranking, matrix, and priority evidence from Questions. Do not reuse a previous prose summary.

## Check 5 — Claim-to-evidence audit

For every claim such as high-frequency, key, consecutive, typical, high-score, or repeated pattern, locate supporting `question_id` values. Delete unsupported claims or label them as inference.

Confirm that the Markdown report also exposes definition, key points, core
methods, difficult points, common error modes, and prerequisites for each
topic. For every unresolved review, retain status, issue type, evidence, and
question/source page or anchor locators.

## Check 6 — Score, explanation, and trend audit

Verify the effective `Analysis Config` has 35/40/25 outer weights, normalized component weights, tiers, and thresholds; recompute score components only from eligible canonical records. Confirm every priority has score status, confidence, explanation evidence IDs, and question-level traceability. For each trend, distinguish `zero-appearance` from `no eligible paper`, verify question/point shares and form transitions, retain the OLS inputs/slope/label, and remove any future prediction.

## Check 7 — Incremental update and package agreement

When adding a paper, inspect the existing workbook and `Source Registry` before opening historical sources. Diff stable source IDs and source fingerprints, process only new or changed sources, and document any historical source reopened for a concrete evidence, duplicate, or taxonomy conflict. Preserve unchanged source, question, taxonomy, evidence, and locator values/IDs; add only the verified canonical rows for the new paper.

After source updates, replace all derived sheets and recompute them from the complete structured bank. Confirm that canonical question/source totals rise only by the new eligible records, duplicate uploads contribute zero, secondary-topic links contribute zero formal questions and points, and every new question has a resolvable evidence ID plus page/anchor locator. Check that eligible-zero and no-eligible-paper rows remain distinct, and that new question forms, sample confidence/status, OLS inputs/slopes/labels, and form transitions are recalculated deterministically.

Recompute every persisted score component from the effective configuration and stored inputs; verify taxonomy explanations, score confidence, Topic Statistics → Year × Topic/Question Type Trends → Topic Evidence → original question locator traceability, and report/workbook agreement. Run the complete compute → build → validate workflow twice and compare canonical values/hashes, sheet row sets, analysis JSON, report text, and validation results before release.

Verify Practice Index preserves the Questions `difficulty` extension and is
stably ordered `基础 → 中等 → 综合`, then canonical topic/question key; the
validator must reject any derived value or ordering drift. For `RESOLVED`
reviews, independently recompute the source-state mismatch and require an
issue-specific resolution grounded in current facts; an arbitrary resolution
must fail closed. For malformed year or blocked metadata, confirm the normal
compute/build path emits a grounded `OPEN` metadata review rather than
deferring the failure to validator-only checks.

## Final state

- `VERIFIED`: formal sources/records are structured, classified, checked, and no known uncertainty changes formal conclusions.
- `REVIEW_REQUIRED`: useful analysis exists but material source, metadata, classification, or taxonomy uncertainty remains. Clearly identify affected records.
- `BLOCKED`: reliable input/evidence is insufficient for formal statistics.

`BLOCKED` data must never be promoted into formal frequency or priority findings. `DRAFT-UNVERIFIED` evidence must remain provisional and separate from verified results.

When all question records are blocked or otherwise unusable, verify that
compute, derived workbook/report output, and the independent validator all
remain `BLOCKED`. Confirm that an explicit OPEN review upgrades only its
referenced topic to `REVIEW_REQUIRED`. For source identity checks, test that a
duplicate review covers only `source_duplicate_group` mismatch and a metadata
review covers only year/version/file mismatch; unrelated corruption must still
fail closed. A no-question taxonomy-only package is accepted only when every
retained taxonomy topic is `BLOCKED`; unsupported orphan taxonomy remains a
failure.
