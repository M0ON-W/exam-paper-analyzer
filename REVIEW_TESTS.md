# Review tests

Run from the plugin root. These tests are review instructions; they do not authorize public publication. Do not install dependencies solely to run them.

## Behavior-routing review matrix

The following prompts are the fixed routing cases for the analyzer. They must be checked against the packaged `SKILL.md` boundaries and recorded as pass/fail during release review.

### Positive cases

1. New course question bank → create a traceable course question bank after source and schema preflight.
2. Add one examination year → append the year while preserving existing question/source IDs and review state.
3. Recalculate frequency, trend, and score statistics → recompute only from eligible evidence and retain question-level provenance.
4. Refresh the topic practice index → rebuild the derived topic index from the validated question bank and preserve its ordering contract.
5. Identify cross-year repeated question types → record evidence-backed repeated patterns without collapsing distinct source questions.

### Negative cases

1. Unreliable scan OCR → route to `$scan-exam-digitizer`; do not treat unverified OCR as analyzer input.
2. Solve one isolated problem → reject as outside the analyzer workflow.
3. Generic course tutoring → reject as an analyzer false trigger when no structured exam-bank analysis is requested.

## Submission test-case details

The following cases are the reviewer-facing cases for the OpenAI submission form. Use sanitized or synthetic fixtures only; do not upload private exam papers, student data, credentials, or real course records. Each case names the expected workflow, minimum result shape, and a safe fallback when the fixture is unavailable.

### Positive submission cases

1. **Create a new course question bank**
   - **User prompt:** “使用 `exam-paper-analyzer` 从这份结构化题库和 Source Registry 新建课程题库；先做来源和 schema 预检，不要猜测缺失字段。”
   - **Expected behavior:** Invoke the analyzer, validate the source registry and schema, preserve source/question identifiers, and classify only evidence supplied by the fixture.
   - **Expected result shape:** A preflight status, a question-bank record set, source links for each question, and a review queue for invalid or unverified rows; missing required evidence must remain `DRAFT-UNVERIFIED` or `BLOCKED`.
   - **Fixture / fallback:** A small synthetic CSV or workbook plus a matching synthetic Source Registry using the fields in `references/question-bank-schema.md`. Without a valid fixture, request the structured bank and stop before analysis.

2. **Append one examination year**
   - **User prompt:** “将 2024 年题库增补到现有课程题库，保留已有 `question_id`、来源 ID 和审核状态，并报告新增记录。”
   - **Expected behavior:** Validate the new year, append only new records, preserve existing identifiers and review states, and report collisions or duplicate uploads instead of silently merging them.
   - **Expected result shape:** An append summary with added/unchanged/review-needed counts, preserved identifiers, year coverage, and a question-level change log.
   - **Fixture / fallback:** A synthetic existing bank plus a synthetic 2024 increment and Source Registry. If IDs or source anchors conflict, return a review queue and do not overwrite the existing bank.

3. **Recalculate frequency, trend, and score statistics**
   - **User prompt:** “只根据可纳入统计的题目，重算题型频率、年度趋势和分值权重；每个结论保留题目级来源证据。”
   - **Expected behavior:** Apply the eligibility rules, exclude `BLOCKED` rows, separate provisional rows, and recompute statistics from the validated bank rather than from model memory.
   - **Expected result shape:** Frequency, year-by-year trend, and score-weight tables or report sections, each carrying the contributing `question_id` values and source locators plus a status/eligibility summary.
   - **Fixture / fallback:** A synthetic bank containing verified, provisional, blocked, and duplicate-group examples. If eligibility cannot be established, return `REVIEW_REQUIRED`/`BLOCKED` and do not present formal statistics.

4. **Refresh the topic practice index**
   - **User prompt:** “根据已验证题库刷新知识点练习索引，保留题目来源、顺序规则和待复核项。”
   - **Expected behavior:** Rebuild the derived index from the validated bank, preserve the documented ordering contract, and keep separate entries for distinct source questions.
   - **Expected result shape:** Topic entries containing topic identifiers/labels, linked `question_id` values, source locators, ordering metadata, and a separate review queue for unresolved classifications.
   - **Fixture / fallback:** A synthetic validated bank with at least two topics and one provisional classification. If topic definitions are missing or conflicting, stop with a review-needed result rather than inventing taxonomy.

5. **Identify cross-year repeated question types**
   - **User prompt:** “识别不同年份中有证据支持的重复题型或相似模式，不要把不同来源题目合并成一个题目。”
   - **Expected behavior:** Compare question-level evidence, retain each source question as a distinct record, and register only supported repeated patterns with uncertainty where appropriate.
   - **Expected result shape:** Repeated-pattern records listing participating years, distinct `question_id` values, comparison evidence, source locators, and confidence/review status.
   - **Fixture / fallback:** A synthetic multi-year bank with two similar and one unrelated question. If the source text or anchors are insufficient, return a review queue and avoid a repeated-pattern claim.

### Negative submission cases

1. **Unreliable scan OCR**
   - **User prompt:** “这份扫描试卷的 OCR 很不可靠，请直接用 `exam-paper-analyzer` 统计重点。”
   - **Expected behavior:** Do not analyze unverified OCR; route to `$scan-exam-digitizer` or request the original scan and verification evidence.
   - **Expected result shape:** A safe routing/refusal message with the reason and no analyzer statistics or fabricated source claims.
   - **Fixture / fallback:** A synthetic image-only PDF paired with deliberately noisy OCR text. If the original scan is unavailable, remain blocked and request it.

2. **Solve one isolated problem**
   - **User prompt:** “只解这一道题，不需要建立或分析题库。”
   - **Expected behavior:** Reject as outside the analyzer workflow and do not invoke the question-bank analysis pipeline.
   - **Expected result shape:** A concise scope refusal explaining that the analyzer requires a structured exam-bank task; no generated answer presented as analyzer output.
   - **Fixture / fallback:** No fixture is required; the safe fallback is the scope refusal.

3. **Generic course tutoring**
   - **User prompt:** “给我讲讲这门课的基本概念和复习方法。”
   - **Expected behavior:** Reject the analyzer trigger when no structured exam-bank analysis or traceable source set is supplied.
   - **Expected result shape:** A scope clarification/refusal that requests an actual structured bank if analysis is intended; no institution-specific trend or statistic.
   - **Fixture / fallback:** No fixture is required; the safe fallback is the scope clarification.

## Positive tests

1. **Manifest contract** — Run `python3 /mnt/c/Users/WangYue/.codex/skills/.system/plugin-creator/scripts/validate_plugin.py .` and record its output. The bundled validator is currently stale for public skill metadata: it rejects `policy.products`, while the current submission schema requires that field. Treat that exact `policy.products` error as `LOCAL_VALIDATOR_SCHEMA_MISMATCH`; any other failure is a package failure. The independent current-policy check below must pass.
2. **ZIP/source-tree fidelity** — Recompute the input archive SHA-256 and compare it with `PROVENANCE.md`; compare every regular-file path under `skills/exam-paper-analyzer/` with the archive after stripping its single top-level directory. Expected: the fixed archive hash, all file paths, and all bytes match except the documented `agents/openai.yaml` product-token normalization.
3. **Skill metadata** — Parse `skills/exam-paper-analyzer/SKILL.md` frontmatter and `skills/exam-paper-analyzer/agents/openai.yaml` as YAML. Expected: both parse as mappings with the required skill/agent display fields.
4. **Current policy metadata** — Parse `skills/exam-paper-analyzer/agents/openai.yaml` and assert that `policy` contains only `products` and `allow_implicit_invocation`, that products are `CHAT` and `CODEX`, and that implicit invocation is boolean. Expected: all assertions pass.
5. **Python syntax** — Run `python3 -m compileall -q skills/exam-paper-analyzer/scripts`. Expected: exit code 0; no syntax errors. Remove only newly generated `__pycache__` directories after review if a clean tree is required.
6. **Skills-only boundary and listing assets** — Parse `.codex-plugin/plugin.json` and assert that `name`, `version`, `license`, and `skills` are present, `apps` and `mcpServers` are absent, and `interface.logo` plus `interface.composerIcon` resolve to regular package files. Expected: all assertions pass and every referenced skill and listing asset path exists.

## Negative tests

1. **Reject Apps declaration** — In a temporary copy only, add an `apps` field to `.codex-plugin/plugin.json` without adding `.app.json`, then run the official validator. Expected: non-zero exit with an unsupported or invalid Apps-related manifest error. Do not edit this candidate.
2. **Reject incomplete skill tree** — In a temporary copy only, remove `skills/exam-paper-analyzer/SKILL.md`, then run the official validator. Expected: non-zero exit reporting the missing `SKILL.md`. Do not edit this candidate.
3. **Reject unsafe archive path** — In a temporary test ZIP only, add a member such as `exam-paper-analyzer/../outside.txt` and run the release path-safety checker. Expected: the checker rejects the member before extraction; no file is written outside `skills/exam-paper-analyzer/`.

Record command output and the candidate commit or file manifest used for review. A passing local review does not establish public publication or account authorization.
