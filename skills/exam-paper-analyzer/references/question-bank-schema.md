# Question bank schema

Use one row for every independently answerable subquestion. Preserve the original question text; do not rewrite it merely to simplify classification.

| Field | Rule |
|---|---|
| `question_id` | Stable identifier: `<year>-<exam_version>-<question_number>` or `<year>-<exam_version>-<question_number>-<subquestion_number>`. Do not recycle IDs. |
| `course`, `year`, `semester`, `exam_version`, `section` | Capture source metadata exactly where known; otherwise flag for review. |
| `parent_question_id`, `parent_question` | Use for subquestions from one parent problem. |
| `question_number`, `subquestion_number`, `points`, `question_text` | Record the original numbering, individual score, and source-faithful text. |
| `primary_topic`, `secondary_topics`, `topic_level_1/2/3` | Apply the active taxonomy. One primary topic is required after classification. |
| `question_type` | Use a course-appropriate stable value: single/multiple choice, fill-in, true-false, short answer, proof, calculation, system analysis, drawing, comprehensive, or an explicitly documented extension. |
| `core_method`, `tested_capability`, `prerequisites` | Concise, observable solution method/tested capability and required prior concepts; not a full answer. |
| `key_points`, `difficult_points`, `common_error_modes` | Topic-linked observed teaching notes. Preserve whether each is exam-set evidence, course-material evidence, or analyst inference. |
| `difficulty` | `基础`, `中等`, or `综合`; use only for practice ordering. This may be a documented appended Questions column; preserve its source value and let Practice Index copy it rather than hard-coding a tier. |
| `comprehensive_degree` | Low/medium/high or the workbook's controlled vocabulary. |
| `source_file`, `source_page`, `source_anchor` | Mandatory evidence locator: filename plus page and a stable anchor such as question number/section. |
| `digitization_status`, `classification_status` | Use `VERIFIED`, `DRAFT-UNVERIFIED`, or `BLOCKED` for source status; use a clear verified/provisional/review-needed classification status. |
| `source_duplicate_group` | Same-paper upload group. Count one designated canonical source per group in formal totals. |
| `repeated_pattern_id` | Cross-year same/highly similar question or stable pattern. Keep every occurrence as a separate record. |
| `evidence_scope`, `explanation_evidence_ids` | Scope each claim as `exam-set`, `course-material`, or `analyst-inference`; link the supporting evidence IDs. |
| `score_status`, `confidence`, `frequency_component`, `points_component`, `forms_component`, `importance_score`, `priority_tier` | Derived topic-association fields; copy only from the reproducible topic calculation and retain the status/confidence. |
| `notes` | Record ambiguity, exclusions, rationale, or downstream review need. |

If a question contains several independently answerable parts, create separate rows with the same `parent_question_id`. A multi-label record is still one question record.

## Source status

- `VERIFIED`: original text, points, and locator are reliable enough for formal use.
- `DRAFT-UNVERIFIED`: retain but label derived classification/statistics provisional.
- `BLOCKED`: do not classify by guesswork and do not include in formal totals.
