# Evidence and explanations

Use `Topic Explanations` to explain what a topic is and how it is assessed. Required fields are `canonical_topic`, `topic_definition`, `tested_capability`, `prerequisites`, `core_methods`, `key_points`, `difficult_points`, `common_error_modes`, `evidence_scope`, `explanation_evidence_ids`, `score_status`, and `confidence`. `explanation_evidence_ids` must resolve to `Topic Evidence` rows.

Use `Topic Evidence` for claim-level support. Required fields are `evidence_id`, `canonical_topic`, `claim_type`, `claim_text`, `evidence_scope`, `question_ids`, `source_ids`, `calculation_reference`, `status`, and `notes`. `question_ids` must contain the supporting question-level traceability (`question_id` values) for every exam-derived claim; do not replace them with a prose summary.

Evidence scopes are distinct:

- `exam-set`: supported only by eligible user-provided exam records; use for frequency, points, forms, repetitions, and yearly trends.
- `course-material`: supported by supplied syllabus, textbook, or course material; use for definitions, prerequisites, and methods. It is not evidence of exam frequency or priority.
- `analyst-inference`: a transparent interpretation drawn from the listed evidence; label it as inference and never state it as an observed exam fact.

Keep `VERIFIED`, provisional `DRAFT-UNVERIFIED`, and `BLOCKED` evidence separate. A topic explanation may cite more than one scope, but every claim must retain its own scope and IDs. Do not make future-exam prediction claims.
