# Taxonomy rules

Create a course-specific, three-level hierarchy:

```text
一级模块 → 二级知识点 → 三级具体考法
```

Build it in this priority order: user-provided syllabus, textbook contents, course materials, then recurring patterns in the supplied exams. The Signal and Systems example is illustrative only; never impose it on another course.

## Controlled names

Maintain a `canonical_topic` and `aliases[]` mapping. Resolve spelling, abbreviation, translation, and customary variants to an existing canonical topic before creating a new one. For example, `FT性质` and `傅氏变换性质` may map to a single approved name if they mean the same course concept.

Add a new topic only when it is materially distinct and document its placement and rationale. Do not casually rename a stable canonical topic, because it breaks time-series comparisons.

## Topic explanation contract

For each canonical topic, maintain a concise topic definition, tested capability, prerequisites, core methods, key points, difficult points, and common error modes. Separate `exam-set` observations from `course-material` context and `analyst-inference`; only the first may substantiate course-specific exam claims. Link explanation evidence IDs and question-level traceability instead of treating model knowledge as evidence.

## Multi-topic classification

- `primary_topic`: the concept most essential to solving the question.
- `secondary_topics`: genuinely necessary supporting concepts.

Use secondary topics for integrated problems without inflating total question counts. For a conflict, retain the existing taxonomy, record the candidate classification and reason in Review Required, and avoid silently forcing a decision.

## Classification status

Mark uncertain interpretation, unclear source wording, or taxonomy conflict as review-needed. `DRAFT-UNVERIFIED` source data may be provisionally classified but must stay visibly separated from verified findings.
