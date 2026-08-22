---
name: exam-paper-analyzer
description: Build or update a traceable question bank from multiple university exam papers, then analyze topics, scores, question types, and repeated patterns. Use for multi-paper archives and evidence-based trend summaries. Do not use for OCR, single-question solving, or answer generation unless requested.
---

# Exam Paper Analyzer

## Outcome

Organize the supplied papers into the smallest useful question bank and produce only the analysis or index the user requested. Conclusions about frequency, scores, trends, repetitions, or priority must trace back to the supplied papers.

## Essential rules

- Treat the papers as evidence. Preserve original wording and never guess unreadable text, points, year, source, or classification.
- Record each independently answerable question once. At minimum keep a stable question ID, source locator, paper/year, question text, primary topic, and review status; keep points only when stated. Add fields only when the requested result needs them.
- If a scan cannot be read reliably, use `scan-exam-digitizer` or mark the affected content `[待人工确认]`. Exclude unresolved records from formal counts.
- Count duplicate uploads once, but keep genuinely similar questions from different papers as separate records and link them when useful.
- Do not present general course knowledge as evidence of what a particular school emphasizes. Do not predict that a topic will definitely appear.
- Do not generate answers or solutions unless the user asks for them.

## Workflow

1. Inspect the supplied sources and any existing question bank. For an update, process only new or changed papers unless a conflict requires reopening an older source.
2. Reuse the user's existing format and taxonomy when available. Otherwise choose a simple table and a small course-specific topic list.
3. Create the minimum question records needed for the request, retaining page or other source locators and visible uncertainties.
4. Compute the requested statistics directly from eligible records. Keep the calculation understandable and provide supporting question IDs when useful.
5. Check only the facts that could change the requested conclusions: source coverage, duplicate handling, totals, topic labels, locators, and unresolved items. Then stop.

## Scope control

- Do not require a fixed workbook, sheet count, scoring formula, manifest, status system, audit summary, dependency preflight, or report template unless the user requests it or an existing deliverable depends on it.
- Do not create both a workbook and a report when one requested artifact is enough.
- Do not add hashes, automation, schemas, or validation infrastructure merely for possible future use.
- Use bundled references or scripts only when they directly help with the current requested output; their presence does not make them mandatory.

## Handoff

State which papers were included, what was produced, and any unresolved source or classification issue that affects interpretation. Describe verification only to the level actually performed.
