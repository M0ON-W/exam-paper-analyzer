# Importance scoring

Use `assets/default-analysis-config.json` unchanged unless the user approves a course-specific configuration. Record the complete effective configuration in `Analysis Config` before calculating a score.

## Eligibility and confidence

Score only verified, canonical (non-duplicate) question records. Set `score_status` to `NOT_SCORED` for a topic with no eligible records; set it to `LOW_CONFIDENCE` when eligible coverage is below either configured `low_confidence_minimums.papers` or `.years`; otherwise set it to `SCORED`. Low confidence is a warning, not a higher tier.

## Components

For every normalized term, divide by the maximum comparable eligible-topic value; use `0` when the denominator is zero. Calculate each component on a 0–100 scale:

```text
frequency = 100 × (0.45 × paper_coverage + 0.30 × year_coverage + 0.25 × density_norm)
points    = 100 × (0.55 × point_share_norm + 0.25 × average_points_norm + 0.20 × max_points_norm)
forms     = 100 × (0.50 × form_complexity + 0.20 × type_diversity_norm + 0.30 × advanced_form_share)
importance_score = 0.35 × frequency + 0.40 × points + 0.25 × forms
```

`paper_coverage` is covered eligible papers / eligible papers; `year_coverage` is covered eligible years / eligible years; `density_norm` is topic questions per eligible paper normalized. `point_share_norm` is topic eligible points / all eligible points normalized. `average_points_norm` and `max_points_norm` are normalized across topics. `form_complexity` is the average configured `question_type_weights` value, `type_diversity_norm` is distinct observed forms normalized, and `advanced_form_share` is the fraction whose type weight meets `advanced_form_minimum`.

Map the final score by descending thresholds: `核心必掌握` ≥80, `高优先级` ≥65, `中优先级` ≥45, else `低频补漏`. Preserve each component, inputs, tier, status, and confidence; do not use the number without its explanation and evidence rows.
