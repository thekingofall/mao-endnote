# Trigger evaluation

Evaluated on 2026-08-26 with Yao 2.1.0 using the skill-specific semantic configuration.

```bash
python3 scripts/trigger_eval.py \
  --description-file <target>/SKILL.md \
  --cases <target>/evals/trigger_cases.json \
  --semantic-config <target>/evals/semantic_config.json
```

Result: 12/12 cases passed at threshold `0.33`; false positives `0`; false negatives `0`; precision `1.0`; recall `1.0`. The set contains four positive requests, four exclusions, and four near-neighbor requests across Chinese and English.
