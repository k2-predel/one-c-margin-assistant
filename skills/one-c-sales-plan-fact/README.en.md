# Profit against plan · 1C

[Русский](README.md) · [Interactive example in Russian](https://k2-predel.github.io/one-c-margin-assistant/calculators.html#plan) · [Sample CSV](sample.csv) · [Skill](SKILL.md)

Planned profit was RUB 1,000,000 × 30% = 300,000. Actual profit was 1,100,000 − 860,000 = 240,000. The **−60,000 RUB** variance includes +30,000 from sales and −90,000 from the margin rate.

![Planned profit vs Actual profit](example.en.svg)

## Reproduce the figures

Multiply the revenue variance by the planned margin. The remainder of the gross profit variance is the margin effect. Check prices, discounts and mix. The revenue and margin effects must reconcile to the full variance.

The web calculator isolates one decision. The Python report covers the complete fictional CSV, including any other items and periods.

From this directory with Python 3.10 or newer, run the command below. CSV checks require only the standard library.

```sh
python scripts/plan_fact.py sample.csv --as-of 2026-11-30 --top 0
```

From the repository root, use `python examples.py one-c-sales-plan-fact` to verify the full example against the expected values. Append `--json` to inspect the report.

[Data layout and installation](../../skills.en.md#one-c-sales-plan-fact) · [All 14 tools](https://k2-predel.github.io/one-c-margin-assistant/catalog.html#one-c-sales-plan-fact) · [Browser calculator](https://drandidis-ai.ru/calculators.html#plan) · [Implementation example](https://drandidis-ai.ru/solution-one-c.html)

Keep production exports out of the public repository. Review the data before sharing any report with an assistant.
