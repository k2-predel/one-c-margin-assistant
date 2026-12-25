# Missing repeat orders · 1C

[Русский](README.md) · [Interactive example in Russian](https://k2-predel.github.io/one-c-margin-assistant/calculators.html#churn) · [Sample CSV](sample.csv) · [Skill](SKILL.md)

Orders normally total RUB 120,000 every 20 days. The current 44-day pause is 24 days longer. The usual 30-day run rate is **RUB 180,000**. Three flagged accounts normally contribute 354,000 together.

![Typical interval vs Current pause](example.en.svg)

## Reproduce the figures

Multiply typical order value by the planning horizon and divide by the usual reorder interval. Check open orders and seasonality. This is the usual run rate for one account. A late order does not establish a loss.

The web calculator isolates one decision. The Python report covers the complete fictional CSV, including any other items and periods.

From this directory with Python 3.10 or newer, run the command below. CSV checks require only the standard library.

```sh
python scripts/churn.py sample.csv --as-of 2026-12-15 --horizon 30 --top 3
```

From the repository root, use `python examples.py one-c-customer-churn` to verify the full example against the expected values. Append `--json` to inspect the report.

[Data layout and installation](../../skills.en.md#one-c-customer-churn) · [All 14 tools](https://k2-predel.github.io/one-c-margin-assistant/catalog.html#one-c-customer-churn) · [Browser calculator](https://drandidis-ai.ru/calculators.html#churn) · [Implementation example](https://drandidis-ai.ru/solution-crm.html)

Keep production exports out of the public repository. Review the data before sharing any report with an assistant.
