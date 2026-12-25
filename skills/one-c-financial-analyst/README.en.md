# Gross profit after a return · 1C

[Русский](README.md) · [Interactive example in Russian](https://k2-predel.github.io/one-c-margin-assistant/calculators.html#margin) · [Sample CSV](sample.csv) · [Skill](SKILL.md)

Return ВЗ-018 reduced revenue by RUB 20,000 and cost by RUB 16,000. December gross profit was 80,000 − 56,000 = **RUB 24,000**, down from 28,000 in October. Margin rose from 28% to 30%.

![October vs December](example.en.svg)

## Reproduce the figures

Net revenue is sales less refunds. Net cost is cost of sales less the cost of returned goods. Divide the difference by net revenue for the margin. Match return ВЗ-018 to its shipment. A low-margin return can lift the margin rate while reducing gross profit.

The web calculator isolates one decision. The Python report covers the complete fictional CSV, including any other items and periods.

From this directory with Python 3.10 or newer, run the command below. CSV checks require only the standard library.

```sh
python scripts/analyze.py sample.csv --period 2026-12 --compare 2026-10 --by item
```

From the repository root, use `python examples.py one-c-financial-analyst` to verify the full example against the expected values. Append `--json` to inspect the report.

[Data layout and installation](../../skills.en.md#one-c-financial-analyst) · [All 14 tools](https://k2-predel.github.io/one-c-margin-assistant/catalog.html#one-c-financial-analyst) · [Browser calculator](https://drandidis-ai.ru/calculators.html#margin) · [Implementation example](https://drandidis-ai.ru/solution-one-c.html)

Keep production exports out of the public repository. Review the data before sharing any report with an assistant.
