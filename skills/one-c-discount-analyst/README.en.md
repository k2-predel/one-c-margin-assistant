# Discount above policy · 1C

[Русский](README.md) · [Interactive example in Russian](https://k2-predel.github.io/one-c-margin-assistant/calculators.html#discount) · [Sample CSV](sample.csv) · [Skill](SKILL.md)

Line S-01 sold 10 pumps for RUB 8,000 each. A RUB 10,000 list price with a 10% cap means a floor of 9,000. Excess on this line is **RUB 10,000**. Three flagged lines total 20,500.

![Line profit vs At floor price](example.en.svg)

## Reproduce the figures

Multiply the positive gap between the permitted floor price and the order price by units sold. Check approvals on line S-01 before changing the quote. Raising the price may reduce volume.

The web calculator isolates one decision. The Python report covers the complete fictional CSV, including any other items and periods.

From this directory with Python 3.10 or newer, run the command below. CSV checks require only the standard library.

```sh
python scripts/discounts.py sample.csv --from-date 2026-11-01 --as-of 2026-11-30 --volume-drop 10 --top 0
```

From the repository root, use `python examples.py one-c-discount-analyst` to verify the full example against the expected values. Append `--json` to inspect the report.

[Data layout and installation](../../skills.en.md#one-c-discount-analyst) · [All 14 tools](https://k2-predel.github.io/one-c-margin-assistant/catalog.html#one-c-discount-analyst) · [Browser calculator](https://drandidis-ai.ru/calculators.html#discount) · [Implementation example](https://drandidis-ai.ru/solution-commerce.html)

Keep production exports out of the public repository. Review the data before sharing any report with an assistant.
