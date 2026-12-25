# Contract price check · 1C

[Русский](README.md) · [Interactive example in Russian](https://k2-predel.github.io/one-c-margin-assistant/calculators.html#purchase) · [Sample CSV](sample.csv) · [Skill](SKILL.md)

Invoice ПТ-201 lists 100 bearings at RUB 2,580. The agreement says 2,400. The difference is **RUB 18,000** before separate freight of 4,000. A RUB 14,000 peer-price gap on sheet metal is a different comparison.

![Contract vs Invoice](example.en.svg)

## Reproduce the figures

Multiply the invoiced unit price less the contract unit price by quantity. Show delivery separately. Verify units, tax basis, validity and delivery terms on ПТ-201 before disputing the invoice.

The web calculator isolates one decision. The Python report covers the complete fictional CSV, including any other items and periods.

From this directory with Python 3.10 or newer, run the command below. CSV checks require only the standard library.

```sh
python scripts/procurement.py sample.csv --start 2026-12-01 --end 2026-12-15 --top 0
```

From the repository root, use `python examples.py one-c-procurement-analyst` to verify the full example against the expected values. Append `--json` to inspect the report.

[Data layout and installation](../../skills.en.md#one-c-procurement-analyst) · [All 14 tools](https://k2-predel.github.io/one-c-margin-assistant/catalog.html#one-c-procurement-analyst) · [Browser calculator](https://drandidis-ai.ru/calculators.html#purchase) · [Implementation example](https://drandidis-ai.ru/solution-forecast.html)

Keep production exports out of the public repository. Review the data before sharing any report with an assistant.
