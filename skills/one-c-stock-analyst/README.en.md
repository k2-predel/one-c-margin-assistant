# Potential dead stock · 1C

[Русский](README.md) · [Interactive example in Russian](https://k2-predel.github.io/one-c-margin-assistant/calculators.html#stock) · [Sample CSV](sample.csv) · [Skill](SKILL.md)

Of 24 Р-120 reducers in Taganrog, four are reserved. At 12,500 per unit, **RUB 250,000** needs review. Sensors in Rostov add 30,000 for a total of 280,000.

![Reducers in stock vs Unreserved units](example.en.svg)

## Reproduce the figures

At or beyond the inactivity threshold, multiply free quantity by unit cost. Keep reserved units separate. Review transfers before discounting. Exclude seasonal and emergency inventory and items with short history.

The web calculator isolates one decision. The Python report covers the complete fictional CSV, including any other items and periods.

From this directory with Python 3.10 or newer, run the command below. CSV checks require only the standard library.

```sh
python scripts/inventory.py sample.csv --top 0
```

From the repository root, use `python examples.py one-c-stock-analyst` to verify the full example against the expected values. Append `--json` to inspect the report.

[Data layout and installation](../../skills.en.md#one-c-stock-analyst) · [All 14 tools](https://k2-predel.github.io/one-c-margin-assistant/catalog.html#one-c-stock-analyst) · [Browser calculator](https://drandidis-ai.ru/calculators.html#stock) · [Implementation example](https://drandidis-ai.ru/solution-stock.html)

Keep production exports out of the public repository. Review the data before sharing any report with an assistant.
