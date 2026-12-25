# Assortment by gross profit · 1C

[Русский](README.md) · [Interactive example in Russian](https://k2-predel.github.io/one-c-margin-assistant/calculators.html#mix) · [Sample CSV](sample.csv) · [Skill](SKILL.md)

Both products sold 600 units. Pumps earned 2,700,000 − 2,694,000 = 6,000 RUB. Filters earned 1,200,000 − 840,000 = 360,000. The difference is **RUB 354,000**. Switching from revenue to profit moves pumps from AX to CX.

![Pumps vs Filters](example.en.svg)

## Reproduce the figures

Compare revenue less cost of goods for two SKUs over the same period, then compare margin percentages. Both products sold 600 units. Use the full monthly file for ABC/XYZ classification and demand variability.

The web calculator isolates one decision. The Python report covers the complete fictional CSV, including any other items and periods.

From this directory with Python 3.10 or newer, run the command below. CSV checks require only the standard library.

```sh
python scripts/abc_xyz.py sample.csv --start 2026-06 --end 2026-11 --metric profit --top 0
```

From the repository root, use `python examples.py one-c-abc-xyz` to verify the full example against the expected values. Append `--json` to inspect the report.

[Data layout and installation](../../skills.en.md#one-c-abc-xyz) · [All 14 tools](https://k2-predel.github.io/one-c-margin-assistant/catalog.html#one-c-abc-xyz) · [Browser calculator](https://drandidis-ai.ru/calculators.html#mix) · [Implementation example](https://drandidis-ai.ru/solution-stock.html)

Keep production exports out of the public repository. Review the data before sharing any report with an assistant.
