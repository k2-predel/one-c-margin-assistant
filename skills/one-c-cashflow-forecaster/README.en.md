# Cash shortfall at a deadline · 1C

[Русский](README.md) · [Interactive example in Russian](https://k2-predel.github.io/one-c-margin-assistant/calculators.html#cash) · [Sample CSV](sample.csv) · [Skill](SKILL.md)

Opening cash of RUB 500,000 plus 450,000 received by 16 December cannot cover metal and rent of 550,000 + 480,000. The gap is **RUB 80,000**. The calendar with a seven-day delay peaks at 400,000.

![Available cash vs Payments due](example.en.svg)

## Reproduce the figures

Add receipts due by the deadline to opening cash. Subtract payments. A negative closing balance gives the shortfall. Check intraday sequencing. The full calendar also models delayed receipts and reserve requirements.

The web calculator isolates one decision. The Python report covers the complete fictional CSV, including any other items and periods.

From this directory with Python 3.10 or newer, run the command below. CSV checks require only the standard library.

```sh
python scripts/cashflow.py sample.csv --start 2026-12-15 --opening 500000 --horizon 14 --reserve 100000 --delay 7 --top 0
```

From the repository root, use `python examples.py one-c-cashflow-forecaster` to verify the full example against the expected values. Append `--json` to inspect the report.

[Data layout and installation](../../skills.en.md#one-c-cashflow-forecaster) · [All 14 tools](https://k2-predel.github.io/one-c-margin-assistant/catalog.html#one-c-cashflow-forecaster) · [Browser calculator](https://drandidis-ai.ru/calculators.html#cash) · [Implementation example](https://drandidis-ai.ru/solution-one-c.html)

Keep production exports out of the public repository. Review the data before sharing any report with an assistant.
