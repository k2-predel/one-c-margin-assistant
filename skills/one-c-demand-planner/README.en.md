# Pack-rounded purchase order · 1C

[Русский](README.md) · [Interactive example in Russian](https://k2-predel.github.io/one-c-margin-assistant/calculators.html#order) · [Sample CSV](sample.csv) · [Skill](SKILL.md)

Pump demand including safety stock less available and incoming quantity is 140 + 15 − 30 − 20 = 105. A 24-unit minimum and packs of 12 give **108 pumps**. Late receipts raise the order to 132. All four original orders cost RUB 474,498.

![On-time inbound vs Late inbound](example.en.svg)

## Reproduce the figures

Deduct free and timely incoming stock from demand plus safety stock. Apply the minimum lot to a positive gap and round up to a full pack. The 20 inbound pumps count only if they arrive in time. Set receipts to zero to stress-test a delay.

The web calculator isolates one decision. The Python report covers the complete fictional CSV, including any other items and periods.

From this directory with Python 3.10 or newer, run the command below. CSV checks require only the standard library.

```sh
python scripts/demand.py sample.csv --as-of 2026-12-14 --review 7 --top 0
```

From the repository root, use `python examples.py one-c-demand-planner` to verify the full example against the expected values. Append `--json` to inspect the report.

[Data layout and installation](../../skills.en.md#one-c-demand-planner) · [All 14 tools](https://k2-predel.github.io/one-c-margin-assistant/catalog.html#one-c-demand-planner) · [Browser calculator](https://drandidis-ai.ru/calculators.html#order) · [Implementation example](https://drandidis-ai.ru/solution-forecast.html)

Keep production exports out of the public repository. Review the data before sharing any report with an assistant.
