# Customer contribution · 1C

[Русский](README.md) · [Interactive example in Russian](https://k2-predel.github.io/one-c-margin-assistant/calculators.html#client) · [Sample CSV](sample.csv) · [Skill](SKILL.md)

The largest buyer generated RUB 1 million in net sales. Gross profit of 200,000 less 225,000 in direct expenses yields **−25,000 RUB** or −2.5%. The portfolio contributed RUB 172,500.

![Gross profit vs Direct expenses](example.en.svg)

## Reproduce the figures

Subtract cost of goods and direct service expenses from net sales. Divide the contribution by net sales. Review high-cost shipments and service calls before renegotiating terms. Shared overhead stays outside the calculation.

The web calculator isolates one decision. The Python report covers the complete fictional CSV, including any other items and periods.

From this directory with Python 3.10 or newer, run the command below. CSV checks require only the standard library.

```sh
python scripts/profitability.py sample.csv --start 2026-12-01 --end 2026-12-15 --target 10 --top 0
```

From the repository root, use `python examples.py one-c-customer-profitability` to verify the full example against the expected values. Append `--json` to inspect the report.

[Data layout and installation](../../skills.en.md#one-c-customer-profitability) · [All 14 tools](https://k2-predel.github.io/one-c-margin-assistant/catalog.html#one-c-customer-profitability) · [Browser calculator](https://drandidis-ai.ru/calculators.html#client) · [Implementation example](https://drandidis-ai.ru/solution-one-c.html)

Keep production exports out of the public repository. Review the data before sharing any report with an assistant.
