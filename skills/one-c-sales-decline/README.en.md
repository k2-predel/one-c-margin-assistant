# Sales change by customer · 1C

[Русский](README.md) · [Interactive example in Russian](https://k2-predel.github.io/one-c-margin-assistant/calculators.html#decline) · [Sample CSV](sample.csv) · [Skill](SKILL.md)

Across two four-week periods net sales fell from RUB 1 million to 750,000. One absent customer explains 200,000 of the **RUB 250,000 decline**. The rest of the portfolio accounts for 50,000.

![First period vs Second period](example.en.svg)

## Reproduce the figures

Subtract the selected account’s change from the total change in net sales to isolate the rest of the portfolio. Compare equal periods and verify returns and ordering cycles. A missed purchase alone does not prove churn.

The web calculator isolates one decision. The Python report covers the complete fictional CSV, including any other items and periods.

From this directory with Python 3.10 or newer, run the command below. CSV checks require only the standard library.

```sh
python scripts/sales_decline.py sample.csv --base-start 2026-10-05 --base-end 2026-11-01 --start 2026-11-02 --end 2026-11-29 --top 0
```

From the repository root, use `python examples.py one-c-sales-decline` to verify the full example against the expected values. Append `--json` to inspect the report.

[Data layout and installation](../../skills.en.md#one-c-sales-decline) · [All 14 tools](https://k2-predel.github.io/one-c-margin-assistant/catalog.html#one-c-sales-decline) · [Browser calculator](https://drandidis-ai.ru/calculators.html#decline) · [Implementation example](https://drandidis-ai.ru/solution-commerce.html)

Keep production exports out of the public repository. Review the data before sharing any report with an assistant.
