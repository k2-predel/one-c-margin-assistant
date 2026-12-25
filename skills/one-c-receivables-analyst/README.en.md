# Undisputed past due · 1C

[Русский](README.md) · [Interactive example in Russian](https://k2-predel.github.io/one-c-margin-assistant/calculators.html#debt) · [Sample CSV](sample.csv) · [Skill](SKILL.md)

Of RUB 1.1 million outstanding, 600,000 is overdue and 120,000 of that is disputed. **RUB 480,000** is overdue and undisputed. Undated invoices of 50,000 stay separate from the 355,000 due after today.

![Past due vs Undisputed](example.en.svg)

## Reproduce the figures

Subtract disputed overdue balances from all overdue receivables. Invoices due today stay current. Confirm incoming payments and match advances to contracts before contacting the customer.

The web calculator isolates one decision. The Python report covers the complete fictional CSV, including any other items and periods.

From this directory with Python 3.10 or newer, run the command below. CSV checks require only the standard library.

```sh
python scripts/receivables.py sample.csv --as-of 2026-12-15 --top 0
```

From the repository root, use `python examples.py one-c-receivables-analyst` to verify the full example against the expected values. Append `--json` to inspect the report.

[Data layout and installation](../../skills.en.md#one-c-receivables-analyst) · [All 14 tools](https://k2-predel.github.io/one-c-margin-assistant/catalog.html#one-c-receivables-analyst) · [Browser calculator](https://drandidis-ai.ru/calculators.html#debt) · [Implementation example](https://drandidis-ai.ru/solution-one-c.html)

Keep production exports out of the public repository. Review the data before sharing any report with an assistant.
