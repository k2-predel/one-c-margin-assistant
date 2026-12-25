# On-time, in-full delivery · 1C

[Русский](README.md) · [Interactive example in Russian](https://k2-predel.github.io/one-c-margin-assistant/calculators.html#otif) · [Sample CSV](sample.csv) · [Skill](SKILL.md)

Twelve of 13 orders were due. All first receipts were on time. Only nine were complete by the deadline, so OTIF is **75%**. Delivering all 40 pumps on М-302 would raise it to 10 of 12, or 83.3%.

![First receipt vs Complete order](example.en.svg)

## Reproduce the figures

Divide orders filled by every line deadline by eligible orders. A timely partial receipt counts only toward the first-receipt rate. Exclude future orders. Inspect split shipments before rating a supplier.

The web calculator isolates one decision. The Python report covers the complete fictional CSV, including any other items and periods.

From this directory with Python 3.10 or newer, run the command below. CSV checks require only the standard library.

```sh
python scripts/suppliers.py sample.csv --as-of 2026-12-16 --min-orders 3 --top 0
```

From the repository root, use `python examples.py one-c-supplier-performance` to verify the full example against the expected values. Append `--json` to inspect the report.

[Data layout and installation](../../skills.en.md#one-c-supplier-performance) · [All 14 tools](https://k2-predel.github.io/one-c-margin-assistant/catalog.html#one-c-supplier-performance) · [Browser calculator](https://drandidis-ai.ru/calculators.html#otif) · [Implementation example](https://drandidis-ai.ru/solution-forecast.html)

Keep production exports out of the public repository. Review the data before sharing any report with an assistant.
