# Basket lift · 1C

[Русский](README.md) · [Interactive example in Russian](https://k2-predel.github.io/one-c-margin-assistant/calculators.html#basket) · [Sample CSV](sample.csv) · [Skill](SKILL.md)

Bits appear in 7 of 53 baskets, including 5 of the 10 drill orders. That is 50% versus 13.21%. The lift in this sample is 0.5 ÷ (7 ÷ 53) ≈ **3.79**.

![All baskets vs With a drill](example.en.svg)

## Reproduce the figures

Divide the share of drill orders with bits by the overall share of baskets containing bits. Count distinct baskets. Compare contribution in a controlled offer test before making a bundle permanent.

The web calculator isolates one decision. The Python report covers the complete fictional CSV, including any other items and periods.

From this directory with Python 3.10 or newer, run the command below. CSV checks require only the standard library.

```sh
python scripts/basket.py sample.csv --as-of 2026-12-15 --horizon 30 --limit 1 --top 10
```

From the repository root, use `python examples.py one-c-market-basket` to verify the full example against the expected values. Append `--json` to inspect the report.

[Data layout and installation](../../skills.en.md#one-c-market-basket) · [All 14 tools](https://k2-predel.github.io/one-c-margin-assistant/catalog.html#one-c-market-basket) · [Browser calculator](https://drandidis-ai.ru/calculators.html#basket) · [Implementation example](https://drandidis-ai.ru/solution-commerce.html)

Keep production exports out of the public repository. Review the data before sharing any report with an assistant.
