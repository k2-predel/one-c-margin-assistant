# Gross margin assistant for 1C exports

[Business calculators in Russian](https://k2-predel.github.io/one-c-margin-assistant/calculators.html) · [14 examples](skills.en.md) · [Source and reference checks](examples.py)

Run `python examples.py --all` with Python 3.10+ to reproduce the 14 bundled cases. Run `node --test calculator.test.js` to check the 16 calculator scenarios.

Why did gross margin rise while gross profit fell? In the sample, a customer returned two gearboxes. Their margin was 20%, below the 28% average across all sales. The remaining sales earned **30%**, but gross profit fell from **RUB 28,000 to RUB 24,000**.

[Try the margin demo](https://k2-predel.github.io/one-c-margin-assistant/?return=reducers) · [Browse 14 Codex skills](https://k2-predel.github.io/one-c-margin-assistant/catalog.html) · [Discuss a pilot](https://drandidis-ai.ru/solution-one-c.html#pilot)

The demo and catalog use Russian. [Русская версия](README.md)

## Reproduce the example

1. In **Два редуктора** (two gearboxes), ask **Какая маржа по заказам?** (margin by order). Select **З-502** to see sale **РТ-112** and return **ВЗ-018**.
2. Check the return. Revenue fell by RUB 20,000 and cost by RUB 16,000. Gross profit fell by RUB 4,000. December revenue came to RUB 80,000, so 24,000 ÷ 80,000 = 30%.
3. **Скачать текущий пример** downloads the full selected scenario before filters. **Шаблон CSV** gives the [November pump example](sample.csv). To compare December and October 2026, use the [three-month CSV](skills/one-c-financial-analyst/sample.csv) and the [reconciliation guide](margin.en.md).

## Choose a skill by role

| Role | Skills and worked examples |
|---|---|
| Finance director | <a name="codex-skill-for-1c-financial-analysis"></a>[Gross margin](skills.en.md#one-c-financial-analyst) · <a name="codex-skill-for-1c-accounts-receivable"></a>[Receivables](skills.en.md#one-c-receivables-analyst) · <a name="codex-skill-for-1c-cash-flow-forecasting"></a>[Cash gaps](skills.en.md#one-c-cashflow-forecaster) · <a name="sales-and-gross-profit-against-plan-in-1c"></a>[Sales and profit vs. plan](skills.en.md#one-c-sales-plan-fact) · <a name="codex-skill-for-1c-customer-profitability"></a>[Customer profitability](skills.en.md#one-c-customer-profitability) |
| Procurement manager | <a name="codex-skill-for-1c-inventory-and-dead-stock"></a>[Dead stock](skills.en.md#one-c-stock-analyst) · <a name="codex-skill-for-1c-procurement-analysis"></a>[Purchase prices](skills.en.md#one-c-procurement-analyst) · <a name="codex-skill-for-1c-abcxyz-assortment-analysis"></a>[ABC/XYZ](skills.en.md#one-c-abc-xyz) · <a name="codex-skill-for-1c-demand-forecasting-and-purchase-planning"></a>[Demand planning](skills.en.md#one-c-demand-planner) · <a name="codex-skill-for-supplier-performance-in-1c"></a>[Supplier performance](skills.en.md#one-c-supplier-performance) |
| Head of sales | <a name="codex-skill-for-investigating-a-decline-in-1c-sales"></a>[Sales decline](skills.en.md#one-c-sales-decline) · <a name="sales-discounts-and-gross-profit-at-risk-in-1c"></a>[Discounts](skills.en.md#one-c-discount-analyst) · [Sales and profit vs. plan](skills.en.md#one-c-sales-plan-fact) · [Customer profitability](skills.en.md#one-c-customer-profitability) · <a name="customer-churn-and-revenue-at-risk-in-1c"></a>[Churn risk](skills.en.md#one-c-customer-churn) · <a name="market-basket-analysis-and-cross-selling-in-1c"></a>[Market basket](skills.en.md#one-c-market-basket) |

[Installation, prompts and command examples](skills.en.md) · [Skill folders](skills/)

## Web application

Open [demo.html](demo.html) offline after downloading it. The browser processes the file in the tab. The Russian question classifier chooses one of six tasks. Use filters for the order, item and dates. [Implementation details](margin.en.md#implementation-and-limits)

## Import

Use one row per document item in CSV or TSV, up to 5 MiB and 25,000 operations. Supply RUB line totals excluding VAT and the cost reversal for each return. If a **Валюта** column is present, the demo and the financial analysis skill check every row before applying filters. [Map 1C fields to CSV](margin.en.md#import) before checking your report.

No direct 1C connection or write-back. Python scripts read local files. Codex may include command output in the conversation. Start with synthetic or anonymized data and keep private reports out of GitHub.

## Implementation and limits

Run all Python and JavaScript tests from the repository root with Python 3.10+ and Node.js (tested on 24).

```sh
python test_all.py
```

The runner installs nothing. Excel tests can be skipped when optional packages are missing. [Check Excel support and rebuild the offline demo](margin.en.md#tests-and-build).
