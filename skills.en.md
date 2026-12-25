# 14 Codex skills for 1C exports

[Choose by role](README.en.md) · [Reconcile gross margin](margin.en.md) · [Русский](skills.md)

All examples and names in this guide are fictional. The sample files illustrate the calculations. They do not represent results for actual customers.

Run commands from the **repository root** with Python 3.10 or newer. For a text summary from CSV or TSV, omit the `--xlsx` option and its output path. Install the Excel packages separately if needed. Keep company files and reports outside the repository. Codex can include script output in the conversation.

1. [Codex skill for 1C financial analysis](#one-c-financial-analyst)
2. [Codex skill for 1C accounts receivable](#one-c-receivables-analyst)
3. [Codex skill for 1C cash flow forecasting](#one-c-cashflow-forecaster)
4. [Sales and gross profit against plan in 1C](#one-c-sales-plan-fact)
5. [Codex skill for 1C customer profitability](#one-c-customer-profitability)
6. [Codex skill for 1C inventory and dead stock](#one-c-stock-analyst)
7. [Codex skill for 1C procurement analysis](#one-c-procurement-analyst)
8. [Codex skill for 1C ABC/XYZ assortment analysis](#one-c-abc-xyz)
9. [Codex skill for 1C demand forecasting and purchase planning](#one-c-demand-planner)
10. [Codex skill for supplier performance in 1C](#one-c-supplier-performance)
11. [Codex skill for investigating a decline in 1C sales](#one-c-sales-decline)
12. [Sales discounts and gross profit at risk in 1C](#one-c-discount-analyst)
13. [Customer churn and revenue at risk in 1C](#one-c-customer-churn)
14. [Market basket analysis and cross-selling in 1C](#one-c-market-basket)

<a name="one-c-financial-analyst"></a>

## Codex skill for 1C financial analysis

[Worked example and chart](skills/one-c-financial-analyst/README.en.md) · [Interactive calculator in Russian](https://k2-predel.github.io/one-c-margin-assistant/calculators.html#margin)

The [one-c-financial-analyst skill](skills/one-c-financial-analyst/SKILL.md) compares periods, identifies unprofitable orders and traces changes in gross profit to source documents. In the [three-month sample](skills/one-c-financial-analyst/sample.csv), margin rose from 28% in October to 30% in December while gross profit fell from RUB 28,000 to RUB 24,000. [Trace the change to return ВЗ-018 on order З-502](margin.en.md). CSV and TSV analysis uses Python 3.10+ and the standard library. Optional [Excel dependencies](skills/one-c-financial-analyst/scripts/requirements.txt) support reading flat XLSX sheets and writing an executive workbook with a chart and line items.

This skill expects RUB. It checks the optional **Валюта** column in CSV, TSV and the selected XLSX sheet, including a separate comparison file. A blank currency or a foreign currency stops the run before filtering or writing the report.

```text
$skill-installer Install https://github.com/k2-predel/one-c-margin-assistant/tree/main/skills/one-c-financial-analyst
```

In a new Codex chat, try `$one-c-financial-analyst Compare December and October 2026 in the bundled sample. Explain why the margin went up while gross profit fell. Show the document and produce an Excel report.`

The scripts read files locally. Command output may enter the Codex conversation. Use anonymized data and keep real exports out of GitHub.

<a name="one-c-receivables-analyst"></a>

## Codex skill for 1C accounts receivable

[Worked example and chart](skills/one-c-receivables-analyst/README.en.md) · [Interactive calculator in Russian](https://k2-predel.github.io/one-c-margin-assistant/calculators.html#debt)

[one-c-receivables-analyst](skills/one-c-receivables-analyst/SKILL.md) groups open balances by customer, installment and days past due. Credits stay separate until reconciled. Customer promises do not move contractual due dates. The workbook includes a summary, document details, customer totals and a due date calendar.

The [sample snapshot](skills/one-c-receivables-analyst/sample.csv) on December 15, 2026 shows RUB 1,100,000 outstanding. RUB 600,000 is overdue, including RUB 120,000 in dispute. RUB 95,000 falls due today and RUB 205,000 over the next seven days. The calendar describes contractual terms. Actual collections may differ.

```text
$skill-installer Install https://github.com/k2-predel/one-c-margin-assistant/tree/main/skills/one-c-receivables-analyst
```

Then try `$one-c-receivables-analyst Review the December 15, 2026 sample. Show overdue invoices, missed promises and the next seven days of payments. Prepare an Excel report.`

Requires Python 3.10+ and a dated RUB balance export in CSV, TSV or XLSX with Russian headers. For Excel, install [these dependencies](skills/one-c-receivables-analyst/scripts/requirements.txt). Run `python skills/one-c-receivables-analyst/scripts/test_receivables.py` to verify. Use anonymized exports outside the repository. Command output can enter the Codex conversation.

<a name="one-c-cashflow-forecaster"></a>

## Codex skill for 1C cash flow forecasting

[Worked example and chart](skills/one-c-cashflow-forecaster/README.en.md) · [Interactive calculator in Russian](https://k2-predel.github.io/one-c-margin-assistant/calculators.html#cash)

[one-c-cashflow-forecaster](skills/one-c-cashflow-forecaster/SKILL.md) uses an opening cash balance and a local payment calendar to find the first shortfall, peak funding gap and recovery dates. It checks the target reserve separately and shows what happens if payments go out before same-day receipts.

The [sample calendar](skills/one-c-cashflow-forecaster/sample.csv) starts with RUB 500,000 on December 15, 2026. By December 28 the plan ends at RUB 220,000, yet on December 16 rent leaves an RUB 80,000 gap. Delaying unconfirmed receipts by seven days raises the peak shortfall to RUB 400,000. Counting only confirmed receipts raises it to RUB 410,000. All scenarios keep the same payments. The workbook includes an overview, daily balances, gap periods and source documents.

```text
$skill-installer Install https://github.com/k2-predel/one-c-margin-assistant/tree/main/skills/one-c-cashflow-forecaster
```

Then try `$one-c-cashflow-forecaster Use the December 15–28 sample, RUB 500,000 opening balance and a RUB 100,000 reserve. Test a seven-day delay. Show the payment drivers and export to Excel.`

Use Python 3.10+ with a CSV, TSV or XLSX payment calendar in RUB with Russian headers. For Excel install [these dependencies](skills/one-c-cashflow-forecaster/scripts/requirements.txt). Run `python skills/one-c-cashflow-forecaster/scripts/test_cashflow.py` to verify. Use anonymized data outside the repository. Command output can enter the Codex conversation.

<a name="one-c-sales-plan-fact"></a>

## Sales and gross profit against plan in 1C

[Worked example and chart](skills/one-c-sales-plan-fact/README.en.md) · [Interactive calculator in Russian](https://k2-predel.github.io/one-c-margin-assistant/calculators.html#plan)

[one-c-sales-plan-fact](skills/one-c-sales-plan-fact/SKILL.md) reconciles monthly targets with sales and returns. Compare revenue, cost of sales, gross profit and gross margin by department, manager, product and customer where the plan supports that detail.

In the [November 2026 example](skills/one-c-sales-plan-fact/sample.csv), revenue reached RUB 1.1 million against a target of RUB 1 million. Gross profit fell short by RUB 60,000. At the planned margin of 30%, higher revenue would have added RUB 30,000. A lower gross margin of 21.82% reduced profit by RUB 90,000. Check shipment Р-114 first. Its RUB 320,000 in sales earned just RUB 17,000 in gross profit before returns.

```text
$skill-installer Install https://github.com/k2-predel/one-c-margin-assistant/tree/main/skills/one-c-sales-plan-fact
$one-c-sales-plan-fact Compare November 2026 sales and gross profit against plan in the sample. Identify unplanned sales and missed targets. Trace the largest variances to documents and export to Excel.
```

```sh
python -m pip install -r skills/one-c-sales-plan-fact/scripts/requirements.txt
python skills/one-c-sales-plan-fact/scripts/test_plan_fact.py
python skills/one-c-sales-plan-fact/scripts/plan_fact.py skills/one-c-sales-plan-fact/sample.csv --as-of 2026-11-30 --top 0 --xlsx plan-fact.xlsx
```

Python 3.10+ runs the CSV summary without extra packages. Use `--from-month 2026-10` to include October. For partial months, sales through the cutoff are compared with the entire monthly target. The six-sheet workbook includes a summary, monthly totals, breakdowns, detailed variances, source rows and data checks.

<a name="one-c-customer-profitability"></a>

## Codex skill for 1C customer profitability

[Worked example and chart](skills/one-c-customer-profitability/README.en.md) · [Interactive calculator in Russian](https://k2-predel.github.io/one-c-margin-assistant/calculators.html#client)

[one-c-customer-profitability](skills/one-c-customer-profitability/SKILL.md) reconciles discounted sales, returns, cost of goods sold and direct expenses by customer. The workbook shows contribution before shared overhead, contribution margin, and the separate cost reductions needed to break even or reach a target at constant revenue.

In the [December 1–15, 2026 sample](skills/one-c-customer-profitability/sample.csv), the largest buyer has RUB 1,000,000 in net sales. Delivery, service and other direct costs total RUB 225,000 against RUB 200,000 in gross profit. This customer contributes −2.5% of sales. Another buyer contributes 25% on RUB 650,000. Missing costs and returns tied to earlier periods are flagged for review.

```text
$skill-installer Install https://github.com/k2-predel/one-c-margin-assistant/tree/main/skills/one-c-customer-profitability
```

Then try `$one-c-customer-profitability Compare customers in the December 1–15 sample. Trace the loss to documents, evaluate a 10% target and make an Excel report.`

Use Python 3.10+ with a local CSV, TSV or XLSX export in RUB excluding VAT. Use one record per document with Russian column headers. For Excel install [these dependencies](skills/one-c-customer-profitability/scripts/requirements.txt). Run `python skills/one-c-customer-profitability/scripts/test_profitability.py` to verify. Keep anonymized exports outside the repository. Command output can enter the Codex conversation.

<a name="one-c-stock-analyst"></a>

## Codex skill for 1C inventory and dead stock

[Worked example and chart](skills/one-c-stock-analyst/README.en.md) · [Interactive calculator in Russian](https://k2-predel.github.io/one-c-margin-assistant/calculators.html#stock)

[one-c-stock-analyst](skills/one-c-stock-analyst/SKILL.md) uses an inventory snapshot and sales quantities by warehouse and SKU. It separates reserved stock, exceptions and short histories from potential dead stock, estimates excess inventory at cost and suggests transfers for review. In the [two-warehouse example](skills/one-c-stock-analyst/sample.csv), changing the target from 45 to 60 days reduces the estimated excess from RUB 180,000 to RUB 138,000. The value of stock under review does not predict cash savings.

```text
$skill-installer Install https://github.com/k2-predel/one-c-margin-assistant/tree/main/skills/one-c-stock-analyst
```

Next, try `$one-c-stock-analyst Compare the 45-day and 60-day targets on the sample and prepare an Excel report with transfer options.`

CSV and TSV use the Python 3.10+ standard library. For Excel support, run `python -m pip install -r skills/one-c-stock-analyst/scripts/requirements.txt`. Run `python skills/one-c-stock-analyst/scripts/test_inventory.py` to test. Use anonymized data. Script output can enter the Codex conversation.

<a name="one-c-procurement-analyst"></a>

## Codex skill for 1C procurement analysis

[Worked example and chart](skills/one-c-procurement-analyst/README.en.md) · [Interactive calculator in Russian](https://k2-predel.github.io/one-c-margin-assistant/calculators.html#purchase)

[one-c-procurement-analyst](skills/one-c-procurement-analyst/SKILL.md) checks purchase amounts against applicable contract prices. Where no contract is supplied, it compares equivalent orders including freight against the median of the latest eligible purchases from other suppliers. Defaults are a 90-day lookback, at least two other suppliers and a 5% threshold for peer comparisons.

The [sample](skills/one-c-procurement-analyst/sample.csv) for 1–15 December 2026 shows a RUB 18,000 contract discrepancy on bearings and a separate RUB 14,000 price difference on sheet metal. Review the first against the signed terms and use the second to ask for fresh quotes. Neither figure establishes a payment or a refund.

```text
$skill-installer Install https://github.com/k2-predel/one-c-margin-assistant/tree/main/skills/one-c-procurement-analyst
```

Then try `$one-c-procurement-analyst Audit the sample for December 1–15, 2026. Show the source documents for each finding and make an Excel report.`

Python 3.10+ reads CSV and TSV locally. For Excel install [these dependencies](skills/one-c-procurement-analyst/scripts/requirements.txt). Run `python skills/one-c-procurement-analyst/scripts/test_procurement.py` to verify. Use anonymized exports. Command output can enter the Codex conversation.

<a name="one-c-abc-xyz"></a>

## Codex skill for 1C ABC/XYZ assortment analysis

[Worked example and chart](skills/one-c-abc-xyz/README.en.md) · [Interactive calculator in Russian](https://k2-predel.github.io/one-c-margin-assistant/calculators.html#mix)

[one-c-abc-xyz](skills/one-c-abc-xyz/SKILL.md) compares the contribution of each SKU to revenue and gross profit. XYZ measures variation in monthly units sold. The four worksheets cover the matrix, SKU details, monthly source rows and exceptions.

In the [June–November 2026 sample](skills/one-c-abc-xyz/sample.csv), 600 pumps generate RUB 2.7 million in revenue and RUB 6,000 in gross profit. The same number of filters generates RUB 360,000 in gross profit on RUB 1.2 million in revenue. Pumps move from AX to CX when ranked by profit. Filters stay in AY. Check discounts and purchase prices on the pumps before increasing orders.

The revenue matrix covers 10 of 13 SKUs. Missing months, stockouts and zero sales explain the three exclusions. The profit matrix covers nine SKUs because another item has a loss. Totals retain every row in the selected period. The default thresholds are configurable.

```text
$skill-installer Install https://github.com/k2-predel/one-c-margin-assistant/tree/main/skills/one-c-abc-xyz
$one-c-abc-xyz Compare the June–November 2026 sample by sales and gross profit. Export both matrices to Excel and explain what to check before replenishment.
```

Run from the repository root with Python 3.10+. Excel support uses the packages below. CSV/TSV summaries need only the standard library. Use one row per SKU per closed month and the Russian headers in the sample.

```sh
python -m pip install -r skills/one-c-abc-xyz/scripts/requirements.txt
python skills/one-c-abc-xyz/scripts/test_abc_xyz.py
python skills/one-c-abc-xyz/scripts/abc_xyz.py skills/one-c-abc-xyz/sample.csv --start 2026-06 --end 2026-11 --metric profit --xlsx profit.xlsx
```

<a name="one-c-demand-planner"></a>

## Codex skill for 1C demand forecasting and purchase planning

[Worked example and chart](skills/one-c-demand-planner/README.en.md) · [Interactive calculator in Russian](https://k2-predel.github.io/one-c-margin-assistant/calculators.html#order)

[one-c-demand-planner](skills/one-c-demand-planner/SKILL.md) estimates weekly unit sales and projects stock for each day through the next replenishment cycle. It considers reservations, scheduled receipts, lead time, safety stock, minimum orders and pack multiples. A separate alert shows when a regular order would arrive too late.

In the [December 14, 2026 sample](skills/one-c-demand-planner/sample.csv), six of eight SKUs have enough usable history. Four new orders cost RUB 474,498. Pumps have 30 free units and 20 incoming against 140 expected sales and a safety target of 15. The gap of 105 rounds up to 108 pumps in packs of 12. The first shortage is projected for December 17, four days before the regular order arrives. Bring part of the supply forward and recalculate before purchasing.

```text
$skill-installer Install https://github.com/k2-predel/one-c-margin-assistant/tree/main/skills/one-c-demand-planner
$one-c-demand-planner Build a purchase plan from the sample for December 14, 2026. Explain stockout risk, quantities, budget and forecast errors. Export to Excel.
```

Run from the project root with Python 3.10+. Use the Russian headers in the sample. Excel requires the packages below. CSV/TSV summaries use only the standard library.

```sh
python -m pip install -r skills/one-c-demand-planner/scripts/requirements.txt
python skills/one-c-demand-planner/scripts/test_demand.py
python skills/one-c-demand-planner/scripts/demand.py skills/one-c-demand-planner/sample.csv --as-of 2026-12-14 --review 7 --top 0 --xlsx purchase-plan.xlsx
```

With 12 uninterrupted weeks of sales without shortages, the planner compares four- and eight-week moving averages using four rolling one-step forecasts. Shorter histories require at least four consecutive weeks. Check seasonal demand and promotions separately. The budget covers new orders only. Review items without forecasts or prices before committing funds.

<a name="one-c-supplier-performance"></a>

## Codex skill for supplier performance in 1C

[Worked example and chart](skills/one-c-supplier-performance/README.en.md) · [Interactive calculator in Russian](https://k2-predel.github.io/one-c-margin-assistant/calculators.html#otif)

[one-c-supplier-performance](skills/one-c-supplier-performance/SKILL.md) links orders to partial receipts, supplier returns and replacements. It ranks suppliers by on-time in-full delivery (OTIF). Cost-weighted fill and return rates, delays, open quantities and changes in agreed unit prices appear separately.

In the [December 16, 2026 sample](skills/one-c-supplier-performance/sample.csv), the first receipt arrived on time for every due line. Only 9 of 12 eligible orders were complete by each line's deadline. A thirteenth order is still pending. Order Ю-202 received 30 pumps on time and 20 three days late. Order М-302 still lacks 15 pumps worth RUB 57,000. The net gap of RUB 58,200 already includes this amount plus four returned valves.

```text
$skill-installer Install https://github.com/k2-predel/one-c-margin-assistant/tree/main/skills/one-c-supplier-performance
$one-c-supplier-performance Rank the sample suppliers as of December 16, 2026. Explain late deliveries, open quantities and changes in prices. Export to Excel.
```

Run from the repository root with Python 3.10+. Use the Russian headers in the sample. Excel needs the packages below. CSV/TSV summaries use the standard library.

```sh
python -m pip install -r skills/one-c-supplier-performance/scripts/requirements.txt
python skills/one-c-supplier-performance/scripts/test_suppliers.py
python skills/one-c-supplier-performance/scripts/suppliers.py skills/one-c-supplier-performance/sample.csv --as-of 2026-12-16 --min-orders 3 --top 0 --xlsx suppliers.xlsx
```

Suppliers below the minimum order count are shown without a rank. Later returns affect the current net gap but do not revise historical OTIF. Compare similar order mixes and verify the terms before drawing conclusions about quality or overpayment.

<a name="one-c-sales-decline"></a>

## Codex skill for investigating a decline in 1C sales

[Worked example and chart](skills/one-c-sales-decline/README.en.md) · [Interactive calculator in Russian](https://k2-predel.github.io/one-c-margin-assistant/calculators.html#decline)

[one-c-sales-decline](skills/one-c-sales-decline/SKILL.md) explains changes in net sales across two periods, down to the customer, SKU and document. It separates changes in volume, price, discounts and returns from customers and product purchases present in just one period. Missing discount data means the price effect includes discounts.

In the [sample](skills/one-c-sales-decline/sample.csv), net sales fall from RUB 1,000,000 to RUB 750,000. One customer accounted for RUB 200,000 in the first four weeks and made no purchases in the next four. Check the ordering cycle before concluding that this customer has left. Another customer bought 70 pumps instead of 100. Document РТ-204 flags a stockout. Check the original order and daily inventory before attributing the decrease to shortages.

```text
$skill-installer Install https://github.com/k2-predel/one-c-margin-assistant/tree/main/skills/one-c-sales-decline
$one-c-sales-decline Explain the decline in net sales in the sample. Trace the biggest changes to source documents and export the Excel report.
```

Run from the repository root with Python 3.10+. Use the Russian column headers in the sample and one row per transaction line. Excel needs the packages below. CSV/TSV summaries work with the standard library.

```sh
python -m pip install -r skills/one-c-sales-decline/scripts/requirements.txt
python skills/one-c-sales-decline/scripts/test_sales_decline.py
python skills/one-c-sales-decline/scripts/sales_decline.py skills/one-c-sales-decline/sample.csv --base-start 2026-10-05 --base-end 2026-11-01 --start 2026-11-02 --end 2026-11-29 --top 0 --xlsx sales-report.xlsx
```

The six worksheets include a signed contribution chart, customer, product and customer-by-product views, original transactions and review prompts. Each view reconciles to the same change in net sales. Adding views would double count it.

<a name="one-c-discount-analyst"></a>

## Sales discounts and gross profit at risk in 1C

[Worked example and chart](skills/one-c-discount-analyst/README.en.md) · [Interactive calculator in Russian](https://k2-predel.github.io/one-c-margin-assistant/calculators.html#discount)

[one-c-discount-analyst](skills/one-c-discount-analyst/SKILL.md) compares transaction prices with the applicable price list and discount limits. It matches returns to original sales, accounts for documented exceptions and shows how much volume each repriced deal can lose before gross profit falls.

The [November 2026 example](skills/one-c-discount-analyst/sample.csv) has RUB 99,000 in discounts. Three lines exceed their limits by RUB 20,500. If those prices rise to the minimum allowed, gross profit could increase from RUB 182,000 to RUB 202,500 at unchanged volume. Losing 10% of the affected volume leaves a RUB 3,900 gain. Losing 15% creates a RUB 4,400 shortfall. These scenarios assume unchanged unit costs. Missing limits are flagged separately.

```text
$skill-installer Install https://github.com/k2-predel/one-c-margin-assistant/tree/main/skills/one-c-discount-analyst
$one-c-discount-analyst Audit the sample discounts for November 2026. Which lines need review? Compare 10% and 15% volume drops, identify the documents and export to Excel.
```

```sh
python -m pip install -r skills/one-c-discount-analyst/scripts/requirements.txt
python skills/one-c-discount-analyst/scripts/test_discounts.py
python skills/one-c-discount-analyst/scripts/discounts.py skills/one-c-discount-analyst/sample.csv --from-date 2026-11-01 --as-of 2026-11-30 --volume-drop 10 --top 0 --xlsx discounts.xlsx
```

Use Python 3.10+. The CSV summary uses the standard library. Run again with `--volume-drop 15` and a new output filename to compare scenarios. Each workbook has seven sheets, including breakdowns by manager, customer and product and the source document numbers.

<a name="one-c-customer-churn"></a>

## Customer churn and revenue at risk in 1C

[Worked example and chart](skills/one-c-customer-churn/README.en.md) · [Interactive calculator in Russian](https://k2-predel.github.io/one-c-margin-assistant/calculators.html#churn)

A factory usually buys RUB 120,000 in components every 20 days. Its last order was 44 days ago. [one-c-customer-churn](skills/one-c-customer-churn/SKILL.md) estimates a normal 30-day run rate of RUB 180,000 for that account. Check outstanding orders and the procurement schedule before assuming the customer has left.

As of December 15, 2026, three of the twelve [fictional customers](skills/one-c-customer-churn/sample.csv) are overdue. Together they usually bring in RUB 354,000 per 30 days. Six historical windows contain 12 observations across seven customers. Their aggregate shortfall rate of 57.80% gives an estimated RUB 204,605.51 shortfall for the next 30 days. The calculation uses the unrounded rate. Large orders from other customers do not offset the shortfall.

**Sensitivity.** A single customer contributed 47.62% of the historical shortfall. Leaving that customer's history out of calibration while keeping today's portfolio fixed lowers the estimate to RUB 147,873.42.

**Holdout check.** Using only the five prior windows, the forecast for the last completed window was RUB 122,533.01 against an observed shortfall of RUB 104,000. This overestimate of RUB 18,533.01 illustrates the uncertainty on a small sample. The group rate cannot establish that an individual account has churned. With too little history, the forecast for exposed accounts stays blank.

```text
$skill-installer Install https://github.com/k2-predel/one-c-margin-assistant/tree/main/skills/one-c-customer-churn
```

```text
$one-c-customer-churn Analyze the sample as of 2026-12-15. Prioritize overdue reorders, forecast the next 30 days’ revenue shortfall, check the last completed window and prepare an Excel report.
```

Run from the repository root with Python 3.10+. Only Excel support needs third-party packages.

```sh
python -m pip install -r skills/one-c-customer-churn/scripts/requirements.txt
python skills/one-c-customer-churn/scripts/test_churn.py
python skills/one-c-customer-churn/scripts/churn.py skills/one-c-customer-churn/sample.csv --as-of 2026-12-15 --horizon 30 --top 0 --xlsx churn.xlsx
```

[Russian input headers and methodology](skills/one-c-customer-churn/SKILL.md). Keep real exports and reports outside this public repository.

<a name="one-c-market-basket"></a>

## Market basket analysis and cross-selling in 1C

[Worked example and chart](skills/one-c-market-basket/README.en.md) · [Interactive calculator in Russian](https://k2-predel.github.io/one-c-margin-assistant/calculators.html#basket)

What would you offer a drill buyer? Packing tape is the most common item in the [fictional orders](skills/one-c-market-basket/sample.csv). Drill bits appear in just 7 of 53 baskets overall, yet 5 of the 10 orders with a drill include bits. [one-c-market-basket](skills/one-c-market-basket/SKILL.md) compares both rates and suggests previously unpurchased items for each customer's latest shopping day. A returned item stays excluded from that customer's suggestions.

**Historical check.** Freeze recommendations on November 15, 2026 and look at purchases through December 15. Five of nine suggestions based on basket patterns matched a later purchase. Just one of nine popular unseen products matched for the same buyers. The sample is small. No offers were sent. Measuring incremental revenue requires a controlled test.

The local workbook covers suggestions by account and manager, directional pairs, supporting orders and buyers, a check against popularity and calculation notes. Check compatibility, stock and price before making an offer.

```text
$skill-installer Install https://github.com/k2-predel/one-c-margin-assistant/tree/main/skills/one-c-market-basket
```

```text
$one-c-market-basket Analyze the sample as of 2026-12-15. Suggest one add-on per eligible customer, explain the evidence and compare the last 30 days with popular products. Prepare Excel.
```

Run from the repository root with Python 3.10+. Only Excel support needs third-party packages.

```sh
python -m pip install -r skills/one-c-market-basket/scripts/requirements.txt
python skills/one-c-market-basket/scripts/test_basket.py
python skills/one-c-market-basket/scripts/basket.py skills/one-c-market-basket/sample.csv --as-of 2026-12-15 --horizon 30 --limit 1 --top 0 --xlsx basket.xlsx
```

[Russian input headers, thresholds and methodology](skills/one-c-market-basket/SKILL.md). Keep real exports and reports outside this public repository.
