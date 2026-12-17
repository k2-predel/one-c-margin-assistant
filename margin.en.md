# Reconcile gross margin with a 1C report

[Overview](README.en.md) · [Open the two-gearbox demo](https://k2-predel.github.io/one-c-margin-assistant/?return=reducers) · [Русский](margin.md)

The synthetic December 2026 data has three transactions. Expect **RUB 80,000 revenue excluding VAT, RUB 56,000 cost, RUB 24,000 gross profit and a 30% gross margin**.

## Reproduce the example

1. Open the demo above. For offline use, download [demo.html](demo.html) using **Download raw file**, open it locally and select **Два редуктора** (two gearboxes). With the full repository, you can also open [index.html](index.html). Clear any filters.
2. Click **Откуда цифры?** to inspect the source rows. Ask **Какая маржа по заказам?** to group by order. Select **З-502**. Its gross profit fell from RUB 12,000 to RUB 8,000 after the return. **З-501** contributed another RUB 16,000.
3. **Скачать текущий пример** saves the entire selected sample before filters. Reopen that CSV with **Открыть выгрузку** and verify all three rows. **Шаблон CSV** always provides the [November pump sample](sample.csv).
4. For an independent check, load the [three-month CSV](skills/one-c-financial-analyst/sample.csv) and filter for December 1–31, 2026, inclusive. Compare with October 1–31.

| Row in December CSV / three-month CSV | Date | Document and order | Transaction | Revenue excl. VAT (RUB) | Cost (RUB) | Gross profit (RUB) |
|---|---|---|---|---:|---:|---:|
| 2 / 7 | 2026-12-03 | РТ-111, З-501 | Sold 4 pumps | 40,000 | 24,000 | 16,000 |
| 3 / 8 | 2026-12-04 | РТ-112, З-502 | Sold 6 gearboxes | 60,000 | 48,000 | 12,000 |
| 4 / 9 | 2026-12-12 | ВЗ-018, З-502 | Customer returned 2 gearboxes | −20,000 | −16,000 | −4,000 |
| **Total** | | | | **80,000** | **56,000** | **24,000** |

The table shows the signed effect on totals. Enter **20000 and 16000 as positive amounts** for ВЗ-018 in the CSV. The operation **Возврат** applies the negative sign to both fields.

## Why the percentage rises

Each pump earns RUB 4,000 at a 40% margin. Each gearbox earns RUB 2,000 at a 20% margin. After a gearbox return, higher-margin pumps make up a larger share of revenue.

| Sample | Revenue excl. VAT (RUB) | Cost (RUB) | Gross profit (RUB) | Margin |
|---|---:|---:|---:|---:|
| No return, October | 100,000 | 72,000 | 28,000 | 28% |
| Two pumps, November | 80,000 | 60,000 | 20,000 | 25% |
| Two gearboxes, December | 80,000 | 56,000 | 24,000 | 30% |
| One of each, hypothetical | 80,000 | 58,000 | 22,000 | 27.5% |
| All items, hypothetical | 0 | 0 | 0 | Undefined |

December margin is (80,000 − 56,000) ÷ 80,000 × 100 = 30%. Use totals. Averaging item percentages can give a different result. Margin is undefined when revenue is zero or negative. Gross profit excludes other expenses and taxes.

The demo compares December sales with and without December returns. The Python comparison uses October as a separate baseline. Here the sales mix and amounts match across both months, so both checks yield **−RUB 4,000 and +2 percentage points**. They can differ with other data.

## Check with Python

Run from the repository root with Python 3.10 or newer. Both commands use the standard library.

```sh
python skills/one-c-financial-analyst/scripts/analyze.py skills/one-c-financial-analyst/sample.csv --period 2026-12 --compare 2026-10 --top 0
python skills/one-c-financial-analyst/scripts/analyze.py skills/one-c-financial-analyst/sample.csv --period 2026-12 --by order --order "З-502" --trace
```

Check `previous` and `current` against October and December. In `change`, expect `gross_profit = "-4000.00"` and `margin_pp = "2.00"`. The second command returns rows 8 and 9 in `trace`. Order З-502 itself retains a 20% margin. [Codex prompts and Excel output](skills.en.md#one-c-financial-analyst)

## Import

Keep the original export unchanged. Make a flat copy with one row per document item, using the [Russian template](sample.csv). Source field names depend on your 1C configuration. Match them by meaning.

| Example 1C field | CSV header | Sample value | Check |
|---|---|---|---|
| Период операции | Дата | 12.12.2026 | Return date. YYYY-MM-DD also works |
| Регистратор | Документ | ВЗ-018 | Preserve unique IDs and leading zeros |
| Заказ клиента | Заказ | З-502 | Optional. Use the same order ID for sale and return |
| Вид операции | Операция | Возврат | Продажа for a sale, Возврат for a customer return |
| Товар or артикул | Номенклатура | Редуктор | Matching values form a single group |
| Количество в единицах | Количество | 2 | Optional positive quantity, no unit suffix |
| Сумма без НДС | Выручка без НДС | 20000 | Revenue excluding VAT for the entire line |
| Себестоимость продаж | Себестоимость | 16000 | Actual cost reversal for the returned items |

```csv
Дата;Документ;Заказ;Операция;Номенклатура;Количество;Выручка без НДС;Себестоимость
12.12.2026;ВЗ-018;З-502;Возврат;Редуктор;2;20000;16000
```

- Remove subtotals. Check suspected duplicates before combining identical entries. A missing cost needs investigation. Multiplying line totals by quantity again inflates the result.
- Enter non-negative RUB totals with at most two decimal places. If returns have negative amounts in your source report, verify each reversal before normalizing the signs. The demo and the financial analysis skill assume RUB if the currency column is absent. If present, every row must identify Russian rubles, for example RUB, руб., ₽ or 643. A blank, foreign or mixed currency entry stops the calculation before filtering. There is no exchange rate conversion.
- Use at most one currency column. Accepted headers are **Валюта**, **Валюта документа**, **Валюта операции**, **Код валюты**, **Currency** and **Currency code**. If a row fails validation, check its amount and currency against the source document.
- Use UTF-8 or Windows-1251 text with a semicolon, tab or comma delimiter. The demo accepts CSV and TSV up to 5 MiB and 25,000 operations. Save spreadsheets as CSV without multiline fields. The [Python skill](skills/one-c-financial-analyst/SKILL.md) has separate XLSX support.

## Reconcile with 1C

1. Record the report variant, export date, organization, period, warehouses and filters. Use the same closed period after costing. A return may relate to an earlier sale. Filter each transaction by its own date.
2. Compare document and line counts, then compare sales and returns separately. Subtract refunds from revenue excluding VAT and cost reversals from the cost of sales. Their net difference is gross profit.
3. Check revenue, cost and gross profit to the kopeck. Compute the percentage from unrounded totals and use the same display precision. Record both amounts and the difference for each metric.
4. For a discrepancy, compare days, then documents and product rows. Inspect the first mismatch for currency, VAT, return signs, duplicates and period-end costing. Correct a copy and rerun before relying on the result.

## Implementation and limits

The [Russian classifier](assistant.js) uses character n-grams of length three to five, inverse document frequency, cosine similarity and five weighted nearest neighbours. It supports totals, return impact, top performers, losses, supporting documents and return amounts. Unusual wording can produce the wrong task. Check the selected scope and use explicit filters for dates, items and orders.

The [calculation module](ledger.js) validates rows and uses integer kopecks. The browser processes the file in memory without uploading it or calling an external language model. Downloads and printouts remain under your control. The demo and scripts have no direct 1C connection or write-back.

Codex may include prompts and command output in the conversation. Start with sample data. Remove unrelated fields, replace identifiers consistently and keep originals, mapping files and reports out of public repositories and GitHub discussions.

## Tests and build

The [test runner](test_all.py) runs each Python suite in a separate interpreter, then the JavaScript tests. Use Python 3.10+ and Node.js on your PATH (tested with Node.js 24). Substitute `py -3` on Windows or `python3` on macOS and Linux if needed.

```sh
python test_all.py
```

The runner installs nothing. Check the skipped count. For Excel coverage install the [shared dependencies](skills/one-c-financial-analyst/scripts/requirements.txt) separately in the same environment, then rerun the tests.

```sh
python -m pip install -r skills/one-c-financial-analyst/scripts/requirements.txt
```

After editing the demo sources, rebuild [demo.html](demo.html) with its script and style hashes. The second command checks only the web application, including five scenarios, import, rounding, invalid input, classification and reproducibility.

```sh
node bundle.js
node --test checks.test.js
```

[Reporting example in Russian](https://drandidis-ai.ru/solution-one-c.html#report-margin) · [Discuss a pilot](https://drandidis-ai.ru/solution-one-c.html#pilot)
