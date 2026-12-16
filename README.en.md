# Gross margin assistant for 1C exports

[Русский](README.md) · [Sample CSV](sample.csv) · [Drandidis-AI demonstration](https://drandidis-ai.ru/solution-one-c.html#report-margin)

Download [demo.html](demo.html) and open it locally in a modern browser. Alternatively, open `index.html` in the complete project folder. The interface and the question classifier use Russian. No server, API key, installation or connection to a live 1C database is needed.

## Reproduce the example

Choose **Два насоса** (two pumps), then **Два редуктора** (two gearboxes). Revenue excluding VAT drops from RUB 100,000 to RUB 80,000 in both cases. The original gross profit of RUB 28,000 falls to either RUB 20,000 or RUB 24,000. Margin moves from 28% to 25% or 30%. Returning the lower-margin item increases the remaining margin percentage even as gross profit falls.

Ask **Какая маржа по заказам?** for margin by order or **Откуда цифры?** to see source rows. Select the item or order to inspect the ledger entries. Filters apply to transaction dates. A return may originate from an earlier period.

## Import

Use the Russian headers in [sample.csv](sample.csv). Export one line per document and product, without subtotal rows. Required columns are date (DD.MM.YYYY or YYYY-MM-DD), document, operation (Продажа for sale or Возврат for return), product, line revenue excluding VAT and line cost. Order and quantity are optional. Both money fields use non-negative RUB amounts for the entire row, including returns. The operation supplies the sign for both. Use the actual reversal of cost for returns.

The parser accepts UTF-8 and Windows-1251 text, with semicolon, tab or comma delimiters. Maximum size is 5 MiB and 25,000 records. Multiline fields and native Excel files are unsupported. Gross margin is gross profit divided by net revenue. A nonpositive denominator produces an undefined result.

## Implementation and limits

A local nearest-neighbour classifier, trained on labelled Russian questions using character n-grams, chooses among six tasks. It can misclassify unusual phrasing. Use explicit filters for exact scopes. Arithmetic operates on integer kopecks in a separate module. The app does not call an LLM, store uploads or write back to 1C. Use anonymized data and verify the report against the same accounting period in 1C.

Run `node bundle.js` to rebuild the portable page and `node --test checks.test.js` to check the data import, calculations, classification and build. Tested on Node.js 24 with no third-party packages.
