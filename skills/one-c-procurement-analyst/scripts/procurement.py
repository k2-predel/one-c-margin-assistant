"""Read-only purchase price audit for flat 1C exports. No network or live database access."""
from __future__ import annotations

import argparse
import json
import sys
from collections import defaultdict
from datetime import date
from decimal import Decimal as D, ROUND_HALF_UP
from fractions import Fraction
from itertools import groupby
from pathlib import Path
from statistics import median

from formats import day, lines, norm, number

HEADERS = {
    "date": ("дата", "дата документа", "date"),
    "doc": ("документ", "номер документа", "doc"),
    "supplier": ("поставщик", "контрагент", "supplier"),
    "sku": ("артикул", "код номенклатуры", "sku"),
    "item": ("номенклатура", "товар", "item"),
    "unit": ("единица", "единица измерения", "ед. изм.", "unit"),
    "qty": ("количество", "кол-во", "qty"),
    "amount": ("сумма без ндс", "сумма товара без ндс", "amount"),
    "freight": ("доставка без ндс", "транспортные расходы без ндс", "freight"),
    "location": ("место поставки", "склад", "location"),
    "terms": ("условия", "условия поставки", "terms"),
    "contract": ("договор", "номер договора", "contract"),
    "contract_price": ("цена по договору", "цена по договору без ндс", "договорная цена без ндс", "contract_price"),
    "valid_from": ("действует с", "начало действия", "valid_from"),
    "valid_to": ("действует по", "окончание действия", "valid_to"),
    "currency": ("валюта", "currency"),
    "operation": ("операция", "вид операции", "operation"),
}
REQUIRED = ("date", "doc", "supplier", "sku", "item", "unit", "qty", "amount")
CONTRACT = ("contract", "contract_price", "valid_from", "valid_to")
ZERO = D("0.00")
MAX_LINES = 25000
MAX_LINKS = 100000
MAX_RUB = D("9999999999999.99")
ABOVE, OK = "Сверх договора", "В рамках договора"
HIGH, NORMAL = "Дороже аналогов", "В пределах порога"
REVIEW, UNKNOWN = "Проверить договор", "Мало данных"


def identity(text):
    return " ".join(text.casefold().split())


def rounded(value, scale="0.01"):
    return value.quantize(D(scale), rounding=ROUND_HALF_UP)


def parse_date(text, contract=False):
    value = day(text)
    if contract and value == date.min:
        return None
    if value.year < 1900:
        raise ValueError("Нужна фактическая дата начиная с 1900 года.")
    return value


def unit_price(amount, qty):
    return rounded(amount / qty, "0.000001")


def mapping(header):
    if len(header) > 128:
        raise ValueError("Оставьте не более 128 столбцов.")
    fields = {}
    for key, variants in HEADERS.items():
        indices = [i for i, h in enumerate(header) if norm(h) in variants]
        if len(indices) > 1:
            raise ValueError(f"Неоднозначный столбец «{variants[0]}».")
        if indices:
            fields[key] = indices[0]
        elif key in REQUIRED:
            raise ValueError(f"Нужен столбец «{variants[0]}».")
    return fields


def parse(fields, n):
    for key in ("doc", "supplier", "sku", "item", "unit", "location", "terms", "contract"):
        value = fields.get(key, "")
        if (key in REQUIRED and not value) or len(value) > 200:
            raise ValueError(f"Проверьте «{HEADERS[key][0]}», до 200 знаков.")
    if norm(fields.get("currency", "RUB")) not in {"руб", "руб.", "rub", "рубль", "рубли", "₽", "643"}:
        raise ValueError("Поддерживаются только суммы в рублях. Проверьте валюту.")
    if norm(fields.get("operation", "закупка")) not in {
        "закупка", "покупка", "поступление", "поступление товаров", "приобретение товаров и услуг",
        "поступление товаров и услуг", "purchase"
    }:
        raise ValueError("Отберите только закупки. Сверьте возвраты и корректировки отдельно.")

    def get(key, parser, optional=False):
        if optional and not fields.get(key):
            return None
        try:
            return parser(fields[key])
        except ValueError as exc:
            raise ValueError(f"«{HEADERS[key][0]}» — {exc}") from exc

    qty = get("qty", lambda s: number(s, 3))
    amount = get("amount", number)
    freight = get("freight", number, True)
    price = get("contract_price", lambda s: number(s, 4), True)
    if not ZERO < qty < 10**11 or not ZERO < amount <= MAX_RUB:
        raise ValueError("Нужны положительные количество и сумма в пределах точности отчёта.")
    if freight is not None and freight > MAX_RUB:
        raise ValueError("Проверьте сумму доставки.")
    if price is not None and (price <= 0 or qty * price > MAX_RUB or not rounded(qty * price)):
        raise ValueError("Проверьте договорную цену и стоимость партии.")
    unit = fields["unit"]
    if norm(unit) in {"шт", "шт.", "штука", "штук", "штуки", "pc", "pcs"}:
        unit = "шт"
        if int(qty) != qty:
            raise ValueError("Количество в штуках должно быть целым.")
    when = get("date", parse_date)
    begin, end = (get(key, lambda s: parse_date(s, contract=True), True)
                  for key in ("valid_from", "valid_to"))
    if begin and end and begin > end:
        raise ValueError("Начало действия цены позже окончания.")
    r = {k: fields.get(k) or None for k in ("doc", "supplier", "sku", "item", "location", "terms", "contract")}
    r.update(line=n, date=when, unit=unit, qty=qty, amount=amount, freight=freight,
             spend=rounded(amount+(freight or ZERO)), contract_price=price, valid_from=begin, valid_to=end,
             contract_gap=ZERO, peer_gap=ZERO, peer_suppliers=0, unit_price=None, benchmark=None,
             delta_pct=None, status=None, reason=None, benchmark_amount=None)
    if r["spend"] > MAX_RUB:
        raise ValueError("Слишком большая сумма закупки.")
    if any(fields.get(k) for k in CONTRACT):
        r["unit_price"] = unit_price(amount, qty)
        if not all(r[k] is not None for k in CONTRACT):
            r.update(status=REVIEW, reason="Нужны номер договора, цена и обе даты её действия.")
        elif not begin <= when <= end:
            r.update(status=REVIEW, reason="Дата поставки вне срока действия договорной цены.")
        else:
            due = rounded(qty*price)
            diff = amount-due
            r.update(benchmark=price, benchmark_amount=due, contract_gap=max(ZERO, diff),
                     delta_pct=rounded(diff*100/due, "0.000001"),
                     status=ABOVE if diff > 0 else OK,
                     reason="Сверить спецификацию, скидку и первичные документы." if diff > 0
                     else "Сумма товара в пределах договорной цены.")
    elif any(r[k] is None for k in ("freight", "location", "terms")):
        r.update(status=UNKNOWN, reason="Для сравнения нужны место, условия и явная сумма доставки.")
    else:
        r["unit_price"] = unit_price(r["spend"], qty)
    return r


def read(path, sheet):
    src = lines(Path(path), sheet)
    seen, rows = {}, []
    try:
        header = next(src, None)
        if not header:
            raise ValueError("Пустой файл.")
        positions = mapping(header[1])
        for n, cells in src:
            if len(rows) >= MAX_LINES:
                raise ValueError("Оставьте не более 25 000 позиций.")
            if len(cells) != len(header[1]):
                raise ValueError(f"Строка {n}. Число ячеек отличается от заголовка.")
            try:
                row = parse({k: cells[i] for k, i in positions.items()}, n)
                key = (row["date"], *(identity(row[k]) for k in ("supplier", "doc", "sku")))
                if key in seen:
                    raise ValueError(f"Повтор пары документа и артикула из строки {seen[key]}. Сверьте партии.")
                seen[key] = n
                rows.append(row)
            except ValueError as exc:
                raise ValueError(f"Строка {n}. {exc}") from exc
    finally:
        src.close()
    if not rows:
        raise ValueError("Нет закупок под заголовком.")
    return rows


def group_key(row):
    return (row["qty"], *(identity(row[k]) for k in ("sku", "item", "unit", "location", "terms")))


def compare(row, history, refs, minimum, threshold, lower):
    # One benchmark observation per independent supplier identity, not per invoice.
    group = history.get(group_key(row), {})
    for supplier in [key for key, lot in group.items() if lot[0]["date"].toordinal() < lower]:
        del group[supplier]
    own = identity(row["supplier"])
    count = len(group) - int(own in group)
    row["peer_suppliers"] = count
    if count < minimum:
        row.update(status=UNKNOWN, reason=f"Других сопоставимых поставщиков за период — {count}, нужно {minimum}.")
        return
    snapshots = []
    for key, lot in group.items():
        if key == own:
            continue
        if len(refs)+len(lot) > MAX_LINKS:
            raise ValueError("Больше 100 000 связей. Сузьте период отчёта, артикул или поставщика.")
        # All quantities in this group match exactly. Average same-day lots before taking the median.
        snapshots.append(sum((Fraction(p["spend"]) for p in lot), Fraction(0))/len(lot))
        for peer in lot:
            refs.append(dict(line=row["line"], doc=row["doc"], supplier=row["supplier"], sku=row["sku"],
                             ref_line=peer["line"], ref_doc=peer["doc"], ref_supplier=peer["supplier"],
                             ref_date=peer["date"], ref_price=unit_price(peer["spend"], peer["qty"]),
                             ref_qty=peer["qty"], ref_spend=peer["spend"]))
    center = median(snapshots)
    # Round the reference invoice once to kopecks. Do not multiply a displayed unit price.
    kopecks, remainder = divmod(center.numerator*100, center.denominator)
    due = D(kopecks + int(2*remainder >= center.denominator)).scaleb(-2)
    diff = row["spend"] - due
    high = diff > 0 and diff*100 >= threshold*due
    row.update(status=HIGH if high else NORMAL,
               reason="Запросить актуальные предложения и сверить условия." if high
               else "Положительного отклонения на заданный порог нет.",
               benchmark=unit_price(due, row["qty"]), benchmark_amount=due,
               delta_pct=rounded(diff*100/due, "0.000001"), peer_gap=diff if high else ZERO)


def summary(rows):
    def count(*states):
        return sum(r["status"] in states for r in rows)
    return dict(positions=len(rows), spend=sum((r["spend"] for r in rows), ZERO),
                contract_count=count(ABOVE, OK), contract_flags=count(ABOVE),
                contract_gap=sum((r["contract_gap"] for r in rows), ZERO),
                peer_count=count(HIGH, NORMAL), peer_flags=count(HIGH),
                peer_gap=sum((r["peer_gap"] for r in rows), ZERO), unchecked=count(UNKNOWN, REVIEW),
                incomplete_contracts=count(REVIEW), missing_freight=sum(r["freight"] is None for r in rows))


def encode(value):
    if isinstance(value, D):
        return format(value, "f")
    return value.isoformat()


def analyze(path, start=None, end=None, *, lookback_days=90, min_suppliers=2, threshold_pct="5",
            supplier=None, sku=None, sheet=None):
    if type(lookback_days) is not int or not 1 <= lookback_days <= 3650:
        raise ValueError("Окно сравнения от 1 до 3650 дней.")
    if type(min_suppliers) is not int or not 2 <= min_suppliers <= 100:
        raise ValueError("Нужно от 2 до 100 других поставщиков.")
    threshold = number(str(threshold_pct), 2)
    if threshold > 10000:
        raise ValueError("Допустимый порог от 0 до 10 000 процентов.")
    data = sorted(read(path, sheet), key=lambda x: (x["date"], x["line"]))
    start = parse_date(start) if start else data[0]["date"]
    end = parse_date(end) if end else data[-1]["date"]
    if start > end:
        raise ValueError("Начало периода позже окончания.")
    history = defaultdict(dict)
    results, references = [], []
    by_supplier = defaultdict(list)
    for when, items in groupby(data, key=lambda x: x["date"]):
        if when > end:
            break
        if (start-when).days > lookback_days:
            continue
        batch = list(items)
        # Only earlier calendar days can be used for a comparison, regardless of source order.
        for r in batch:
            if when < start or (sku and identity(r["sku"]) != identity(sku)):
                continue
            if supplier and identity(r["supplier"]) != identity(supplier):
                continue
            if not r["status"]:
                compare(r, history, references, min_suppliers, threshold, when.toordinal()-lookback_days)
            results.append(r)
            by_supplier[identity(r["supplier"])].append(r)
        for r in batch:
            if r["status"] in (ABOVE, REVIEW) or any(r[k] is None for k in ("freight","location","terms")):
                continue
            key = group_key(r)
            name = identity(r["supplier"])
            records = history[key]
            if name not in records or records[name][0]["date"] != when:
                records[name] = []
            records[name].append(r)
    if not results:
        raise ValueError("В выборке нет закупок. Проверьте период и фильтры.")
    totals = summary(results)
    if totals["spend"] > MAX_RUB:
        raise ValueError("Суммы превышают точность отчёта. Сузьте период.")
    results.sort(key=lambda r: (-r["contract_gap"], -r["peer_gap"], -r["spend"], r["line"]))
    suppliers = [dict(supplier=g[0]["supplier"], **summary(g)) for g in by_supplier.values()]
    suppliers.sort(key=lambda s: (-s["contract_gap"], -s["peer_gap"], -s["spend"]))
    ranks = {r["line"]: i for i,r in enumerate(results)}
    references.sort(key=lambda ref: (ranks[ref["line"]],ref["ref_line"]))
    report = dict(start=start, end=end, lookback_days=lookback_days, threshold_pct=threshold,
                  min_suppliers=min_suppliers, totals=totals, currency="RUB", rows=results,
                  suppliers=suppliers, references=references, history_start=data[0]["date"])
    return json.loads(json.dumps(report, default=encode, ensure_ascii=False))


def main():
    p = argparse.ArgumentParser(description="Сверка закупок из 1С по договорам и предыдущим поставкам.")
    p.add_argument("file", type=Path)
    p.add_argument("--start", help="Дата начала целевой выборки включительно.")
    p.add_argument("--end", help="Дата окончания целевой выборки включительно.")
    p.add_argument("--lookback-days", type=int, default=90, help="Глубина поиска прошлых закупок в днях.")
    p.add_argument("--min-suppliers", type=int, default=2, help="Минимум других поставщиков (от 2).")
    p.add_argument("--threshold-pct", default="5", help="Порог отклонения для аналогов, проценты.")
    p.add_argument("--supplier")
    p.add_argument("--sku")
    p.add_argument("--sheet")
    p.add_argument("--xlsx", type=Path, help="Новый файл Excel со всеми строками отчёта.")
    p.add_argument("--top", type=int, default=5, help="Строк каждого вида в консоли, 0–100.")
    p.add_argument("--trace", action="store_true", help="Показать до 100 строк, обосновывающих видимые сравнения.")
    opts = vars(p.parse_args())
    path, top, trace, dest = (opts.pop(k) for k in ("file", "top", "trace", "xlsx"))
    if not 0 <= top <= 100:
        p.error("--top от 0 до 100")
    try:
        report = analyze(path, **opts)
        if dest:
            from workbook import export_xlsx
            export_xlsx(dest, report)
        for key in ("rows", "suppliers"):
            report[key + "_count"] = len(report[key])
            report[key] = report[key][:top]
        ids = {row["line"] for row in report["rows"]}
        report["references_count"] = len(report["references"])
        report["references"] = [r for r in report["references"] if r["line"] in ids][:100] if trace else []
        print(json.dumps(report, ensure_ascii=False, indent=2))
    except (ValueError, OSError, ImportError, OverflowError) as exc:
        p.exit(2, f"Ошибка. {exc}\n")


if __name__ == "__main__":
    main()
