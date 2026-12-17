"""Reconcile two 1C sales periods at customer × SKU level. No network access."""
from __future__ import annotations

import argparse
import json
import sys
from collections import defaultdict
from contextlib import closing
from decimal import Decimal, ROUND_HALF_UP, localcontext
from pathlib import Path

from formats import day, lines, norm, number

ZERO = Decimal("0")
CENT = Decimal("0.01")
BASE, NOW = "База", "Отчёт"
SALE, RETURN = "Продажа", "Возврат"
REQUIRED = ("дата", "код строки", "документ", "клиент", "артикул", "номенклатура",
            "единица", "операция", "количество", "выручка без ндс")
LABELS = {
    "volume": "Количество у прежних покупателей",
    "price": "Цена до скидок",
    "discount": "Изменение суммы скидок",
    "lost_customer": "Клиенты без покупок в отчёте",
    "new_customer": "Клиенты без покупок в базе",
    "lost_pair": "Перестали брать отдельный товар",
    "new_pair": "Добавили товар в закупку",
    "refund": "Изменение возвратов",
}
SALES_KEYS = ("base_sales", "sales", "base_returns", "returns")
ADDITIVE = SALES_KEYS + tuple(LABELS)


def stockout(value):
    if not value:
        return None
    key = norm(value)
    if key in ("да", "true", "1"):
        return True
    if key in ("нет", "false", "0"):
        return False
    raise ValueError("в поле «Дефицит» укажите Да, Нет или оставьте его пустым")


def read(path, sheet, first, last, start, end):
    ids, products, buyers, rows = set(), {}, {}, []
    company = None
    with closing(lines(Path(path), sheet)) as iterator:
        _, header = next(iterator, (0, []))
        keys = list(map(norm, header))
        if "" in keys or len(set(keys)) != len(keys):
            raise ValueError("Проверьте пустые и повторяющиеся заголовки.")
        missing = [k for k in REQUIRED if k not in keys]
        if missing:
            raise ValueError("Добавьте столбцы " + ", ".join(missing))
        discounts = "скидка" in keys
        for line, cells in iterator:
            try:
                if len(cells) != len(keys):
                    raise ValueError("число полей отличается от заголовка")
                r = dict(zip(keys, cells))
                date = day(r["дата"])
                if first <= date <= last:
                    period = BASE
                elif start <= date <= end:
                    period = NOW
                else:
                    continue
                if any(not r[k] for k in REQUIRED):
                    raise ValueError("заполните все обязательные поля")
                if any(len(r[k]) > 256 for k in REQUIRED[1:7] + ("организация",) if k in r):
                    raise ValueError("слишком длинное обозначение, предел 256 символов")
                if norm(r.get("валюта", "RUB")) not in ("rub", "руб", "руб.", "₽", "643"):
                    raise ValueError("все суммы должны быть в рублях")
                org = r.get("организация", "Организация не указана")
                if not org or company is not None and norm(org) != norm(company):
                    raise ValueError("выберите одну организацию и заполните все строки")
                company = company or org
                uid, doc, customer, sku, name, unit = (r[k] for k in REQUIRED[1:7])
                if norm(uid) in ids:
                    raise ValueError("повтор кода строки, проверьте объединение выгрузок")
                ids.add(norm(uid))
                if buyers.setdefault(norm(customer), customer) != customer:
                    raise ValueError("проверьте написание идентификатора клиента")
                definition = (sku, norm(name), norm(unit))
                if products.setdefault(norm(sku), definition) != definition:
                    raise ValueError("проверьте написание артикула, название и единицу")
                op = {"продажа": SALE, "возврат": RETURN}.get(norm(r["операция"]))
                if not op:
                    raise ValueError("операция должна быть Продажа или Возврат")
                qty = number(r["количество"], digits=3)
                if not qty or norm(unit).rstrip(".") in ("шт", "штука", "штук", "ед") and qty % 1:
                    raise ValueError("количество должно быть положительным, для штук целым")
                revenue = number(r["выручка без ндс"])
                discount = number(r["скидка"]) if discounts else None
                if op == RETURN and discount:
                    raise ValueError("для возврата нужна фактическая сумма возврата и нулевая скидка")
                rows.append(dict(line=line, period=period, date=date.isoformat(), doc=doc, id=uid,
                                 customer=customer, sku=sku, name=name, unit=unit, operation=op,
                                 quantity=qty, revenue=revenue, discount=discount,
                                 net=revenue if op == SALE else -revenue,
                                 stockout=stockout(r.get("дефицит"))))
            except ValueError as exc:
                raise ValueError(f"Строка {line}. {exc}") from exc
    if len({r["period"] for r in rows}) != 2:
        raise ValueError("Нужны операции за оба периода. Проверьте границы и полноту выгрузки.")
    return sorted(rows, key=lambda r: (r["date"], r["id"])), company, discounts


def finish(r):
    r["base"] = r["base_sales"] - r["base_returns"]
    r["current"] = r["sales"] - r["returns"]
    r["delta"] = r["current"] - r["base"]
    r["rate"] = r["delta"] / r["base"] if r["base"] > 0 else None
    if sum((r[k] or ZERO) for k in LABELS) != r["delta"]:
        raise ArithmeticError("Сумма факторов не совпала с изменением выручки.")
    return r


def for_pair(rows, buyers, discounts, checks):
    first = rows[0]
    r = {k: first[k] for k in ("customer", "sku", "name", "unit")}
    buyer = r["customer"]
    r.update(dict.fromkeys(ADDITIVE + ("base_qty", "qty"), ZERO))
    d0 = d1 = ZERO
    for line in rows:
        old = line["period"] == BASE
        if line["operation"] == RETURN:
            r["base_returns" if old else "returns"] += line["revenue"]
        else:
            r["base_sales" if old else "sales"] += line["revenue"]
            r["base_qty" if old else "qty"] += line["quantity"]
            if old:
                d0 += line["discount"] or ZERO
            else:
                d1 += line["discount"] or ZERO
    q0, q1 = r["base_qty"], r["qty"]
    gross0, gross1 = r["base_sales"] + d0, r["sales"] + d1
    r["base_price"] = (gross0 / q0).quantize(Decimal(".0001"), ROUND_HALF_UP) if q0 else None
    r["unit_price"] = (gross1 / q1).quantize(Decimal(".0001"), ROUND_HALF_UP) if q1 else None
    r["refund"] = r["base_returns"] - r["returns"]
    if not discounts:
        r["discount"] = None

    def warn(issue, action):
        checks.append(dict(customer=buyer, sku=r["sku"], issue=issue, action=action))

    if q0 and q1:
        r["status"] = "Покупки в обоих периодах"
        # Price absorbs the rounding residual. Never use the rounded display price here.
        r["volume"] = ((q1 - q0) * gross0 / q0).quantize(CENT, ROUND_HALF_UP)
        r["price"] = gross1 - gross0 - r["volume"]
        if discounts:
            r["discount"] = d0 - d1
        if r["volume"] < 0:
            warn("Снизилось количество", "Сверить график поставок, отмены и наличие товара.")
        if r["price"] < 0:
            warn("Снизилась средняя цена", "Сверить прайс, условия договора и состав отгрузок.")
        if d1 > d0:
            warn("Увеличилась сумма скидок", "Сравнить скидку на единицу и объём закупки.")
    elif q0:
        if buyer in buyers[NOW]:
            r["lost_pair"] = -r["base_sales"]
            r["status"] = "Без повторной покупки товара"
            warn(r["status"], "Проверить замену артикула и план следующей поставки.")
        else:
            r["lost_customer"] = -r["base_sales"]
            r["status"] = "Клиент не покупал в отчёте"
            warn(r["status"], "Проверить цикл заказа и идентификатор клиента. Уход не подтверждён.")
    elif q1:
        if buyer in buyers[BASE]:
            r["new_pair"] = r["sales"]
            r["status"] = "Товар добавлен к закупке"
        else:
            r["new_customer"] = r["sales"]
            r["status"] = "Клиент покупал только в отчёте"
    else:
        r["status"] = "Только возвраты"
    if any(line["operation"] == RETURN for line in rows):
        warn("Есть возвраты", "Сопоставить с исходными отгрузками, включая более ранние периоды.")
    if any(line["stockout"] for line in rows):
        warn("Выгрузка отмечает дефицит", "Сверить даты отсутствия и отказы. Сумма упущенных продаж неизвестна.")
    if any(line["operation"] == SALE and not line["revenue"] for line in rows):
        warn("Отгрузка по нулевой цене", "Проверить акции, образцы и заполнение суммы продажи.")
    return finish(r)


def rollup(parts, discounts, keys=()):
    summary = {key: sum((r[key] or ZERO for r in parts), ZERO) for key in ADDITIVE}
    if not discounts:
        summary["discount"] = None
    for key in keys:
        summary[key] = parts[0][key]
    if "sku" in keys:
        for key in ("base_qty", "qty"):
            summary[key] = sum((r[key] for r in parts), ZERO)
    return finish(summary)


def order(r):
    return r["delta"], r.get("customer", ""), r.get("sku", "")


def analyze(path, base_start, base_end, start, end, sheet=None):
    first, last, start, end = map(day, (base_start, base_end, start, end))
    if not first <= last < start <= end:
        raise ValueError("Базовый период должен закончиться до начала отчётного. Проверьте даты.")
    with localcontext() as ctx:
        ctx.prec = 128
        rows, company, discounts = read(path, sheet, first, last, start, end)
        checks = []
        if (last - first) != (end - start):
            checks.append(dict(customer="", sku="", issue="Разная длина периодов в днях",
                               action="Сверить график работы и сравнить сопоставимые интервалы. Суммы не пересчитаны на день."))
        if not discounts:
            checks.append(dict(customer="", sku="", issue="Нет колонки скидок",
                               action="Цена учитывает скидки. Для отдельной оценки выгрузить их суммы."))
        buyers, grouped = {BASE: set(), NOW: set()}, defaultdict(list)
        for r in rows:
            grouped[r["customer"], r["sku"]].append(r)
            if r["operation"] == SALE:
                buyers[r["period"]].add(r["customer"])
        pairs = sorted((for_pair(grouped[key], buyers, discounts, checks) for key in sorted(grouped)), key=order)
        by_customer, by_product = defaultdict(list), defaultdict(list)
        for pair in pairs:
            by_customer[pair["customer"]].append(pair)
            by_product[pair["sku"]].append(pair)
        customers = sorted((rollup(g, discounts, ("customer",)) for g in by_customer.values()), key=order)
        products = sorted((rollup(g, discounts, ("sku", "name", "unit")) for g in by_product.values()), key=order)
        totals = rollup(pairs, discounts)
        for period, key in ((BASE, "base"), (NOW, "current")):
            if totals[key] != sum(r["net"] for r in rows if r["period"] == period):
                raise ArithmeticError("Итог периода расходится с суммой операций.")
        labels = dict(LABELS)
        if not discounts:
            labels["price"] = "Фактическая цена со скидками"
        factors = [dict(key=k, label=label, value=totals[k]) for k, label in labels.items()]
        return dict(base_start=first.isoformat(), base_end=last.isoformat(),
                    start=start.isoformat(), end=end.isoformat(), company=company, currency="RUB",
                    discounts=discounts, totals=totals, factors=factors, customers=customers,
                    products=products, pairs=pairs, rows=rows, checks=checks)


def export(path, report):
    from workbook import write_workbook
    target = Path(path)
    if target.suffix.lower() != ".xlsx":
        raise ValueError("Укажите новое имя отчёта с расширением .xlsx.")
    try:
        stream = target.open("xb")
    except FileExistsError:
        raise ValueError("Отчёт уже существует. Укажите новое имя.") from None
    try:
        with stream:
            write_workbook(stream, report)
    except Exception:
        target.unlink(missing_ok=True)
        raise


def decimal_text(value):
    if value.as_tuple().exponent < -12:
        with localcontext() as ctx:
            ctx.prec = 128
            return format(value.quantize(Decimal("1e-12")).normalize(), "f")
    return format(value, "f")


def main():
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8")
    p = argparse.ArgumentParser(description="Изменение выручки без НДС между двумя периодами.")
    p.add_argument("file", type=Path)
    for key, label in (("base-start", "Начало базы"), ("base-end", "Конец базы"),
                       ("start", "Начало отчёта"), ("end", "Конец отчёта")):
        p.add_argument("--" + key, required=True, help=label + " включительно, ГГГГ-ММ-ДД.")
    p.add_argument("--sheet", help="Название листа XLSX.")
    p.add_argument("--top", type=int, default=5, help="Строк каждого списка в консоли, 0–100.")
    p.add_argument("--xlsx", type=Path, help="Новый отчёт Excel с полной детализацией.")
    opts = p.parse_args()
    if not 0 <= opts.top <= 100:
        p.error("--top от 0 до 100")
    try:
        report = analyze(opts.file, opts.base_start, opts.base_end, opts.start, opts.end, opts.sheet)
        if opts.xlsx:
            export(opts.xlsx, report)
        if not opts.top:
            report.pop("company")
        for key in ("customers", "products", "pairs", "rows", "checks"):
            report[key + "_count"] = len(report[key])
            report[key] = report[key][:opts.top]
        print(json.dumps(report, ensure_ascii=False, indent=2, default=decimal_text))
    except (ValueError, OSError, ImportError, ArithmeticError) as exc:
        p.exit(2, f"Ошибка. {exc}\n")


if __name__ == "__main__":
    main()
