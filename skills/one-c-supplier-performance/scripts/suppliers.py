"""Reconstruct delivery performance at a fixed cutoff. Local 1C exports only."""
from __future__ import annotations

import argparse
import json
import sys
from collections import defaultdict
from contextlib import closing
from datetime import date
from decimal import Decimal, ROUND_HALF_UP, localcontext
from pathlib import Path

from formats import day, lines, norm, number

ZERO, CENT = Decimal(0), Decimal("0.01")
ORDER, RECEIVE, RETURN = "Заказ", "Поступление", "Возврат"
OPS = (ORDER, RECEIVE, RETURN)
HEADER = ("тип", "дата", "код строки", "поставщик", "заказ", "позиция", "документ",
          "артикул", "номенклатура", "единица", "количество", "срок", "цена без ндс")


def rub(value):
    return value.quantize(CENT, rounding=ROUND_HALF_UP)


def ratio(n, d):
    return Decimal(n) / d if d else None


def read(path, cutoff, sheet):
    company = None
    ids, products, identifiers, rows = set(), {}, {}, []
    skipped = 0
    with closing(lines(Path(path), sheet)) as iterator:
        _, header = next(iterator, (0, []))
        keys = list(map(norm, header))
        if "" in keys or len(keys) != len(set(keys)):
            raise ValueError("Проверьте пустые и повторяющиеся названия столбцов.")
        missing = [k for k in HEADER if k not in keys]
        if missing:
            raise ValueError("Добавьте столбцы " + ", ".join(missing))
        for line, cells in iterator:
            try:
                if len(cells) != len(keys):
                    raise ValueError("число полей отличается от заголовка")
                r = dict(zip(keys, cells))
                when = day(r["дата"])
                if when > cutoff:
                    skipped += 1
                    continue
                if any(not r[k] for k in HEADER[:11]):
                    raise ValueError("заполните все поля операции до количества включительно")
                if any(len(r.get(k, "")) > 256 for k in HEADER + ("организация",)):
                    raise ValueError("слишком длинное поле, предел 256 символов")
                op = next((o for o in OPS if norm(r["тип"]) == norm(o)), None)
                if not op:
                    raise ValueError("допустимы Заказ, Поступление и Возврат")
                if norm(r.get("валюта", "RUB")) not in ("rub", "руб", "руб.", "₽", "643"):
                    raise ValueError("цены должны быть в рублях")
                org = r.get("организация", "Организация не указана")
                if not org or company is not None and norm(org) != norm(company):
                    raise ValueError("выберите одну организацию и заполните все строки")
                company = company or org
                uid, supplier, order, pos, doc, sku, name, unit = (r[k] for k in HEADER[2:10])
                if norm(uid) in ids:
                    raise ValueError("дублируется код строки")
                ids.add(norm(uid))
                for key, s in (((), supplier), ((supplier,), order), ((supplier, order), pos)):
                    if identifiers.setdefault((key, norm(s)), s) != s:
                        raise ValueError("различается написание поставщика, заказа или позиции")
                signature = (sku, norm(name), norm(unit))
                if products.setdefault(norm(sku), signature) != signature:
                    raise ValueError("проверьте написание артикула, название и единицу")
                qty = number(r["количество"], digits=3)
                if not qty or norm(unit).rstrip(".") in ("шт", "штук", "штука", "ед") and qty % 1:
                    raise ValueError("нужны положительные количества, для штук целые")
                due, price = "", None
                if op == ORDER:
                    due = day(r["срок"])
                    price = number(r["цена без ндс"])
                    if due < when or not price:
                        raise ValueError("проверьте срок заказа и положительную цену")
                    due = due.isoformat()
                elif r["срок"] or r["цена без ндс"]:
                    raise ValueError("срок и цену заполняйте только для заказа")
                rows.append(dict(line=line, id=uid, operation=op, date=when.isoformat(),
                                 supplier=supplier, order=order, position=pos, doc=doc, sku=sku,
                                 name=name, unit=unit, quantity=qty, due=due, price=price))
            except ValueError as exc:
                raise ValueError(f"Строка {line}. {exc}") from exc
    if not rows:
        raise ValueError("Нет операций к дате среза.")
    # With dates but no times, count receipts before returns on the same day.
    rows.sort(key=lambda r: (r["date"], OPS.index(r["operation"]), r["id"]))
    return company, rows, skipped


def position(events, as_of, checks):
    orders = [e for e in events if e["operation"] == ORDER]
    if len(orders) != 1:
        line = (orders[1] if orders else events[0])["line"]
        raise ValueError(f"Строка {line}. Для позиции нужен ровно один исходный заказ.")
    base = orders[0]
    r = {k: base[k] for k in ("supplier", "order", "position", "sku", "name", "unit",
                              "date", "due", "price", "quantity")}
    qty, due, price = r["quantity"], r["due"], r["price"]
    first = full = ""
    received = returned = by_due = ZERO
    for e in events:
        if e["operation"] == ORDER:
            continue
        if e["date"] < r["date"] or e["sku"] != r["sku"]:
            raise ValueError(f"Строка {e['line']}. Сверьте дату и артикул с исходным заказом.")
        if e["operation"] == RECEIVE:
            received += e["quantity"]
            first = first or e["date"]
            if received >= qty and not full:
                full = e["date"]
        else:
            returned += e["quantity"]
            if returned > received:
                raise ValueError(f"Строка {e['line']}. Возврат превышает полученное на эту дату.")
        if e["date"] <= due:
            by_due = received - returned
    net = received - returned
    matured = due <= as_of
    met = by_due >= qty if matured else None
    delay = short = gap = None
    if matured:
        delay = max(0, (date.fromisoformat(full or as_of) - date.fromisoformat(due)).days)
        short = max(ZERO, qty - received)
        gap = max(ZERO, qty - net)
    r.update(received=received, returned=returned, net=net, first_date=first, full_date=full,
             on_due=by_due if matured else None, met=met, delay=delay, short=short, gap=gap,
             short_value=rub(short * price) if matured else None,
             gap_value=rub(gap * price) if matured else None)

    def warn(issue, action):
        checks.append(dict(supplier=r["supplier"], order=r["order"], position=r["position"],
                           issue=issue, action=action))

    if short:
        status = "Недопоставка" if received else "Нет поставки"
        action = "Запросить дату отгрузки остатка и сверить документы приёмки."
        warn(status, action)
    elif gap:
        status = "Остаток после возврата"
        action = "Уточнить замену или возврат денег. Проверить причину возврата."
    elif not matured:
        status, action = "Срок впереди", "Проверить график до наступления срока."
    elif not met and full and full <= due:
        status = "Замена после срока"
        action = "Сверить дату возврата и срок замены. Первоначальная партия пришла вовремя."
    elif not met:
        status, action = "Довезли после срока", "Уточнить причину нарушения срока и меры на следующий заказ."
    elif returned:
        status, action = "В срок, есть возврат", "Сверить акт возврата и документ замены."
    else:
        status, action = "В срок полностью", "Сверить с графиком следующей партии."
    if matured and not met and not short:
        warn("На дату срока не хватало товара", "Сопоставить даты приёмки и возвратов со сроком позиции.")
    if returned:
        warn("Есть возврат", "Проверить причину, замену и корректировку. Возврат сам по себе не подтверждает брак.")
    if net > qty:
        warn("Превышение заказа", "Проверить дубли приёмки и согласование дополнительной партии.")
        if met:
            action = "Сверить превышение заказа с документами."
    return dict(r, status=status, action=action)


def summarize(items):
    orders = defaultdict(list)
    for r in items:
        orders[r["supplier"], r["order"]].append(r["met"])
    closed = [flags for flags in orders.values() if None not in flags]
    success = sum(all(flags) for flags in closed)
    lines_due = [r for r in items if r["met"] is not None]

    def value(key):
        return sum((rub(r[key] * r["price"]) for r in lines_due), ZERO)

    ordered, received, returned = (value(k) for k in ("quantity", "received", "returned"))
    filled = sum((rub(min(r["quantity"], r["received"]) * r["price"]) for r in lines_due), ZERO)
    early = sum(bool(r["first_date"]) and r["first_date"] <= r["due"] for r in lines_due)
    return dict(orders=len(orders), due=len(closed), success=success, late=len(closed) - success,
                pending=len(orders) - len(closed), otif=ratio(success, len(closed)), lines=len(lines_due),
                short_lines=sum(r["short"] > 0 for r in lines_due),
                worst_days=max((r["delay"] for r in lines_due), default=0),
                ordered_value=ordered, received_value=received, returned_value=returned,
                short_value=sum((r["short_value"] for r in lines_due), ZERO),
                gap_value=sum((r["gap_value"] for r in lines_due), ZERO),
                on_time_rate=ratio(early, len(lines_due)), fill_rate=ratio(filled, ordered),
                return_rate=ratio(returned, received))


def rankings(items, minimum):
    groups = defaultdict(list)
    for r in items:
        groups[r["supplier"]].append(r)
    table = []
    for supplier, group in groups.items():
        s = summarize(group)
        if s["short_lines"]:
            action = "Согласовать срок закрытия недопоставок."
        elif s["gap_value"]:
            action = "Сверить замены после возвратов."
        elif s["late"]:
            action = "Разобрать нарушения по позициям заказа."
        elif s["returned_value"]:
            action = "Проверить причины возвратов."
        elif s["due"] < minimum:
            action = "Недостаточно заказов для сравнения."
        else:
            action = "Сверить стабильность на следующем периоде."
        table.append(dict(s, supplier=supplier, rank=None, action=action))
    table.sort(key=lambda s: (s["due"] < minimum, -(s["otif"] or ZERO), -s["due"], s["supplier"]))
    for i, s in enumerate(table):
        if s["due"] >= minimum:
            s["rank"] = table[i-1]["rank"] if i and table[i-1]["otif"] == s["otif"] else i+1
    return table


def price_changes(items, checks):
    series = defaultdict(lambda: defaultdict(list))
    for r in items:
        series[r["supplier"], r["sku"]][r["date"]].append(r)
    changes = []
    for (supplier, sku), dates in sorted(series.items()):
        if len(dates) < 2:
            continue
        first, last = min(dates), max(dates)
        line = dates[last][0]

        def weighted(d):
            q = sum(r["quantity"] for r in dates[d])
            return sum(r["quantity"] * r["price"] for r in dates[d]), q

        v0, q0 = weighted(first)
        v1, q1 = weighted(last)
        # Cross-products avoid drift from rounded unit prices.
        diff = v1 * q0 - v0 * q1
        changes.append(dict(supplier=supplier, sku=sku, name=line["name"], unit=line["unit"],
                            first_date=first, last_date=last, first_price=v0/q0, last_price=v1/q1,
                            change=diff/(v0*q1), quantity=q1, impact=rub(diff/q0)))
        if diff > 0:
            checks.append(dict(supplier=supplier, order="", position="", issue="Рост цены по артикулу " + sku,
                               action="Сравнить объёмы партии, доставку, комплектацию и условия оплаты."))
    return sorted(changes, key=lambda p: (-p["impact"], p["supplier"], p["sku"]))


def analyze(path, as_of, min_orders=3, sheet=None):
    if type(min_orders) is not int or not 1 <= min_orders <= 10000:
        raise ValueError("Минимум для рейтинга от 1 до 10 000 заказов.")
    with localcontext() as ctx:
        ctx.prec = 128
        cutoff = day(as_of)
        company, rows, skipped = read(path, cutoff, sheet)
        groups = defaultdict(list)
        for e in rows:
            groups[e["supplier"], e["order"], e["position"]].append(e)
        checks = []
        items = [position(groups[key], cutoff.isoformat(), checks) for key in sorted(groups)]
        items.sort(key=lambda r: (r["met"] is None, -(r["gap_value"] or ZERO), r["met"] is True,
                                  r["due"], r["supplier"], r["order"], r["position"]))
        totals = summarize(items)
        suppliers = rankings(items, min_orders)
        prices = price_changes(items, checks)
        if skipped:
            checks.append(dict(supplier="", order="", position="", issue=f"За датой среза строк — {skipped}",
                               action="Будущие операции не входят в расчёт. Проверьте дату среза."))
        for s in suppliers:
            if s["rank"] is None:
                checks.append(dict(supplier=s["supplier"], order="", position="", issue="Малая выборка",
                                   action=f"Для рейтинга нужно заказов с наступившими сроками — {min_orders}."))
        return dict(as_of=cutoff.isoformat(), company=company, currency="RUB", min_orders=min_orders,
                    skipped=skipped, rows=rows, items=items, suppliers=suppliers,
                    prices=prices, totals=totals, checks=checks)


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
    p = argparse.ArgumentParser(description="Рейтинг поставщиков по своевременности и полноте заказов из 1С.")
    p.add_argument("file", type=Path)
    p.add_argument("--as-of", required=True, help="Срез на конец дня ГГГГ-ММ-ДД.")
    p.add_argument("--min-orders", type=int, default=3, help="Минимум заказов для участия в рейтинге.")
    p.add_argument("--sheet", help="Название листа XLSX.")
    p.add_argument("--top", type=int, default=5, help="Строк каждого списка в консоли, 0–100.")
    p.add_argument("--xlsx", type=Path, help="Имя нового отчёта с полной детализацией.")
    opts = p.parse_args()
    if not 0 <= opts.top <= 100:
        p.error("--top от 0 до 100")
    try:
        report = analyze(opts.file, opts.as_of, opts.min_orders, opts.sheet)
        if opts.xlsx:
            export(opts.xlsx, report)
        if not opts.top:
            report.pop("company")
        for key in ("suppliers", "items", "prices", "rows", "checks"):
            report[key + "_count"] = len(report[key])
            report[key] = report[key][:opts.top]
        print(json.dumps(report, ensure_ascii=False, indent=2, default=decimal_text))
    except (ValueError, OSError, ImportError, ArithmeticError) as exc:
        p.exit(2, f"Ошибка. {exc}\n")


if __name__ == "__main__":
    main()
