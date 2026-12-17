"""Local weekly demand baseline and time-phased replenishment from 1C exports."""
from __future__ import annotations

import argparse
import json
import sys
from collections import defaultdict
from contextlib import closing
from datetime import date, timedelta
from decimal import Decimal, ROUND_HALF_UP, localcontext
from pathlib import Path

from formats import day, lines, norm, number

ZERO, CENT = Decimal(0), Decimal(".01")
HEADER = ("тип", "дата", "артикул", "номенклатура", "единица", "количество", "дефицит",
          "резерв", "срок поставки", "страховой запас", "кратность", "минимальная партия",
          "цена закупки", "поставщик", "документ")
ALLOWED = {"остаток": HEADER[7:14], "продажа": ("дефицит",), "поставка": ("документ",)}


def quantity(s, unit):
    q = number(s, digits=3)
    if norm(unit).rstrip(".") in ("шт", "штук", "штука", "ед") and q % 1:
        raise ValueError("для штучного товара нужны целые количества")
    return q


def read(path, as_of, sheet):
    products, onhand, history, deliveries = {}, {}, {}, {}
    company = None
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
                kind = norm(r["тип"])
                if kind not in ALLOWED:
                    raise ValueError("укажите тип Остаток, Продажа или Поставка")
                extra = [key for key in HEADER[6:] if r[key] and key not in ALLOWED[kind]]
                if extra:
                    raise ValueError("лишние поля для этого типа строки — " + ", ".join(extra))
                if any(len(r.get(k, "")) > 256 for k in HEADER + ("организация",)):
                    raise ValueError("слишком длинное поле, предел 256 символов")
                if norm(r.get("валюта", "RUB")) not in ("rub", "руб", "руб.", "₽", "643"):
                    raise ValueError("цены должны быть в рублях")
                org = r.get("организация", "Организация не указана")
                if not org or company is not None and norm(org) != norm(company):
                    raise ValueError("выберите одну организацию и заполните все строки")
                company = company or org
                when = day(r["дата"])
                sku, name, unit = (r[k] for k in HEADER[2:5])
                if not sku or not name or not unit:
                    raise ValueError("нужны артикул, название и единица")
                signature = (sku, norm(name), norm(unit))
                if products.setdefault(norm(sku), signature) != signature:
                    raise ValueError("сверьте написание артикула, название и единицу")
                q = quantity(r["количество"], unit)
                fields = dict(line=line, date=when.isoformat(), sku=sku, name=name, unit=unit)
                if kind == "остаток":
                    if sku in onhand or when != as_of:
                        raise ValueError("нужен один остаток на дату расчёта на каждый артикул")
                    if not r["поставщик"]:
                        raise ValueError("укажите поставщика")
                    lead = number(r["срок поставки"])
                    if lead % 1 or lead > 365:
                        raise ValueError("срок поставки от 0 до 365 полных дней")
                    reserve, safety, pack, minimum = (quantity(r[k], unit) for k in
                                                      ("резерв", "страховой запас", "кратность",
                                                       "минимальная партия"))
                    if not pack:
                        raise ValueError("кратность должна быть положительной")
                    price = number(r["цена закупки"]) if r["цена закупки"] else None
                    onhand[sku] = dict(fields, stock=q, reserved=reserve, available=q - reserve,
                                       lead=int(lead), safety=safety, pack=pack, minimum=minimum,
                                       price=price, supplier=r["поставщик"])
                elif kind == "продажа":
                    if when >= as_of or when.weekday():
                        raise ValueError("укажите понедельник завершённой недели до даты расчёта")
                    if (sku, when) in history:
                        raise ValueError("повтор недели продаж по артикулу")
                    flag = norm(r["дефицит"])
                    if flag not in ("да", "нет", "1", "0", "true", "false"):
                        raise ValueError("подтвердите наличие дефицита за неделю, Да или Нет")
                    history[sku, when] = dict(fields, quantity=q, stockout=flag in ("да", "true", "1"))
                else:
                    doc = r["документ"]
                    if not doc or not q or when < as_of:
                        raise ValueError("проверьте номер, положительное количество и дату ожидаемой поставки")
                    if (sku, norm(doc)) in deliveries:
                        raise ValueError("повтор поставки по документу и артикулу")
                    deliveries[sku, norm(doc)] = dict(fields, doc=doc, quantity=q)
            except ValueError as exc:
                raise ValueError(f"Строка {line}. {exc}") from exc
    if not products:
        raise ValueError("Нет данных для расчёта.")
    if len(onhand) != len(products):
        raise ValueError("Для каждого артикула нужна строка Остаток.")
    return company, onhand, history, sorted(deliveries.values(), key=lambda r: (r["date"], r["sku"], r["doc"]))


def forecast(values):
    """Chronological clean history. Neither model sees its target week."""
    result = dict(weeks=len(values), method="", weekly=None, daily=None, mae4=None, mae8=None, wape=None)
    if len(values) < 4:
        return result
    window = 4
    if len(values) >= 12:
        for width in (4, 8):
            errors = [abs(sum(values[i-width:i]) / width - values[i])
                      for i in range(len(values)-4, len(values))]
            result[f"mae{width}"] = sum(errors) / 4
        if result["mae8"] < result["mae4"]:
            window = 8
        actual = sum(values[-4:])
        if actual:
            result["wape"] = result[f"mae{window}"] * 4 / actual
    weekly = sum(values[-window:]) / window
    result.update(method=f"MA{window}", weekly=weekly, daily=weekly / 7)
    return result


def plan(item, history, deliveries, as_of, review, checks):
    r = item.copy()
    sku, lead = r["sku"], r["lead"]
    days = lead + review

    def at(offset):
        return (as_of + timedelta(days=offset)).isoformat()

    def flag(issue, action):
        checks.append(dict(sku=sku, name=r["name"], issue=issue, action=action))

    arrivals = defaultdict(lambda: ZERO)
    for receipt in deliveries:
        offset = (date.fromisoformat(receipt["date"]) - as_of).days
        receipt["used"] = offset < days
        if receipt["used"]:
            arrivals[offset] += receipt["quantity"]
        else:
            flag("Поставка за горизонтом расчёта", "Сверить срок документа " + receipt["doc"] +
                 " перед следующим заказом. В текущую потребность приход не включён.")
    r.update(arrival=at(lead), end=at(days-1), incoming=sum(arrivals.values(), ZERO),
             demand=None, gap=None, need=None, order=None, amount=None, closing=None,
             deadline="", shortage_date="")
    clean, entry = [], None
    cursor = as_of.toordinal() - 7
    while cursor > 0:
        entry = history.get((sku, date.fromordinal(cursor)))
        if entry is None or entry["stockout"]:
            break
        clean.append(entry["quantity"])
        cursor -= 7
    r.update(forecast(clean[::-1]))
    if r["available"] < 0:
        flag("Резерв больше остатка", "Сверить необеспеченные обязательства и ближайшие приходы.")
    if len(clean) < 4:
        reason = "Зафиксирован дефицит" if cursor > 0 and entry is not None else "Нет строки продаж"
        flag(reason + " за неделю с " + (date.fromordinal(cursor).isoformat() if cursor > 0 else "неизвестной датой"),
             "Нужны четыре последние недели подряд без дефицита. Не заменять пропуски нулями.")
        r.update(status="Ручная проверка", action="Сверить спрос по заявкам. Количество к закупке не рассчитано.")
        return r
    if len(clean) < 12:
        flag("Нет проверки на четырёх неделях", "Для сравнения моделей нужно 12 недель без пропусков и дефицита.")
    elif r["wape"] is None:
        flag("За четыре недели продаж нет", "Относительная ошибка не определена. Сверить актуальность ассортимента.")
    if r["weekly"] == 0:
        flag("Нулевой прогноз", "Проверить сезонность, резервы и страховой запас до закупки.")

    # Work in sevenths of a unit. No rounding of daily demand before order sizing.
    weekly = r["weekly"]
    available7 = 7 * r["available"]
    safety7 = 7 * r["safety"]
    gap7 = need7 = ZERO
    for d in range(days):
        available7 += 7 * arrivals.get(d, ZERO) - weekly
        if d < lead:
            if available7 < 0 and not r["shortage_date"]:
                r["shortage_date"] = at(d)
            gap7 = max(gap7, -available7)
        else:
            if available7 < safety7 and not r["deadline"]:
                r["deadline"] = at(d - lead)
            need7 = max(need7, safety7 - available7)
    order = ZERO
    if need7:
        packs, remainder = divmod(max(need7, 7 * r["minimum"]), 7 * r["pack"])
        order = (packs + bool(remainder)) * r["pack"]
    amount = ZERO
    if order:
        amount = None if r["price"] is None else (order * r["price"]).quantize(CENT, ROUND_HALF_UP)
        if r["price"] is None:
            flag("Нет цены закупки", "Запросить цену. Стоимость этой позиции не вошла в известную часть бюджета.")
        elif not r["price"]:
            flag("Нулевая закупочная цена", "Подтвердить бесплатную поставку или исправить цену.")
        if order * 7 > need7:
            flag("Объём увеличен до партии", "Сверить минимальную партию и кратность с поставщиком.")
    r.update(demand=weekly * days / 7, gap=gap7 / 7, need=need7 / 7, order=order,
             amount=amount, closing=(available7 + 7 * order) / 7)
    if gap7:
        r.update(status="Риск дефицита", action="Проверить перенос поставки на более раннюю дату или перемещение. Затем пересчитать заказ.")
        flag("Дефицит с " + r["shortage_date"], "Обычная поставка не успеет. Не прибавлять нехватку повторно к заказу.")
    elif order:
        r.update(status="К заказу", action="Согласовать партию сейчас. Если заказ отложен, пересчитать план.")
    else:
        r.update(status="Без заказа", action="Сверить приходы и повторить расчёт при следующем пересмотре.")
    return r


def analyze(path, as_of, review=7, sheet=None):
    monday = day(as_of)
    if monday.weekday():
        raise ValueError("Рассчитывайте план на начало понедельника.")
    if type(review) is not int or not 1 <= review <= 90:
        raise ValueError("Интервал пересмотра от 1 до 90 полных дней.")
    with localcontext() as ctx:
        ctx.prec = 128
        company, stocks, history, deliveries = read(path, monday, sheet)
        if monday.toordinal() + max(s["lead"] for s in stocks.values()) + review - 1 > date.max.toordinal():
            raise ValueError("Горизонт расчёта выходит за диапазон дат.")
        by_sku = defaultdict(list)
        for receipt in deliveries:
            by_sku[receipt["sku"]].append(receipt)
        checks = []
        items = [plan(stocks[k], history, by_sku[k], monday, review, checks) for k in sorted(stocks)]
        items.sort(key=lambda r: (not bool(r["gap"]), not bool(r["order"]), r["order"] == ZERO,
                                  r["shortage_date"] or r["deadline"], r["sku"]))
        orders = [r for r in items if r["order"]]
        known = sum((r["amount"] for r in orders if r["amount"] is not None), ZERO)
        planned = sum(r["order"] is not None for r in items)
        totals = dict(items=len(items), planned=planned,
                      orders=len(orders), urgent=sum(bool(r["gap"]) for r in items),
                      validated=sum(r["mae4"] is not None for r in items), known_budget=known,
                      budget=known if planned and all(r["amount"] is not None for r in orders) else None)
        return dict(as_of=monday.isoformat(), review=review, company=company, currency="RUB",
                    items=items, rows=[history[k] for k in sorted(history)], deliveries=deliveries,
                    checks=checks, totals=totals)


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
    p = argparse.ArgumentParser(description="Прогноз недельного спроса и план закупок по выгрузке из 1С.")
    p.add_argument("file", type=Path)
    p.add_argument("--as-of", required=True, help="Дата остатка, понедельник ГГГГ-ММ-ДД.")
    p.add_argument("--review", type=int, default=7, help="Интервал до следующего пересмотра в днях.")
    p.add_argument("--sheet", help="Название листа XLSX.")
    p.add_argument("--top", type=int, default=5, help="Строк каждого списка в консоли, 0–100.")
    p.add_argument("--xlsx", type=Path, help="Имя нового отчёта с полной детализацией.")
    opts = p.parse_args()
    if not 0 <= opts.top <= 100:
        p.error("--top от 0 до 100")
    try:
        report = analyze(opts.file, opts.as_of, opts.review, opts.sheet)
        if opts.xlsx:
            export(opts.xlsx, report)
        if not opts.top:
            report.pop("company")
        for key in ("items", "rows", "deliveries", "checks"):
            report[key + "_count"] = len(report[key])
            report[key] = report[key][:opts.top]
        print(json.dumps(report, ensure_ascii=False, indent=2, default=decimal_text))
    except (ValueError, OSError, ImportError, ArithmeticError) as exc:
        p.exit(2, f"Ошибка. {exc}\n")


if __name__ == "__main__":
    main()
