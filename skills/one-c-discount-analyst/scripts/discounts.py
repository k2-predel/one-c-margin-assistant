"""Local discount audit. Compare net retained sales to price lists and documented limits."""
from __future__ import annotations

import argparse
import json
import sys
from collections import defaultdict
from contextlib import closing
from datetime import date
from decimal import Decimal, localcontext, ROUND_HALF_UP
from pathlib import Path

from formats import day, lines, norm, number

SALE, RETURN = "Продажа", "Возврат"
HEAD = ("организация", "валюта", "дата", "операция", "документ", "строка", "код продажи",
        "менеджер", "клиент", "товар", "единица", "количество", "цена по прайсу",
        "цена продажи", "себестоимость единицы", "лимит скидки %", "согласовано %", "основание")
DIMS = ("manager", "customer", "product", "unit")
MONEY = ("gross", "revenue", "cost", "profit", "discount", "premium", "excess", "unknown_discount",
         "loss", "target_profit", "stress_profit", "stress_delta")
COUNTS = ("active", "violations", "unknown", "approved", "loss_count", "full_returns")
ZERO, CENT = Decimal("0.00"), Decimal("0.01")


def money(x):
    return x.quantize(CENT, rounding=ROUND_HALF_UP)


def rate(x, base):
    return x / base if base > 0 else None


def percent(s):
    value = number(str(s).strip().removesuffix("%").strip())
    if value > 100:
        raise ValueError("процент должен быть от 0 до 100")
    return value / 100


def conditions(r):
    prices = [number(r[k]) for k in HEAD[12:15]]
    if not prices[0] or max(prices) >= 10**12:
        raise ValueError("нужен положительный прайс и цены до 1 трлн ₽ за единицу")
    base, override, reference = (r[k] for k in HEAD[15:])
    if bool(override) != bool(reference):
        raise ValueError("индивидуальный лимит и основание заполните вместе")
    base = percent(base) if base else None
    override = percent(override) if override else None
    limit = override if override is not None else base
    return dict(list_price=prices[0], price=prices[1], unit_cost=prices[2],
                base_limit=base, approved_limit=override, approval=reference, limit=limit)


def read(path, sheet, cutoff):
    company, skipped = "", 0
    ids, seen, spellings, events, sales = {}, set(), {}, [], {}
    with closing(lines(Path(path), sheet)) as it:
        _, header = next(it, (0, []))
        keys = [norm(k) for k in header]
        if "" in keys or len(keys) != len(set(keys)):
            raise ValueError("Проверьте пустые и повторяющиеся заголовки.")
        missing = [k for k in HEAD[:15] if k not in keys]
        if missing:
            raise ValueError("Добавьте столбцы " + ", ".join(missing))
        for i, cells in it:
            try:
                if len(cells) != len(keys):
                    raise ValueError("число полей отличается от заголовка")
                r = dict.fromkeys(HEAD, "")
                r.update(zip(keys, cells))
                when = day(r["дата"])
                if when > cutoff:
                    skipped += 1
                    continue
                if any(not r[k] for k in HEAD[:7]):
                    raise ValueError("заполните поля от организации до кода продажи")
                if any(len(r[k]) > 256 or "\n" in r[k] or "\r" in r[k] for k in HEAD):
                    raise ValueError("допустимо до 256 символов в поле без переноса строк")
                if norm(r["валюта"]) not in ("руб", "руб.", "₽", "rub", "643"):
                    raise ValueError("выберите выгрузку в рублях")
                if company and company != r["организация"]:
                    raise ValueError("выберите одну организацию")
                company = r["организация"]
                kind = {norm(SALE): SALE, norm(RETURN): RETURN}.get(norm(r["операция"]))
                if not kind:
                    raise ValueError("ожидается Продажа или Возврат")
                doc, line, sid = (r[k] for k in HEAD[4:7])
                key = kind, norm(doc), norm(line)
                if key in seen:
                    raise ValueError("повтор операции, номера документа и строки")
                seen.add(key)
                if ids.setdefault(norm(sid), sid) != sid:
                    raise ValueError("проверьте написание кода продажи")
                qty = number(r["количество"], 3)
                if not 0 < qty < 10**10:
                    raise ValueError("количество должно быть положительным и меньше 10 млрд")
                fields = dict(zip(DIMS, (r[k] for k in HEAD[7:11])))
                event = dict(row=i, date=when.isoformat(), kind=kind, id=sid, doc=doc,
                             line=line, quantity=qty if kind == SALE else -qty, **fields)
                if kind == SALE:
                    if sid in sales:
                        raise ValueError("код строки продажи должен быть уникальным")
                    for field, v in fields.items():
                        if not v:
                            raise ValueError("укажите менеджера, клиента, товар и единицу измерения")
                        if spellings.setdefault((field, norm(v)), v) != v:
                            raise ValueError("сверьте написание менеджера, клиента, товара и единицы")
                    sales[sid] = dict(**event, **conditions(r))
                elif any(r[k] for k in HEAD[12:]):
                    raise ValueError("у возврата оставьте цены, лимиты и основание пустыми")
                events.append(event)
            except ValueError as exc:
                raise ValueError(f"Строка {i}. {exc}") from exc
    return company, events, sales, skipped


def match(events, sales):
    returned = defaultdict(int)
    for e in events:
        sid = e["id"]
        sale = sales.get(sid)
        prefix = f"Строка {e['row']}. "
        if not sale:
            raise ValueError(prefix + "добавьте продажу, на которую ссылается возврат")
        if e["date"] < sale["date"]:
            raise ValueError(prefix + "возврат раньше продажи")
        for k in DIMS:
            if e[k] and e[k] != sale[k]:
                raise ValueError(prefix + "данные возврата расходятся с исходной продажей")
            e[k] = sale[k]
        if norm(e["unit"]).rstrip(".") in ("шт", "штука", "штук", "штуки") and e["quantity"] % 1:
            raise ValueError(prefix + "дробное количество для штук")
        if e["kind"] == RETURN:
            returned[sid] -= e["quantity"]
            if returned[sid] > sale["quantity"]:
                raise ValueError(prefix + "возвращено больше, чем продано")
    return returned


def evaluate(s, returned, drop):
    net = s["quantity"] - returned
    price, base, cost_per_unit, limit = (s[k] for k in ("price", "list_price", "unit_cost", "limit"))
    gross, revenue, cost = (money(v * net) for v in (base, price, cost_per_unit))
    discount = max(gross - revenue, ZERO)
    premium = max(revenue - gross, ZERO)
    profit = revenue - cost
    floor = money(base * (1 - limit)) if limit is not None else None
    target_price = max(price, floor) if floor is not None else price
    corrected = net > 0 and target_price > price
    excess = money(target_price * net) - revenue
    target = profit + excess
    stress = money(target * (1 - drop)) if corrected else profit
    tolerable = excess / target if corrected and profit > 0 else None
    if not net:
        status = "Полный возврат"
    elif limit is None:
        status = "Лимит неизвестен"
    elif corrected:
        status = "Сверх лимита"
    elif price > base:
        status = "Выше прайса"
    elif s["approved_limit"] is not None:
        status = "В пределах согласования"
    else:
        status = "В пределах лимита"
    return dict(**s, returned=returned, net_qty=net, floor=floor, target_price=target_price,
                break_even_drop=tolerable, status=status, gross=gross, revenue=revenue, cost=cost,
                profit=profit, margin=rate(profit, revenue), discount=discount,
                discount_rate=rate(discount, gross), premium=premium, excess=excess,
                unknown_discount=discount if limit is None else ZERO, loss=max(-profit, ZERO),
                target_profit=target, stress_profit=stress, stress_delta=stress-profit,
                active=int(net > 0), violations=int(corrected), unknown=int(net > 0 and limit is None),
                loss_count=int(profit < 0), approved=int(net > 0 and s["approved_limit"] is not None),
                full_returns=int(not net))


def summary(block):
    m = {k: sum((i[k] for i in block), ZERO) for k in MONEY}
    m.update({k: sum(i[k] for i in block) for k in COUNTS})
    m["discount_rate"] = rate(m["discount"], m["gross"])
    m["margin"] = rate(m["profit"], m["revenue"])
    # Only rows repriced in the scenario lose volume. The rest cancel out.
    changed_profit = sum((i["profit"] for i in block if i["violations"]), ZERO)
    m["portfolio_drop"] = (m["excess"] / (changed_profit + m["excess"])
                           if changed_profit > 0 and m["excess"] > 0 else None)
    return m


def grouped(items, key):
    blocks = defaultdict(list)
    for item in items:
        blocks[item[key]].append(item)
    return sorted((dict(name=name, **summary(block)) for name, block in blocks.items()),
                  key=lambda g: (-g["excess"], -g["discount"], g["name"]))


def notes(items, skipped):
    result = [
        "Суммы в рублях без НДС. Скидка рассчитана от прайса, действовавшего на дату продажи.",
        "Возврат уменьшает количество исходной продажи. В выборке учитываются продажи выбранного периода и их возвраты по дату среза.",
        "Сценарий меняет только цены ниже допустимого порога. Превышение уже входит в скидки. Его нельзя складывать с убытком.",
        "Валовая прибыль равна выручке за вычетом себестоимости. Прогноз спроса, постоянные расходы и налоги в расчёт не входят.",
        "Сравнивайте менеджеров на сопоставимых заказах. Проверьте договоры, акции, объёмы, отсрочку, доставку и полномочия."]
    if skipped:
        result.append(f"За пределами выбранных продаж и даты среза осталось строк — {skipped}.")
    if any(i["unknown"] for i in items):
        result.append("Для части продаж лимит неизвестен. Уточните условия договора. Цены этих строк в сценариях сохранены.")
    if not any(i["active"] and not i["unknown"] for i in items):
        result.append("Нет действующих продаж с известным лимитом. Оценка превышений недоступна, цены в сценариях не изменены.")
    if any(i["approved"] for i in items):
        result.append("Индивидуальный лимит заменяет базовый. Сверьте указанное основание и срок его действия.")
    if any(i["full_returns"] for i in items):
        result.append("Строки с полным возвратом оставлены для сверки с документами. Их вклад в суммы равен нулю.")
    if any(i["loss_count"] for i in items):
        result.append("Есть продажи ниже себестоимости. Проверьте расходы, списания, условия акции и связанные поставки.")
    if any(i["violations"] and i["target_profit"] <= 0 for i in items):
        result.append("На части строк цена на границе лимита не даёт положительной прибыли. Проверьте сам прайс и лимит.")
    if any(i["stress_delta"] < 0 for i in items):
        result.append("Есть сделки, где снижение объёма перекрывает выигрыш от цены. До пересмотра условий проверьте риск потери заказа.")
    return result


def analyze(path, as_of, from_date=None, volume_drop=10, sheet=None):
    cutoff = as_of if type(as_of) is date else day(as_of)
    start = from_date if type(from_date) is date else day(from_date) if from_date is not None else None
    if start is not None and start > cutoff:
        raise ValueError("Начало периода позже среза.")
    with localcontext() as ctx:
        ctx.prec = 64
        drop = percent(volume_drop)
        company, events, sales, skipped = read(path, sheet, cutoff)
        returned = match(events, sales)
        first = start.isoformat() if start else min((s["date"] for s in sales.values()), default="")
        chosen = {k: s for k, s in sales.items() if s["date"] >= first}
        if not chosen:
            raise ValueError("За указанный период нет продаж.")
        rows = [e for e in events if e["id"] in chosen]
        skipped += len(events) - len(rows)
        items = [evaluate(s, Decimal(returned[k]), drop) for k, s in chosen.items()]
        items.sort(key=lambda i: (-i["excess"], -i["loss"], -i["discount"], i["date"], i["id"]))
        return dict(company=company, currency="RUB", start=first, as_of=cutoff.isoformat(),
                    volume_drop=drop, skipped=skipped, totals=summary(items), items=items,
                    managers=grouped(items, "manager"), customers=grouped(items, "customer"),
                    products=grouped(items, "product"), rows=rows, checks=notes(items, skipped))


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
            ctx.prec = 64
            return format(value.quantize(Decimal("1e-12")).normalize(), "f")
    return format(value, "f")


def main():
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8")
    p = argparse.ArgumentParser(description="Скидки, лимиты и валовая прибыль по выгрузкам из 1С.")
    p.add_argument("file", type=Path)
    p.add_argument("--as-of", required=True, help="Срез на конец дня ГГГГ-ММ-ДД.")
    p.add_argument("--from-date", help="Первая дата продажи ГГГГ-ММ-ДД. По умолчанию с начала файла.")
    p.add_argument("--volume-drop", default="10", help="Снижение объёма, в процентах от 0 до 100, по умолчанию 10.")
    p.add_argument("--sheet", help="Название листа XLSX.")
    p.add_argument("--top", type=int, default=5, help="Строк каждого списка в консоли, 0–100.")
    p.add_argument("--xlsx", type=Path, help="Имя нового отчёта с полной детализацией.")
    opts = p.parse_args()
    if not 0 <= opts.top <= 100:
        p.error("--top от 0 до 100")
    try:
        report = analyze(opts.file, opts.as_of, opts.from_date, opts.volume_drop, opts.sheet)
        if opts.xlsx:
            export(opts.xlsx, report)
        if not opts.top:
            report.pop("company")
        for key in ("managers", "customers", "products", "items", "rows", "checks"):
            report[key + "_count"] = len(report[key])
            report[key] = report[key][:opts.top]
        print(json.dumps(report, ensure_ascii=False, indent=2, default=decimal_text))
    except (ValueError, OSError, ImportError, ArithmeticError) as exc:
        p.exit(2, f"Ошибка. {exc}\n")


if __name__ == "__main__":
    main()
