"""Directional basket rules and out-of-time cross-sell checks for local 1C exports."""
from __future__ import annotations

import argparse
import json
import sys
from collections import Counter, defaultdict
from contextlib import closing
from dataclasses import dataclass
from datetime import date, timedelta
from decimal import Decimal, ROUND_HALF_UP, localcontext
from fractions import Fraction
from heapq import merge
from itertools import combinations, islice
from pathlib import Path
from statistics import median

from formats import day, lines, norm, number

HEADERS = ("Организация", "Валюта", "Дата", "Операция", "Код операции",
           "Код продажи", "Заказ", "Код клиента", "Клиент", "Менеджер",
           "Артикул", "Товар", "Сумма")
ZERO = Decimal("0.00")


def rounded(x, unit="0.01"):
    return Decimal(x).quantize(Decimal(unit), rounding=ROUND_HALF_UP)


def pct(numerator, denominator):
    return rounded(Decimal(numerator) * 100 / denominator) if denominator else None


@dataclass(frozen=True)
class Entry:
    row: int
    when: date
    key: str
    original: str
    order: str
    code: str
    name: str
    manager: str
    sku: str
    product: str
    amount: Decimal


def read(path, cutoff, sheet):
    org, skipped = None, 0
    entries, names, titles, owners = {}, {}, {}, {}
    with closing(lines(Path(path), sheet)) as source:
        _, header = next(source, (0, []))
        fields = [norm(x) for x in header]
        if not all(fields) or len(set(fields)) != len(fields):
            raise ValueError("Проверьте пустые или повторные названия столбцов.")
        missing = [x for x in HEADERS if norm(x) not in fields]
        if missing:
            raise ValueError("Нет столбцов " + ", ".join(missing))
        ix = [fields.index(norm(x)) for x in HEADERS]
        for i, row in source:
            try:
                if len(row) != len(fields):
                    raise ValueError("число полей отличается от заголовка")
                (company, currency, stamp, kind, key, original, order, code, name,
                 manager, sku, product, total) = (row[j] for j in ix)
                when = day(stamp)
                if when > cutoff:
                    skipped += 1
                    continue
                required = (company, key, order, code, name, manager, sku, product)
                if not all(required):
                    raise ValueError("заполните реквизиты заказа, товара, клиента и менеджера")
                if any(len(x) > 200 or not x.isprintable() for x in (*required, original)):
                    raise ValueError("нужны однострочные коды и названия до 200 знаков")
                if currency.upper() != "RUB" or org not in (None, company):
                    raise ValueError("нужны одна организация и валюта RUB")
                org = company
                if key in entries:
                    raise ValueError("повторяется код операции")
                if names.setdefault(code, name) != name or titles.setdefault(sku, product) != product:
                    raise ValueError("разные названия для одного клиента или артикула")
                kind = norm(kind)
                if kind not in ("продажа", "возврат"):
                    raise ValueError("ожидается Продажа или Возврат")
                if bool(original) != (kind == "возврат"):
                    raise ValueError("возврат требует код продажи, у продажи это поле пустое")
                owner = (when, code, manager)
                if not original and owners.setdefault(order, owner) != owner:
                    raise ValueError("разные даты, клиенты или менеджеры продаж в одном заказе")
                amount = number(total)
                if not 0 < amount <= 10**9:
                    raise ValueError("нужна сумма от 0,01 до 1 000 000 000 ₽")
                entries[key] = Entry(i, when, key, original, order, code, name, manager,
                                     sku, product, rounded(amount))
            except ValueError as exc:
                raise ValueError(f"Строка {i}. {exc}") from exc
    if not entries:
        raise ValueError("Нет операций на дату среза.")
    refunds = Counter()
    for e in entries.values():
        if e.original:
            sale = entries.get(e.original)
            if (not sale or sale.original or e.when < sale.when or
                    (e.code, e.order, e.sku) != (sale.code, sale.order, sale.sku)):
                raise ValueError(f"Строка {e.row}. Проверьте продажу, дату, заказ, клиента и артикул возврата.")
            refunds[e.original] += e.amount
            if refunds[e.original] > sale.amount:
                raise ValueError(f"Строка {e.row}. Сумма возвратов превышает сумму продажи.")
    return org, sorted(entries.values(), key=lambda e: (e.when, bool(e.original))), skipped


@dataclass
class Snapshot:
    baskets: dict
    owners: dict
    seen: dict
    titles: dict
    counts: Counter


def snapshot(entries, cutoff):
    """One order per basket. A returned item stays in purchase history, not in rules."""
    totals, seen = defaultdict(Counter), defaultdict(set)
    owners, titles = {}, {}
    for e in entries:
        if e.when > cutoff:
            break
        if not e.original:
            owners[e.order] = e
            seen[e.code].add(e.sku)
            titles[e.sku] = e.product
        totals[e.order][e.sku] += -e.amount if e.original else e.amount
    baskets = {key: +items for key, items in totals.items() if +items}
    counts = Counter(sku for basket in baskets.values() for sku in basket)
    return Snapshot(baskets, owners, seen, titles, counts)


def associations(data, params):
    """Count each pair once per basket. Filter and rank before formatting percentages."""
    joint, instances = defaultdict(list), 0
    n = len(data.baskets)
    for key, items in data.baskets.items():
        size = len(items)
        instances += size * (size - 1) // 2
        if size > 100 or instances > 250000:
            raise ValueError("Слишком много сочетаний. До 100 артикулов в корзине и 250 000 пар по всем заказам.")
        for pair in combinations(sorted(items), 2):
            joint[pair].append(key)

    ranked = []
    for (left, right), orders in joint.items():
        both = len(orders)
        if both < params["min_orders"]:
            continue
        buyers = len({data.owners[o].code for o in orders})
        if buyers < params["min_buyers"]:
            continue
        for a, b in ((left, right), (right, left)):
            ca, cb = data.counts[a], data.counts[b]
            delta = both * n - ca * cb
            if (delta <= 0 or both * 100 < params["min_confidence"] * ca or
                    both * n < params["min_lift"] * ca * cb):
                continue
            typical = rounded(median([data.baskets[o][b] for o in orders]))
            rule = dict(source=a, source_name=data.titles[a], target=b, target_name=data.titles[b],
                        source_count=ca, target_count=cb, orders=both, buyers=buyers,
                        support_pct=pct(both, n), confidence_pct=pct(both, ca), base_pct=pct(cb, n),
                        lift=rounded(Decimal(both * n) / (ca * cb), "0.0001"),
                        gain_pp=pct(delta, ca * n), typical=typical)
            ranked.append(((-Fraction(delta, ca * n), -both, a, b), rule))
            if len(ranked) > 50000:
                raise ValueError("Более 50 000 связок. Повышайте минимальное число заказов или клиентов.")
    ranked.sort(key=lambda x: x[0])
    return len(joint), [r for _, r in ranked]


def recommend(data, rules, cutoff, params):
    """Merge ordered rule lists for each buyer's latest active day, one row per target."""
    index = defaultdict(list)
    for position, rule in enumerate(rules):
        index[rule["source"]].append(position)
    recent = defaultdict(list)
    for key in data.baskets:
        owner = data.owners[key]
        if (cutoff - owner.when).days < params["lookback"]:
            recent[owner.code].append(key)
    offers = []
    for code, keys in sorted(recent.items()):
        who = data.owners[max(keys, key=lambda k: (data.owners[k].when, k))]
        anchors = {}
        for key in sorted(keys):
            if data.owners[key].when == who.when:
                for sku in data.baskets[key]:
                    anchors[sku] = key
        selected = set()
        positions = merge(*(index[a] for a in anchors if a in index))
        for position in positions:
            rule = rules[position]
            target = rule["target"]
            if target in data.seen[code] or target in selected:
                continue
            selected.add(target)
            offers.append(dict(**rule, code=code, name=who.name, manager=who.manager,
                               last=who.when.isoformat(), order=anchors[rule["source"]],
                               rank=len(selected)))
            if len(selected) >= params["limit"]:
                break
    return len(recent), offers


def validate(entries, current, cut, params):
    """Freeze all suggestions before opening the next period. No later refunds in training."""
    past = snapshot(entries, cut)
    _, rules = associations(past, params)
    active, offers = recommend(past, rules, cut, params)
    popular = sorted(past.counts, key=lambda sku: (-past.counts[sku], sku))
    future, ordered = defaultdict(set), defaultdict(set)
    for event in entries:
        if event.when > cut and not event.original:
            ordered[event.code].add(event.sku)
    for key, items in current.baskets.items():
        owner = current.owners[key]
        if owner.when > cut:
            future[owner.code].update(items.keys())
    checks, controls = [], {}
    for row in offers:
        code = row["code"]
        if code not in controls:
            controls[code] = list(islice((s for s in popular if s not in past.seen[code]), params["limit"]))
        baseline = controls[code][row["rank"] - 1]
        bought = future[code]
        def outcome(sku):
            if sku in bought:
                return "Куплен"
            return "Полный возврат" if sku in ordered[code] else "Нет покупки"

        checks.append(dict(code=code, name=row["name"], rank=row["rank"], target=row["target"],
                           outcome=outcome(row["target"]), baseline_outcome=outcome(baseline),
                           target_name=row["target_name"], hit=row["target"] in bought,
                           baseline=baseline, baseline_name=past.titles[baseline], baseline_hit=baseline in bought))
    hits = sum(x["hit"] for x in checks)
    ordinary = sum(x["baseline_hit"] for x in checks)
    n = len(checks)
    return dict(cut=cut.isoformat(), active=active, clients=len(controls), offers=n,
                hits=hits, baseline_hits=ordinary, hit_pct=pct(hits, n),
                baseline_pct=pct(ordinary, n), diff_pp=pct(hits - ordinary, n)), checks


def analyze(path, as_of, horizon=30, lookback=90, min_orders=3, min_buyers=2,
            min_confidence=25, min_lift="1.2", limit=1, sheet=None):
    for value, low, high, label in (
        (horizon, 7, 90, "Горизонт проверки"), (lookback, 1, 365, "Давность заказа"),
        (min_orders, 1, 50000, "Минимум заказов"), (min_buyers, 1, 50000, "Минимум покупателей"),
        (limit, 1, 5, "Предложений на клиента")
    ):
        if type(value) is not int or not low <= value <= high:
            raise ValueError(f"{label}. Введите целое от {low} до {high}.")
    confidence, lift = number(str(min_confidence)), number(str(min_lift))
    if not 0 <= confidence <= 100 or not 1 <= lift <= 1000:
        raise ValueError("Укажите долю от 0 до 100 и коэффициент связи от 1 до 1000.")
    params = dict(horizon=horizon, lookback=lookback, min_orders=min_orders, min_buyers=min_buyers,
                  min_confidence=confidence, min_lift=lift, limit=limit)
    cutoff = as_of if type(as_of) is date else day(str(as_of))
    try:
        cut = cutoff - timedelta(days=horizon)
    except OverflowError as exc:
        raise ValueError("Проверьте дату среза.") from exc
    with localcontext() as ctx:
        ctx.prec = 48
        org, entries, skipped = read(path, cutoff, sheet)
        data = snapshot(entries, cutoff)
        validation, checks = validate(entries, data, cut, params)
        pairs, rules = associations(data, params)
        active, offers = recommend(data, rules, cutoff, params)
        summary = dict(baskets=len(data.baskets), singles=sum(len(b) == 1 for b in data.baskets.values()),
                       empty=len(data.owners) - len(data.baskets),
                       customers=len({data.owners[o].code for o in data.baskets}),
                       active=active, products=len(data.counts), pairs=pairs, rules=len(rules),
                       clients=len({o["code"] for o in offers}), offers=len(offers),
                       net=sum((sum(b.values()) for b in data.baskets.values()), ZERO),
                       typical_total=sum((o["typical"] for o in offers), ZERO))
        warnings = []
        if skipped:
            warnings.append(f"Строк после даты среза — {skipped}. Они исключены.")
        if summary["empty"]:
            warnings.append(f"Заказов с полным возвратом — {summary['empty']}. Они исключены из связок.")
        if not rules:
            warnings.append("Нет сочетаний с достаточной частотой и положительной связью при заданных порогах.")
        elif not offers:
            warnings.append("Нет новых дополнений к последним покупкам активных клиентов.")
        if not checks:
            warnings.append("На начало проверочного периода не было рекомендаций. Долю совпадений оценить нельзя.")
        elif len(checks) < 30:
            warnings.append("Для сравнения доступно менее 30 предложений. Результат чувствителен к единичным покупкам.")
        if entries[-1].when <= cut:
            warnings.append("За проверочный период нет операций. Уточните полноту выгрузки.")
        if min_buyers < 2 or min_orders < 3:
            warnings.append("Снижены пороги по числу заказов или покупателей. Проверьте редкие сочетания вручную.")
        return dict(org=org, start=entries[0].when.isoformat(), as_of=cutoff.isoformat(),
                    rows=len(entries), skipped=skipped, params=params, summary=summary, rules=rules,
                    offers=offers, validation=validation, checks=checks, warnings=warnings)


def export(path, report):
    from workbook import build
    target = Path(path)
    if target.suffix.lower() != ".xlsx":
        raise ValueError("Укажите новое имя отчёта с расширением .xlsx.")
    try:
        stream = target.open("xb")
    except FileExistsError:
        raise ValueError("Отчёт уже существует. Укажите новое имя.") from None
    try:
        with stream:
            build(report, stream)
    except Exception:
        target.unlink(missing_ok=True)
        raise


def main():
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8")
    p = argparse.ArgumentParser(description="Анализ совместных покупок и возможностей допродажи по выгрузке 1С.")
    p.add_argument("file", type=Path)
    p.add_argument("--as-of", required=True, help="Дата среза на конец дня ГГГГ-ММ-ДД.")
    p.add_argument("--horizon", default=30, type=int, help="Период проверки в днях, 7–90.")
    p.add_argument("--lookback", default=90, type=int, help="Активность клиента за 1–365 дней.")
    p.add_argument("--min-orders", type=int, default=3, help="Минимум совместных заказов.")
    p.add_argument("--min-buyers", type=int, default=2, help="Минимум разных покупателей пары.")
    p.add_argument("--min-confidence", default="25", help="Минимальная доля заказов с дополнением, %.")
    p.add_argument("--min-lift", default="1.2", help="Минимальный коэффициент связи.")
    p.add_argument("--limit", type=int, default=1, help="Дополнений на клиента, 1–5.")
    p.add_argument("--sheet", help="Лист книги XLSX.")
    p.add_argument("--top", type=int, default=10, help="Строк каждого списка в JSON, 0–100.")
    p.add_argument("--xlsx", type=Path, help="Новый файл с полным отчётом.")
    opts = p.parse_args()
    if not 0 <= opts.top <= 100:
        p.error("--top от 0 до 100")
    try:
        report = analyze(opts.file, opts.as_of, opts.horizon, opts.lookback, opts.min_orders,
                         opts.min_buyers, opts.min_confidence, opts.min_lift, opts.limit, opts.sheet)
        if opts.xlsx:
            export(opts.xlsx, report)
        if not opts.top:
            report.pop("org")
        for key in ("offers", "rules", "checks"):
            report[key + "_count"] = len(report[key])
            report[key] = report[key][:opts.top]
        print(json.dumps(report, ensure_ascii=False, indent=2, default=lambda d: format(d, "f")))
    except (ValueError, OSError, ImportError, ArithmeticError) as exc:
        p.exit(2, f"Ошибка. {exc}\n")


if __name__ == "__main__":
    main()
