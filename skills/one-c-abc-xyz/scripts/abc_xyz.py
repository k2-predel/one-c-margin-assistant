"""Monthly assortment analysis from flat 1C exports. Local files only."""
from __future__ import annotations

import argparse
import json
import re
import sys
from collections import defaultdict
from contextlib import closing
from decimal import Decimal, localcontext
from itertools import groupby
from pathlib import Path

from formats import day, lines, norm, number

ZERO = Decimal(0)
LABEL = {"revenue": "Выручка без НДС", "profit": "Валовая прибыль"}
REQUIRED = ("месяц", "артикул", "номенклатура", "единица", "количество",
            "выручка без ндс", "себестоимость")
STOCK = "остаток по себестоимости"
STEPS = {
    "AX": "Сверить срок поставки и точку заказа. Проверять доступность чаще.",
    "AY": "Сравнить пики продаж с графиком поставок и акциями.",
    "AZ": "Разобрать крупные заказы по месяцам до следующей закупки.",
    "BX": "Проверить, подходит ли регулярное пополнение небольшими партиями.",
    "BY": "Сравнить размер партии с колебаниями продаж и сроком поставки.",
    "BZ": "Отделить продажи под заказ от регулярного пополнения.",
    "CX": "Проверить стоимость частых поставок и минимальную партию.",
    "CY": "Сверить остаток с продажами и ролью товара в комплектах.",
    "CZ": "Проверить разовые продажи, запас и возможность поставки под заказ.",
}


def month(s, *, field=False):
    if re.fullmatch(r"[0-9]{4}-[0-9]{2}", s):
        s += "-01"
    elif not field:
        raise ValueError("Укажите месяц в формате ГГГГ-ММ.")
    date = day(s)
    if date.day != 1:
        raise ValueError("Для месячной строки укажите первое число месяца.")
    return date.isoformat()[:7]


def calendar(start, end):
    def index(s):
        y, m = map(int, month(s).split("-"))
        return y * 12 + m - 1
    first, last = index(start), index(end)
    if not 0 <= last - first < 60:
        raise ValueError("Проверьте порядок границ и длину периода от 1 до 60 месяцев.")
    return [f"{i // 12:04d}-{i % 12 + 1:02d}" for i in range(first, last + 1)]


def flag(s):
    if not s:
        return None
    if norm(s) in ("да", "1", "true"):
        return True
    if norm(s) in ("нет", "0", "false"):
        return False
    raise ValueError("для признака укажите Да, Нет или оставьте поле пустым")


def money(s):
    return -number(s[1:]) if s.startswith("-") else number(s)


def read(path, start, end, sheet):
    data, seen, identity = [], set(), {}
    company = None
    with closing(lines(Path(path), sheet)) as iterator:
        _, header = next(iterator, (0, []))
        keys = [norm(s) for s in header]
        if len(set(keys)) != len(keys) or "" in keys:
            raise ValueError("В заголовке есть пустой столбец или повтор.")
        absent = [k for k in REQUIRED if k not in keys]
        if absent:
            raise ValueError("Нужны столбцы " + ", ".join(absent))
        for line, cells in iterator:
            try:
                if len(cells) != len(keys):
                    raise ValueError("число полей отличается от заголовка")
                r = dict(zip(keys, cells))
                m = month(r["месяц"], field=True)
                if not start <= m <= end:
                    continue
                sku, name, unit = (r[k] for k in REQUIRED[1:4])
                if not sku or not name or not unit:
                    raise ValueError("нужны артикул, название и единица")
                if max(map(len, (sku, name, unit, r.get("организация", "")))) > 256:
                    raise ValueError("слишком длинное обозначение, предел 256 символов")
                if norm(r.get("валюта", "rub")) not in ("rub", "руб", "руб.", "₽", "643"):
                    raise ValueError("нужна одна валюта, рубли")
                org = r.get("организация", "Организация не указана")
                if not org or company is not None and norm(org) != norm(company):
                    raise ValueError("выберите одну организацию и заполните все строки")
                company = company or org
                key = norm(sku)
                signature = (sku, norm(name), norm(unit))
                if identity.setdefault(key, signature) != signature:
                    raise ValueError("сверьте написание артикула, название и единицу измерения")
                if (key, m) in seen:
                    raise ValueError("повтор артикула в одном месяце")
                seen.add((key, m))
                qty = number(r["количество"], digits=3)
                if norm(unit).rstrip(".") in ("шт", "штука", "штук", "ед") and qty % 1:
                    raise ValueError("поштучное количество должно быть целым")
                revenue, cost = money(r["выручка без ндс"]), money(r["себестоимость"])
                data.append(dict(line=line, month=m, sku=sku, name=name, unit=unit,
                                 quantity=qty, revenue=revenue, cost=cost, profit=revenue - cost,
                                 stock=number(r[STOCK]) if r.get(STOCK) else None,
                                 stockout=flag(r.get("дефицит")), seasonal=flag(r.get("сезонный"))))
            except ValueError as exc:
                raise ValueError(f"Строка {line}. {exc}") from exc
    if not data:
        raise ValueError("В выбранном периоде нет строк.")
    return company, sorted(data, key=lambda r: (r["sku"], r["month"]))


def abc(items, key, chosen, periods, a, b):
    """Classify a block by its starting share. Never split equal contributions."""
    ranked = sorted((r for r in items if r["months"] == periods and r[key] > 0),
                    key=lambda r: -r[key])
    base = sum((r[key] for r in ranked), ZERO)
    before = ZERO
    for value, rows in groupby(ranked, key=lambda r: r[key]):
        block = list(rows)
        rank = "A" if before < a * base else "B" if before < b * base else "C"
        before += value * len(block)
        for r in block:
            r["abc_" + key] = rank
            if key == chosen:
                r.update(abc=rank, share=value / base, cumulative=before / base)
    return base


def summarize(group, months, metric, x, y, minimum, checks):
    row = group[0]
    item = {k: row[k] for k in ("sku", "name", "unit")}
    for k in ("quantity", "revenue", "cost", "profit"):
        item[k] = sum(r[k] for r in group)
    for k in ("stockout", "seasonal"):
        item[k] = True if any(r[k] for r in group) else None if any(r[k] is None for r in group) else False
    n, q = len(group), item["quantity"]
    stock = group[-1]["stock"] if group[-1]["month"] == months[-1] else None
    item.update(months=n, stock=stock, value=item[metric], abc="", abc_revenue="", abc_profit="",
                xyz="", group="", share=None, cumulative=None, cv=None,
                mean=q / n if n == len(months) else None, action="", note="")
    notes = []

    def warn(issue, action):
        notes.append(issue)
        checks.append(dict(sku=row["sku"], name=row["name"], issue=issue, action=action))
        if not item["action"]:
            item["action"] = action

    if n != len(months):
        missing = sorted(set(months) - {r["month"] for r in group})
        warn("Нет строк за " + ", ".join(missing[:4]) + (" и др." if len(missing) > 4 else ""),
             "Уточнить дату ввода товара и полноту выгрузки. Пропуски не равны нулю.")
    if item["stockout"]:
        warn("Был дефицит", "Сверить дни без остатка и неудовлетворённые заказы. Продажи ограничены запасом.")
    if not q:
        if stock:
            warn("Есть остаток без продаж", "Проверить срок хранения и резерв под клиентские заказы.")
        else:
            warn("Нет продаж в единицах", "Сверить активность товара и возвраты.")
    if item["profit"] < 0:
        warn("Отрицательная валовая прибыль", "Сверить цены, себестоимость и возвраты по документам.")
    if item["value"] <= 0:
        warn("Нет положительного вклада в базу ABC", "Разобрать нулевые суммы и корректировки отдельно.")
    if any(r["cost"] < 0 or r["revenue"] < 0 or (not r["quantity"] and (r["cost"] or r["revenue"]))
           for r in group):
        warn("Возможны корректировки прошлых продаж", "Проверить период возврата и порядок учёта количества.")
    if len(months) < minimum:
        warn(f"Для XYZ нужно минимум {minimum} мес.", "Добавить закрытые месяцы или согласовать другой минимум.")
    if item["seasonal"]:
        warn("Отмечена сезонность", "Сравнить с теми же месяцами прошлого года до изменения закупок.")
    if n == len(months) and n >= minimum and q and not item["stockout"]:
        # CV² = (n Σq² − (Σq)²) / (Σq)². Compare before rounding or square root.
        num = n * sum(r["quantity"] ** 2 for r in group) - q ** 2
        item["cv"] = num.sqrt() / q
        item["xyz"] = "X" if num <= (x * q) ** 2 else "Y" if num <= (y * q) ** 2 else "Z"
    if item["stockout"] is None:
        notes.append("Дефицит указан не для всех месяцев")
    item["note"] = ". ".join(notes)
    return item


def analyze(path, start, end, metric="revenue", a="80", b="95", x="10", y="25", min_months=6, sheet=None):
    months = calendar(start, end)
    if metric not in LABEL:
        raise ValueError("Выберите revenue или profit.")
    if not isinstance(min_months, int) or not 3 <= min_months <= 60:
        raise ValueError("Минимум для XYZ от 3 до 60 месяцев.")
    with localcontext() as ctx:
        ctx.prec = 128
        a, b, x, y = (number(str(v), digits=4) / 100 for v in (a, b, x, y))
        if not (0 < a < b <= 1 and 0 <= x < y):
            raise ValueError("Проверьте пороги в процентах, 0 < A < B ≤ 100 и 0 ≤ X < Y.")
        company, rows = read(path, start, end, sheet)
        checks = []
        items = [summarize(list(g), months, metric, x, y, min_months, checks)
                 for _, g in groupby(rows, key=lambda r: r["sku"])]
        items.sort(key=lambda r: (-r["value"], r["sku"]))
        bases = {k: abc(items, k, metric, len(months), a, b) for k in LABEL}
        base = bases[metric]
        cells = defaultdict(list)
        for r in items:
            if r["abc"] and r["xyz"]:
                r["group"] = r["abc"] + r["xyz"]
                cells[r["group"]].append(r["value"])
            if r["abc_revenue"] == "A" and r["abc_profit"] != "A":
                msg = "Лидер по выручке вне группы A по прибыли"
                action = "Сопоставить наценку, скидки и закупочную цену по этому артикулу."
                checks.append(dict(sku=r["sku"], name=r["name"], issue=msg, action=action))
                r["note"] = ". ".join(filter(None, (r["note"], msg)))
                r["action"] = r["action"] or action
            r["action"] = r["action"] or STEPS.get(r["group"], "Сверить данные.")
        matrix = []
        for i in "ABC":
            for j in "XYZ":
                values = cells[i + j]
                value = sum(values, ZERO)
                matrix.append(dict(group=i + j, count=len(values), value=value,
                                   share=value / base if base else None))
        totals = {k: sum(r[k] for r in items) for k in ("revenue", "cost", "profit")}
        totals.update(items=len(items), complete=sum(r["months"] == len(months) for r in items),
                      classified=sum(c["count"] for c in matrix), base=base,
                      covered=sum(c["value"] for c in matrix),
                      stock=sum(r["stock"] for r in items) if all(r["stock"] is not None for r in items) else None)
        return dict(start=start, end=end, months=months, company=company, currency="RUB",
                    metric=metric, label=LABEL[metric], a=a, b=b, x=x, y=y, min_months=min_months,
                    totals=totals, matrix=matrix, items=items, rows=rows, checks=checks)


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
    # Only the displayed ratios and means need rounding. Source amounts retain every digit.
    if value.as_tuple().exponent < -12:
        with localcontext() as ctx:
            ctx.prec = 128
            return format(value.quantize(Decimal("1e-12")).normalize(), "f")
    return format(value, "f")


def main():
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8")
    p = argparse.ArgumentParser(description="ABC/XYZ-анализ месячных продаж из 1С.")
    p.add_argument("file", type=Path)
    p.add_argument("--start", required=True, help="Первый месяц ГГГГ-ММ.")
    p.add_argument("--end", required=True, help="Последний месяц включительно.")
    p.add_argument("--metric", choices=LABEL, default="revenue", help="Выручка или валовая прибыль.")
    for name, default in zip("abxy", ("80", "95", "10", "25")):
        p.add_argument("--" + name, default=default, help=f"Граница {name.upper()}, % (по умолчанию {default}).")
    p.add_argument("--min-months", type=int, default=6, help="Минимум полных месяцев для XYZ.")
    p.add_argument("--sheet", help="Имя листа XLSX.")
    p.add_argument("--top", type=int, default=5, help="Строк каждой таблицы в консоли, 0–100.")
    p.add_argument("--xlsx", type=Path, help="Новый отчёт Excel с полной детализацией.")
    opts = p.parse_args()
    if not 0 <= opts.top <= 100:
        p.error("--top от 0 до 100")
    try:
        report = analyze(opts.file, opts.start, opts.end, opts.metric, opts.a, opts.b, opts.x, opts.y,
                         opts.min_months, opts.sheet)
        if opts.xlsx:
            export(opts.xlsx, report)
        if not opts.top:
            report.pop("company")
        for key in ("items", "rows", "checks"):
            report[key + "_count"] = len(report[key])
            report[key] = report[key][:opts.top]
        print(json.dumps(report, ensure_ascii=False, indent=2, default=decimal_text))
    except (ValueError, OSError, ImportError, OverflowError) as exc:
        p.exit(2, f"Ошибка. {exc}\n")


if __name__ == "__main__":
    main()
