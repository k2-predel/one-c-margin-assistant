"""Monthly sales and gross profit compared with approved targets, using local exports."""
from __future__ import annotations

import argparse
import calendar
import json
import re
import sys
from collections import defaultdict
from contextlib import closing
from datetime import date
from decimal import Decimal, localcontext, ROUND_HALF_UP
from pathlib import Path

from formats import day, lines, norm, number

PLAN, SALE, RETURN = "План", "Продажа", "Возврат"
KINDS = {norm(k): k for k in (PLAN, SALE, RETURN)}
DIMS = {"department": "Подразделение", "manager": "Менеджер",
        "product": "Товар", "customer": "Клиент"}
NEEDED = ("организация", "валюта", "дата", "операция", "документ", "строка",
          "выручка", "себестоимость")
ZERO = Decimal("0.00")
CENT = Decimal("0.01")


def months(start, end):
    if not re.fullmatch(r"[0-9]{4}-[0-9]{2}", start):
        raise ValueError("Первый месяц задайте в формате ГГГГ-ММ.")
    first = day(start + "-01")
    length = (end.year - first.year) * 12 + end.month - first.month + 1
    if not 1 <= length <= 120:
        raise ValueError("Выберите от 1 до 120 месяцев до даты среза включительно.")
    result = []
    for offset in range(length):
        years, m = divmod(first.month - 1 + offset, 12)
        result.append(f"{first.year + years:04d}-{m+1:02d}")
    return result


def read(path, sheet, start, cutoff):
    rows, seen, spellings = [], set(), {}
    company, skipped = "", 0
    with closing(lines(Path(path), sheet)) as iterator:
        _, head = next(iterator, (0, []))
        keys = [norm(k) for k in head]
        if "" in keys or len(keys) != len(set(keys)):
            raise ValueError("Проверьте пустые и повторные заголовки.")
        missing = [k for k in NEEDED if k not in keys]
        if missing:
            raise ValueError("Добавьте столбцы " + ", ".join(missing))
        for i, cells in iterator:
            try:
                if len(keys) != len(cells):
                    raise ValueError("число полей отличается от заголовка")
                r = dict(zip(keys, cells))
                kind = KINDS.get(norm(r["операция"]))
                if not kind:
                    raise ValueError("ожидается План, Продажа или Возврат")
                when = day(r["дата"])
                month = when.isoformat()[:7]
                if month < start or month > cutoff.isoformat()[:7] or (kind != PLAN and when > cutoff):
                    skipped += 1
                    continue
                if any(not r[k] for k in NEEDED):
                    raise ValueError("заполните все обязательные поля, включая себестоимость")
                if norm(r["валюта"]) not in ("руб", "руб.", "rub", "643", "₽"):
                    raise ValueError("используйте рубли")
                if company and company != r["организация"]:
                    raise ValueError("выберите одну организацию")
                company = r["организация"]
                doc, line = r["документ"], r["строка"]
                dims = {k: r.get(norm(v), "") for k, v in DIMS.items()}
                if any(len(v) > 256 or "\n" in v or "\r" in v
                       for v in (company, doc, line, *dims.values())):
                    raise ValueError("оставьте до 256 символов в поле без переноса строк")
                uid = kind, norm(doc), norm(line)
                if uid in seen:
                    raise ValueError("повтор операции, документа и строки")
                seen.add(uid)
                for k, v in dims.items():
                    if spellings.setdefault((k, norm(v)), v) != v:
                        raise ValueError(f"проверьте разные написания в поле «{DIMS[k]}»")
                sign = -1 if kind == RETURN else 1
                rev = sign * number(r["выручка"])
                cost = sign * number(r["себестоимость"])
                if max(abs(rev), abs(cost)) >= 10**13:
                    raise ValueError("сумма строки должна быть меньше 10 трлн ₽")
                rows.append(dict(row=i, date=when.isoformat(), kind=kind, doc=doc, line=line,
                                 revenue=rev, cost=cost, profit=rev-cost, **dims))
            except ValueError as exc:
                raise ValueError(f"Строка {i}. {exc}") from exc
    return rows, company, skipped


def dimensions(rows, calendar_months):
    plans = [r for r in rows if r["kind"] == PLAN]
    missing = sorted(set(calendar_months) - {r["date"][:7] for r in plans})
    if missing:
        raise ValueError("Нет плана за " + ", ".join(missing) + ". Проверьте период.")
    dims = []
    for k, title in DIMS.items():
        if any(r[k] for r in plans):
            for r in rows:
                if not r[k]:
                    raise ValueError(f"Строка {r['row']}. Не заполнено поле «{title}». "
                                     "Приведите план и факт к одному уровню детализации.")
            dims.append(k)
    return dims


AMOUNTS = ("plan_revenue", "plan_cost", "sales_revenue", "sales_cost", "returns_revenue",
           "returns_cost", "unplanned_revenue", "unplanned_profit")
COUNTS = ("plan_count", "sales_count", "return_count")


def accumulate(bucket, r, unplanned):
    qty, prefix = {PLAN: ("plan_count", "plan"), SALE: ("sales_count", "sales"),
                   RETURN: ("return_count", "returns")}[r["kind"]]
    bucket[qty] += 1
    for k in ("revenue", "cost"):
        bucket[prefix + "_" + k] += -r[k] if r["kind"] == RETURN else r[k]
    if unplanned:
        bucket["unplanned_revenue"] += r["revenue"]
        bucket["unplanned_profit"] += r["profit"]


def ratio(amount, base):
    return amount / base if base > 0 else None


def metrics(b):
    result = {k: ZERO + b[k] for k in AMOUNTS}
    result.update({k: b[k] for k in COUNTS})
    pr, pc = result["plan_revenue"], result["plan_cost"]
    ar = result["sales_revenue"] - result["returns_revenue"]
    ac = result["sales_cost"] - result["returns_cost"]
    pp, ap = pr - pc, ar - ac
    pm, am = ratio(pp, pr), ratio(ap, ar)
    change = rev_effect = margin_effect = None
    if pm is not None and am is not None:
        change = am - pm
        # Compute before rounding so the two effects always add up to the profit variance.
        rev_effect = ((ar - pr) * pp / pr).quantize(CENT, rounding=ROUND_HALF_UP)
        margin_effect = ap - pp - rev_effect
    result.update(actual_revenue=ar, revenue_delta=ar-pr, revenue_rate=ratio(ar, pr),
                  actual_cost=ac, cost_delta=ac-pc, plan_profit=pp, actual_profit=ap,
                  profit_delta=ap-pp, profit_rate=ratio(ap, pp), plan_margin=pm,
                  actual_margin=am, margin_delta=change, revenue_effect=rev_effect,
                  margin_effect=margin_effect, returns_profit=result["returns_revenue"]-result["returns_cost"])
    return result


def docs(rows):
    names = list(dict.fromkeys(r["doc"] for r in rows))
    return ", ".join(names[:8]) + (f" и ещё {len(names)-8}" if len(names) > 8 else "")


def detail(key, block, dims, m):
    plans = [r for r in block if r["kind"] == PLAN]
    facts = [r for r in block if r["kind"] != PLAN]
    if not plans:
        status = "Вне плана"
    elif not facts:
        status = "Нет операций"
    elif not m["sales_count"]:
        status = "Только возвраты"
    elif m["profit_delta"] < 0:
        status = "Прибыль ниже плана"
    elif not m["profit_delta"]:
        status = "Прибыль по плану"
    else:
        status = "Прибыль выше плана"
    fields = {k: block[0][k] if k in dims else "" for k in DIMS}
    return dict(month=key[0], status=status, plan_docs=docs(plans), actual_docs=docs(facts),
                **fields, **m)


def notes(totals, periods, dims, partial, items, skipped):
    out = ["Суммы в рублях без НДС. Валовая прибыль равна выручке за вычетом себестоимости продаж.",
           "План на полные месяцы. Возвраты уменьшают выручку и себестоимость месяца возврата."]
    if partial:
        out.append("Последний месяц ещё не завершён. Факт на дату среза сопоставлен с полным планом.")
    ignored = [title for k, title in DIMS.items() if k not in dims]
    if ignored:
        out.append("В плане нет детализации по полям «" + "», «".join(ignored) + "». Цели по ним не распределялись.")
    if skipped:
        out.append(f"Строк за пределами выбранного периода — {skipped}.")
    empty = [x["month"] for x in periods if not x["sales_count"] and not x["return_count"]]
    if empty:
        out.append("Нет операций за " + ", ".join(empty) + ". Проверьте полноту выгрузки.")
    n = sum(not i["plan_count"] for i in items)
    if n:
        out.append(f"Комбинаций без строки плана — {n}. Их факт уже включён в общие суммы. Проверьте соответствие кодов.")
    n = sum(i["status"] == "Нет операций" for i in items)
    if n:
        out.append(f"Строк плана без операций — {n}. Проверьте отгрузки и полноту выгрузки.")
    if any(i["actual_revenue"] < 0 or i["actual_cost"] < 0 for i in items):
        out.append("Есть отрицательный факт после возвратов. Сверьте документы прошлых периодов.")
    if any(i["actual_profit"] < 0 for i in items):
        out.append("Есть убыточные позиции после возвратов. Сверьте скидки и себестоимость.")
    if totals["return_count"]:
        out.append("Возвраты уже вычтены. Проверьте стоимость по исходным отгрузкам.")
    out += ["Выполнение считают только при положительном плане, маржинальность — при положительной выручке.",
            "Каждый разрез показывает те же итоги. Не складывайте разные разрезы и не усредняйте проценты.",
            "Отклонения объясняют арифметику. Причину изменения цены, затрат или состава продаж подтверждают документами."]
    return out


def analyze(path, as_of, from_month=None, sheet=None):
    cutoff = as_of if type(as_of) is date else day(as_of)
    start = cutoff.isoformat()[:7] if from_month is None else from_month
    calendar_months = months(start, cutoff)
    rows, company, skipped = read(path, sheet, start, cutoff)
    dims = dimensions(rows, calendar_months)
    blocks, plans = defaultdict(list), set()
    for r in rows:
        key = (r["date"][:7], *(r[k] for k in dims))
        if r["kind"] == PLAN:
            if key in plans:
                raise ValueError(f"Строка {r['row']}. Повтор плана за месяц по той же комбинации. "
                                 "Оставьте одну согласованную версию без итогов.")
            plans.add(key)
        blocks[key].append(r)
    partial = cutoff.day < calendar.monthrange(cutoff.year, cutoff.month)[1]
    with localcontext() as ctx:
        ctx.prec = 50
        total = defaultdict(int)
        by_month = defaultdict(lambda: defaultdict(int))
        by_dim = {k: defaultdict(lambda: defaultdict(int)) for k in dims}
        items = []
        for key, block in blocks.items():
            local = defaultdict(int)
            for r in block:
                for bucket in (local, total, by_month[key[0]]):
                    accumulate(bucket, r, key not in plans)
                for k in dims:
                    accumulate(by_dim[k][r[k]], r, key not in plans)
            items.append(detail(key, block, dims, metrics(local)))
        items.sort(key=lambda i: (i["profit_delta"], i["month"], *(i[k] for k in dims)))
        periods = [dict(month=m, **metrics(by_month[m])) for m in calendar_months]
        groups = []
        for k in dims:
            part = [dict(dimension=k, name=name, **metrics(b)) for name, b in by_dim[k].items()]
            groups.extend(sorted(part, key=lambda g: (g["profit_delta"], g["name"])))
        totals = metrics(total)
        checks = notes(totals, periods, dims, partial, items, skipped)
        return dict(company=company, currency="RUB", start=start, as_of=cutoff.isoformat(),
                    partial=partial, dimensions=dims, skipped=skipped, totals=totals,
                    periods=periods, groups=groups, items=items, rows=rows, checks=checks)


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
    p = argparse.ArgumentParser(description="План-фактный анализ продаж и валовой прибыли в 1С.")
    p.add_argument("file", type=Path)
    p.add_argument("--as-of", required=True, help="Срез на конец дня ГГГГ-ММ-ДД.")
    p.add_argument("--from-month", help="Первый месяц ГГГГ-ММ, по умолчанию месяц среза.")
    p.add_argument("--sheet", help="Название листа XLSX.")
    p.add_argument("--top", type=int, default=5, help="Строк каждого списка в консоли, 0–100.")
    p.add_argument("--xlsx", type=Path, help="Имя нового отчёта с полной детализацией.")
    opts = p.parse_args()
    if not 0 <= opts.top <= 100:
        p.error("--top от 0 до 100")
    try:
        report = analyze(opts.file, opts.as_of, opts.from_month, opts.sheet)
        if opts.xlsx:
            export(opts.xlsx, report)
        if not opts.top:
            report.pop("company")
        for key in ("periods", "groups", "items", "rows", "checks"):
            report[key + "_count"] = len(report[key])
            report[key] = report[key][:opts.top]
        print(json.dumps(report, ensure_ascii=False, indent=2, default=decimal_text))
    except (ValueError, OSError, ImportError, ArithmeticError) as exc:
        p.exit(2, f"Ошибка. {exc}\n")


if __name__ == "__main__":
    main()
