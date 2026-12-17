"""Customer contribution from one local 1C export. All calculations use net-of-VAT RUB."""
from __future__ import annotations

import argparse
import json
import sys
from collections import defaultdict
from contextlib import closing
from decimal import Decimal, ROUND_CEILING
from pathlib import Path

from formats import day, lines, norm, number

ZERO = Decimal("0.00")
LIMIT = Decimal("9999999999999.99")
SALE, RETURN, EXPENSE = "Продажа", "Возврат", "Расход"
OPS = {norm(k): k for k in (SALE, RETURN, EXPENSE)}
OPS.update({"реализация": SALE, "возврат от покупателя": RETURN, "прямой расход": EXPENSE})
EXPENSES = ("delivery", "service", "other")
HEADERS = {
    "date": ("Дата", "Дата документа"), "document": ("Документ", "Код документа", "Номер документа"),
    "customer": ("Контрагент", "Клиент", "Покупатель", "Код клиента"),
    "operation": ("Операция", "Вид операции"),
    "revenue": ("Выручка без НДС", "Выручка после скидки без НДС", "Сумма после скидки без НДС"),
    "cost": ("Себестоимость", "Себестоимость без НДС"),
    "discount": ("Скидка", "Скидка без НДС", "Сумма скидки"),
    "delivery": ("Доставка", "Логистика", "Доставка без НДС"),
    "service": ("Обслуживание", "Сервис", "Обслуживание без НДС"),
    "other": ("Прочие расходы", "Прочие прямые расходы", "Прочие расходы без НДС"),
    "source": ("Основание", "Документ продажи", "Документ-основание"),
    "currency": ("Валюта", "Валюта документа"),
    "company": ("Организация", "Наша организация"),
}
REQUIRED = ("date", "document", "customer", "operation", "revenue", "cost", *EXPENSES)
ALIASES = {norm(label): k for k, labels in HEADERS.items() for label in labels}


def identity(s):
    return " ".join(s.casefold().split())


def parse_date(s):
    value = day(s)
    if value.year < 1900:
        raise ValueError("проверьте дату, ожидается год от 1900")
    return value


def columns(header):
    if len(header) > 128 or not all(header) or len(set(map(norm, header))) != len(header):
        raise ValueError("Нужны до 128 непустых уникальных заголовков.")
    mapping = {}
    for i, label in enumerate(header):
        key = ALIASES.get(norm(label))
        if key is None:
            continue
        if key in mapping:
            raise ValueError(f"Оставьте одно поле «{HEADERS[key][0]}».")
        mapping[key] = i
    missing = [HEADERS[k][0] for k in REQUIRED if k not in mapping]
    if missing:
        raise ValueError("Не хватает полей: " + ", ".join(missing))
    return mapping


def parse(raw, line):
    def amount(key, optional=False):
        s = raw.get(key, "")
        if not s and optional:
            return None
        try:
            result = number(s)
            if result > LIMIT:
                raise ValueError("сумма слишком велика для точности до копеек")
            return result.quantize(ZERO)
        except ValueError as exc:
            raise ValueError(f"{HEADERS[key][0]} — {exc}") from exc

    if any(len(s) > 256 for s in raw.values()):
        raise ValueError("поле длиннее 256 символов")
    for key in ("customer", "document"):
        if not raw[key] or norm(raw[key]).strip(":") in {"итого", "всего", "общий итог", "итог"}:
            raise ValueError("нужны клиент и уникальный документ, удалите итоговые строки")
    if "currency" in raw and norm(raw["currency"]) not in {"руб", "руб.", "рубль", "₽", "rub", "643"}:
        raise ValueError("нужна единая валюта в рублях")
    op = OPS.get(norm(raw["operation"]))
    if not op:
        raise ValueError("операция должна быть «Продажа», «Возврат» или «Расход»")
    source = raw.get("source", "")
    if op != RETURN and source:
        raise ValueError("поле «Основание» заполняется только для возврата")
    revenue, cost = amount("revenue"), amount("cost")
    discount = amount("discount", True)
    if op != SALE and discount:
        raise ValueError("скидка указывается только по продаже, возврат введите по фактической сумме")
    if op == EXPENSE:
        if revenue or cost:
            raise ValueError("для отдельного расхода выручка и себестоимость должны быть нулевыми")
    elif not revenue:
        raise ValueError("сумма продажи или возврата должна быть положительной")
    if op == RETURN:
        revenue, cost = -revenue, -cost
    gross = revenue - cost
    fees = {key: amount(key, True) for key in EXPENSES}
    missing = [HEADERS[k][0] for k in EXPENSES if fees[k] is None]
    contribution = None if missing else gross - sum(fees.values(), ZERO)
    return dict(line=line, date=parse_date(raw["date"]).isoformat(), customer=raw["customer"],
                document=raw["document"], operation=op, source=source, revenue=revenue, cost=cost,
                gross=gross, discount=discount if op == SALE else None, contribution=contribution,
                company=raw.get("company", ""), missing=missing, prior=False, unmatched=False,
                **fees)


def read(path, sheet):
    seen, company = {}, None
    with closing(lines(Path(path), sheet)) as it:
        try:
            _, header = next(it)
        except StopIteration:
            raise ValueError("Пустой файл.") from None
        mapping = columns(header)
        for line, cells in it:
            if len(cells) != len(header):
                raise ValueError(f"Строка {line}. Число полей отличается от заголовка.")
            raw = {k: cells[i] for k, i in mapping.items()}
            if "company" in raw:
                current = identity(raw["company"])
                if not current or (company is not None and current != company):
                    raise ValueError(f"Строка {line}. Укажите одну организацию во всех строках.")
                company = current
            try:
                row = parse(raw, line)
            except ValueError as exc:
                raise ValueError(f"Строка {line}. {exc}") from exc
            doc = identity(row["document"])
            if doc in seen:
                raise ValueError(f"Строки {seen[doc]} и {line}. Повтор документа, нужна одна строка на документ.")
            seen[doc] = line
            yield row


def reconcile(rows, start, end):
    """Validate cumulative refunds through end, including refunds before the report window."""
    docs = {identity(r["document"]): r for r in rows}
    used = defaultdict(lambda: [ZERO, ZERO])
    for r in rows:
        if r["operation"] != RETURN or r["date"] > end:
            continue
        key = identity(r["source"])
        sale = docs.get(key)
        if not sale:
            r["unmatched"] = True
            continue
        if (sale["operation"] != SALE or sale["date"] > r["date"]
                or identity(sale["customer"]) != identity(r["customer"])):
            raise ValueError(f"Строка {r['line']}. Проверьте дату, клиента и документ продажи по возврату.")
        used[key][0] -= r["revenue"]
        used[key][1] -= r["cost"]
        if used[key][0] > sale["revenue"] or used[key][1] > sale["cost"]:
            raise ValueError(f"Строка {r['line']}. Сумма возвратов или восстановленная себестоимость выше продажи.")
        r["prior"] = sale["date"] < start


def checks_for(r):
    if r["missing"]:
        yield ("Нет сумм в полях: " + ", ".join(r["missing"]),
               "Уточнить затраты. Ноль допустим только при отсутствии расхода.")
    if r["unmatched"]:
        yield ("Нет исходной продажи", "Сверить документ, клиента, сумму и себестоимость возврата.")
    if r["prior"]:
        yield ("Возврат по прошлому периоду", "Рассмотреть вместе с исходной продажей за более длинный период.")
    if r["operation"] == SALE and r["discount"] is None:
        yield ("Скидка не указана", "Проверить, что выручка уже после скидки. Сумма скидок неизвестна.")


def summary(rows):
    def total(key, scope):
        result = ZERO
        for r in scope:
            if r[key] is None:
                return None
            result += r[key]
        return result

    sales = [r for r in rows if r["operation"] == SALE]
    refunds = [r for r in rows if r["operation"] == RETURN]
    t = {k: total(k, rows) for k in ("revenue", "cost", "gross", *EXPENSES, "contribution")}
    t.update(sales=total("revenue", sales), refunds=-total("revenue", refunds),
             discount=total("discount", sales), documents=len(rows),
             missing=sum(bool(r["missing"]) for r in rows), unmatched=sum(r["unmatched"] for r in rows),
             prior=sum(r["prior"] for r in rows))
    if any(abs(x) > LIMIT for x in t.values() if isinstance(x, Decimal)):
        raise ValueError("Сумма превышает точность отчёта в копейках. Сократите период.")
    t["margin"] = (t["contribution"] / t["revenue"]
                   if t["revenue"] > 0 and t["contribution"] is not None else None)
    return t


def customer(group, target):
    t = summary(group)
    t.update(customer=min(r["customer"] for r in group), comparable=False, gap=None, breakeven=None)
    if t["missing"]:
        status, action = "Неполные затраты", "Заполнить пропуски в расходах по документам."
    elif t["unmatched"]:
        status, action = "Сверить возврат", "Запросить исходную продажу и сверить сумму возврата."
    elif t["prior"]:
        status, action = "Другой период", "Включить в анализ период исходной продажи."
    elif t["revenue"] <= 0:
        status, action = "Нет базы", "Сверить продажи, возвраты и даты отнесения расходов."
    else:
        t["comparable"] = True
        t["breakeven"] = max(ZERO, -t["contribution"])
        # Compare exact amounts before rounding. One kopeck less must fall short of target.
        delta = t["revenue"] * target - t["contribution"]
        t["gap"] = max(delta, ZERO).quantize(ZERO, rounding=ROUND_CEILING)
        if t["gap"] > LIMIT:
            raise ValueError("Отклонение от цели превышает точность отчёта. Сократите период.")
        if t["contribution"] < 0:
            status = "Убыток"
        elif delta > 0:
            status = "Ниже цели"
        else:
            status = "Цель достигнута"
        if delta <= 0:
            action = "Проверить устойчивость результата за другие периоды."
        elif t["gross"] < t["revenue"] * target:
            action = "Сверить цены и себестоимость. Даже без прямых расходов цель не достигнута."
        else:
            focus = max(EXPENSES, key=t.get)
            action = {"delivery": "Проверить тарифы и возможность объединять отгрузки.",
                      "service": "Сверить часы обслуживания и условия договора.",
                      "other": "Расшифровать прочие расходы и проверить их привязку."}[focus]
    return dict(t, status=status, action=action)


def analyze(path, start, end, target="10", sheet=None):
    start, end = parse_date(start).isoformat(), parse_date(end).isoformat()
    if start > end:
        raise ValueError("Начало периода позже окончания.")
    percent = number(str(target).strip(), digits=2)
    if percent > 100:
        raise ValueError("Цель укажите от 0 до 100 процентов.")
    ratio = percent / 100
    data = sorted(read(path, sheet), key=lambda r: (r["date"], r["document"]))
    reconcile(data, start, end)
    rows = [r for r in data if start <= r["date"] <= end]
    if not rows:
        raise ValueError("В выбранном периоде нет документов.")
    by_client, checks = defaultdict(list), []
    for r in rows:
        by_client[identity(r["customer"])].append(r)
        issues = list(checks_for(r))
        r["note"] = ". ".join(msg for msg, _ in issues)
        for issue, action in issues:
            checks.append(dict(line=r["line"], customer=r["customer"], document=r["document"],
                               issue=issue, action=action))
    clients = [customer(group, ratio) for group in by_client.values()]
    clients.sort(key=lambda c: (not c["comparable"], c["contribution"] or ZERO, c["customer"]))
    return dict(start=start, end=end, currency="RUB", company=rows[0]["company"], target=ratio,
                totals=summary(rows), customers=clients, rows=rows, checks=checks)


def export(path, report):
    from workbook import write_workbook
    target = Path(path)
    if target.suffix.lower() != ".xlsx":
        raise ValueError("Укажите новое имя отчёта с расширением .xlsx.")
    try:
        stream = target.open("xb")
    except FileExistsError:
        raise ValueError("Отчёт уже существует. Укажите новое имя файла.") from None
    try:
        with stream:
            write_workbook(stream, report)
    except Exception:
        target.unlink(missing_ok=True)
        raise


def main():
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8")
    p = argparse.ArgumentParser(description="Вклад покупателей после прямых затрат, в рублях без НДС.")
    p.add_argument("file", type=Path)
    p.add_argument("--start", required=True, help="Начало периода, ГГГГ-ММ-ДД.")
    p.add_argument("--end", required=True, help="Конец периода включительно.")
    p.add_argument("--target", default="10", help="Ориентир рентабельности в процентах, 0–100.")
    p.add_argument("--sheet", help="Имя листа XLSX.")
    p.add_argument("--top", type=int, default=5, help="Строк каждой таблицы в консоли, 0–100.")
    p.add_argument("--xlsx", type=Path, help="Новый отчёт Excel с полной детализацией.")
    opts = p.parse_args()
    if not 0 <= opts.top <= 100:
        p.error("--top от 0 до 100")
    try:
        report = analyze(opts.file, opts.start, opts.end, opts.target, opts.sheet)
        if opts.xlsx:
            export(opts.xlsx, report)
        if opts.top == 0:
            report.pop("company")
        for key in ("customers", "rows", "checks"):
            report[key + "_count"] = len(report[key])
            report[key] = report[key][:opts.top]
        print(json.dumps(report, ensure_ascii=False, indent=2, default=str))
    except (ValueError, OSError, ImportError, OverflowError) as exc:
        p.exit(2, f"Ошибка. {exc}\n")


if __name__ == "__main__":
    main()
