"""Accounts receivable aging from one dated 1C balance export. Local files only."""
from __future__ import annotations

import argparse
import json
import sys
from collections import defaultdict
from contextlib import closing
from datetime import date
from decimal import Decimal
from pathlib import Path

from formats import day, lines, norm, number

ZERO = Decimal("0.00")
MAX_RUB = Decimal("9999999999999.99")  # 15 significant digits including kopecks
AGING = ("1–7 дней", "8–30 дней", "31–60 дней", "61–90 дней", "91+ дней")
HEADERS = {
    "company": ("Организация", "Наша организация", "Юрлицо", "Организация продавец"),
    "snapshot": ("Дата среза", "На дату", "Дата отчета", "Дата остатков"),
    "customer": ("Контрагент", "Покупатель", "Клиент", "Дебитор"),
    "document": ("Документ", "Номер документа", "Документ расчетов", "Документ расчетов с контрагентом"),
    "issued": ("Дата документа", "Дата реализации", "Дата отгрузки"),
    "due": ("Срок оплаты", "Дата оплаты по договору", "Плановая дата оплаты", "Срок платежа"),
    "balance": ("Остаток", "Остаток долга", "Остаток задолженности", "Сумма остатка", "Остаток, руб."),
    "contract": ("Договор", "Договор контрагента"), "stage": ("Этап", "Этап оплаты", "Транш"),
    "manager": ("Менеджер", "Ответственный"), "currency": ("Валюта", "Валюта расчетов"),
    "dispute": ("Спор", "Оспаривается"), "promise": ("Обещанная дата", "Обещанная дата оплаты"),
    "initial": ("Сумма к оплате",), "settled": ("Погашено",),
}
REQUIRED = ("snapshot", "customer", "document", "issued", "due", "balance")
ALIASES = {norm(label): k for k, labels in HEADERS.items() for label in labels}
FLAGS = {"": False, "0": False, "нет": False, "false": False,
         "1": True, "да": True, "true": True}


def columns(header):
    if len(header) > 128 or not all(header) or len({norm(x) for x in header}) != len(header):
        raise ValueError("Нужны до 128 непустых уникальных заголовков.")
    mapping = {}
    for i, label in enumerate(header):
        key = ALIASES.get(norm(label))
        if not key:
            continue
        if key in mapping:
            raise ValueError(f"Неоднозначный столбец «{HEADERS[key][0]}». Оставьте один вариант.")
        mapping[key] = i
    missing = [HEADERS[k][0] for k in REQUIRED if k not in mapping]
    if missing:
        raise ValueError("Не хватает столбцов: " + ", ".join(missing))
    if ("initial" in mapping) != ("settled" in mapping):
        raise ValueError("Для сверки нужны оба поля «Сумма к оплате» и «Погашено».")
    return mapping


def as_date(value, optional=False):
    if not value and optional:
        return None
    d = day(value)
    if optional and d == date.min:
        return None
    if d.year < 1900:
        raise ValueError("проверьте дату, год должен быть от 1900")
    return d


def money(value, signed=False):
    negative = signed and value.startswith(("-", "−"))
    amount = number(value[1:] if negative else value)
    if amount > MAX_RUB:
        raise ValueError("сумма слишком велика для отчёта в копейках")
    return (-amount if negative and amount else amount).quantize(ZERO)


def identity(s):
    return " ".join(s.casefold().split())


def parse(raw, line, at):
    def field(key, convert):
        try:
            return convert(raw.get(key, ""))
        except ValueError as err:
            raise ValueError(f"{HEADERS[key][0]} — {err}") from err

    if any(len(s) > 256 for s in raw.values()):
        raise ValueError("слишком длинное поле, максимум 256 символов")
    if field("snapshot", as_date) != at:
        raise ValueError("дата среза не совпадает с запрошенной датой отчёта")
    for k in ("customer", "document"):
        if not raw[k] or norm(raw[k]).strip(":") in {"итог", "итого", "всего", "общий итог"}:
            raise ValueError("нужны контрагент и документ, без итоговых строк")
    if "currency" in raw and norm(raw["currency"]) not in {"руб", "руб.", "рубль", "₽", "rub", "643"}:
        raise ValueError("ожидается валюта RUB во всех строках")
    issued = field("issued", as_date)
    due = field("due", lambda s: as_date(s, True))
    promise = field("promise", lambda s: as_date(s, True))
    if issued > at:
        raise ValueError("дата документа позже среза")
    if due and due < issued:
        raise ValueError("срок оплаты раньше документа, проверьте условия отдельно")
    if promise and promise < issued:
        raise ValueError("обещанная дата раньше документа")
    flag = norm(raw.get("dispute", ""))
    if flag not in FLAGS:
        raise ValueError("в поле «Спор» укажите да или нет")
    balance = field("balance", lambda s: money(s, signed=True))
    initial = settled = None
    if "initial" in raw and (raw["initial"] or raw["settled"]):
        initial, settled = field("initial", money), field("settled", money)
        if initial - settled != balance:
            raise ValueError("сумма к оплате за вычетом погашенного не равна остатку")
    row = {k: raw.get(k, "") for k in ("customer", "contract", "document", "stage", "manager")}
    row.update(line=line, issued=issued.isoformat(), due=due.isoformat() if due else "",
               initial=initial, settled=settled, balance=balance, disputed=FLAGS[flag],
               dispute_known=bool(flag), promise=promise.isoformat() if promise else "",
               missed=bool(balance > 0 and promise and promise < at),
               days=max(0, (at - due).days) if due and balance > 0 else None)
    return row


def read(path, sheet, at):
    seen, documents = {}, {}
    company = None
    with closing(lines(Path(path), sheet)) as stream:
        try:
            _, header = next(stream)
        except StopIteration:
            raise ValueError("Пустой файл.") from None
        mapping = columns(header)
        for i, cells in stream:
            if len(cells) != len(header):
                raise ValueError(f"Строка {i}. Число полей отличается от заголовка.")
            raw = {k: cells[j] for k, j in mapping.items()}
            if "company" in raw:
                current = identity(raw["company"])
                if not current or (company is not None and company != current):
                    raise ValueError(f"Строка {i}. Укажите одну организацию во всех строках.")
                company = current
            try:
                r = parse(raw, i, at)
            except ValueError as err:
                raise ValueError(f"Строка {i}. {err}") from err
            key = tuple(identity(r[k]) for k in ("customer", "contract", "document", "stage"))
            if key in seen:
                raise ValueError(f"Строки {seen[key]} и {i}. Повтор документа. Разделите этапы оплаты.")
            staged, issued = documents.setdefault(key[:3], (bool(key[3]), r["issued"]))
            if staged != bool(key[3]):
                raise ValueError(f"Строка {i}. Нельзя смешивать весь документ с отдельными этапами.")
            if r["issued"] != issued:
                raise ValueError(f"Строка {i}. На этапах одного документа разные даты документа.")
            seen[key] = i
            yield r
    if not seen:
        raise ValueError("Под заголовком нет строк данных.")


def category(r, at, horizon):
    if r["balance"] < 0:
        return "credit", "Кредитовый остаток"
    if not r["balance"]:
        return "closed", "Закрыто"
    if not r["due"]:
        return "unknown", "Срок неизвестен"
    delta = (date.fromisoformat(r["due"]) - at).days
    if delta < 0:
        return "overdue", AGING[sum(-delta > n for n in (7, 30, 60, 90))]
    if delta == 0:
        return "today", "Срок сегодня"
    if delta <= horizon:
        return "upcoming", "Ближайшие дни"
    return "later", "Позже"


def action(r, key):
    if key == "credit":
        return "Сверить назначение платежа и привязку к документам."
    if key == "closed":
        return "Остатка нет."
    checks = []
    if r["disputed"]:
        checks.append("Разобрать спор и проверить документы.")
    if key == "unknown":
        checks.append("Уточнить срок по договору.")
    if r["missed"]:
        checks.append("Проверить поступление после обещанной даты.")
    if checks:
        return " ".join(checks)
    if key == "overdue":
        return ("Сверить выписку и проверить обещанную дату." if r["promise"] else
                "Сверить выписку и уточнить дату платежа.")
    return "Проверить поступление к концу дня." if key == "today" else "Учесть в календаре платежей."


def summary(rows):
    amounts = dict.fromkeys(("gross", "overdue", "today", "upcoming", "later", "unknown",
                             "credit", "disputed", "overdue_disputed", "missed"), ZERO)
    closed = open_count = max_days = 0
    for r in rows:
        b = r["balance"]
        if b < 0:
            amounts["credit"] -= b
        elif not b:
            closed += 1
        else:
            open_count += 1
            amounts["gross"] += b
            amounts[r["category"]] += b
            max_days = max(max_days, r["days"] or 0)
            if r["disputed"]:
                amounts["disputed"] += b
                if r["category"] == "overdue":
                    amounts["overdue_disputed"] += b
            if r["missed"]:
                amounts["missed"] += b
    return dict(amounts, net=amounts["gross"] - amounts["credit"], closed=closed,
                open_count=open_count, max_days=max_days)


def analyze(path, as_of, horizon=7, sheet=None):
    if type(horizon) is not int or not 1 <= horizon <= 365:
        raise ValueError("Горизонт от 1 до 365 дней.")
    at = as_date(as_of)
    rows = list(read(path, sheet, at))
    aging = {k: dict(label=k, amount=ZERO, count=0) for k in AGING}
    customers, calendar = defaultdict(list), {}
    for r in rows:
        key, bucket = category(r, at, horizon)
        r.update(category=key, bucket=bucket, action=action(r, key))
        customers[identity(r["customer"])].append(r)
        if key == "overdue":
            aging[bucket]["amount"] += r["balance"]
            aging[bucket]["count"] += 1
        if key in ("today", "upcoming"):
            slot = calendar.setdefault(r["due"], dict(date=r["due"], amount=ZERO, disputed=ZERO, count=0))
            slot["amount"] += r["balance"]
            slot["count"] += 1
            if r["disputed"]:
                slot["disputed"] += r["balance"]
    totals = summary(rows)
    if max(totals["gross"], totals["credit"]) > MAX_RUB:
        raise ValueError("Превышена точность отчёта. Разделите выгрузку по клиентам.")
    clients = [dict(customer=min(r["customer"] for r in group), **summary(group))
               for group in customers.values()]
    clients.sort(key=lambda c: (-c["overdue"], -c["gross"], c["customer"]))
    order = ("overdue", "unknown", "today", "upcoming", "later", "credit", "closed")
    rows.sort(key=lambda r: (order.index(r["category"]), -abs(r["balance"]), r["due"],
                             r["customer"], r["contract"], r["document"], r["stage"]))
    return dict(as_of=at.isoformat(), horizon=horizon, currency="RUB", totals=totals,
                aging=list(aging.values()), rows=rows, customers=clients,
                calendar=[calendar[k] for k in sorted(calendar)])


def export(path, report):
    from workbook import write_workbook
    target = Path(path)
    if target.suffix.lower() != ".xlsx":
        raise ValueError("Укажите имя нового отчёта с расширением .xlsx.")
    try:
        stream = target.open("xb")
    except FileExistsError:
        raise ValueError("Этот файл уже существует. Выберите новое имя отчёта.") from None
    try:
        with stream:
            write_workbook(stream, report)
    except Exception:
        target.unlink(missing_ok=True)
        raise


def main():
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8")
    p = argparse.ArgumentParser(description="Дебиторская задолженность на дату среза, в рублях.")
    p.add_argument("file", type=Path)
    p.add_argument("--as-of", required=True, help="Дата остатков из 1С, ГГГГ-ММ-ДД.")
    p.add_argument("--horizon", type=int, default=7, help="Дней после даты среза для календаря, 1–365.")
    p.add_argument("--sheet", help="Имя листа XLSX.")
    p.add_argument("--top", type=int, default=5, help="Лимит каждой таблицы в консоли, 0–100.")
    p.add_argument("--xlsx", type=Path, help="Новая книга с полной детализацией.")
    opts = p.parse_args()
    if not 0 <= opts.top <= 100:
        p.error("--top от 0 до 100")
    try:
        report = analyze(opts.file, opts.as_of, opts.horizon, opts.sheet)
        if opts.xlsx:
            export(opts.xlsx, report)
        for key in ("rows", "customers", "calendar"):
            report[key + "_count"] = len(report[key])
            report[key] = report[key][:opts.top]
        print(json.dumps(report, ensure_ascii=False, indent=2, default=str))
    except (ValueError, OSError, ImportError, OverflowError) as err:
        p.exit(2, f"Ошибка. {err}\n")


if __name__ == "__main__":
    main()
