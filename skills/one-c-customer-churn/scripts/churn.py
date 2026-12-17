"""Customer purchase cadence and historical revenue shortfalls from local 1C exports."""
from __future__ import annotations

import argparse
import json
import sys
from collections import Counter, defaultdict
from contextlib import closing
from dataclasses import dataclass
from datetime import date, timedelta
from decimal import Decimal, ROUND_CEILING, ROUND_HALF_UP, localcontext
from pathlib import Path
from statistics import median

from formats import day, lines, norm, number

HEADERS = ("Организация", "Валюта", "Дата", "Операция", "Код операции",
           "Код продажи", "Код клиента", "Клиент", "Менеджер", "Сумма")
CENT = Decimal("0.01")
ZERO = Decimal("0.00")
WATCH = {"Задержка", "Пауза"}
ACTIONS = {
    "В ритме": "Проверить план следующей поставки.",
    "Задержка": "Сверить открытые заказы и уточнить дату закупки.",
    "Пауза": "Проверить остатки клиента, договор и причину паузы.",
    "Архив": "Уточнить, действует ли договор. Вести отдельно от текущего риска.",
    "Мало данных": "Проверить, предполагает ли сделка повторную закупку.",
    "Нерегулярно": "Сверить сезонность и график проектных поставок.",
}


def money(x):
    return x.quantize(CENT, rounding=ROUND_HALF_UP)


@dataclass(frozen=True)
class Entry:
    row: int
    when: date
    key: str
    original: str
    code: str
    name: str
    manager: str
    amount: Decimal


def read(path, cutoff, sheet):
    """Validate the file as of cutoff. Links do not depend on the input row order."""
    org = None
    skipped = 0
    entries, names, managers = {}, {}, {}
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
                company, currency, stamp, kind, key, original, code, name, manager, total = (
                    row[j] for j in ix)
                when = day(stamp)
                if when > cutoff:
                    skipped += 1
                    continue
                if not all((company, key, code, name, manager)):
                    raise ValueError("укажите организацию, код операции, код и имя клиента, менеджера")
                if any(len(x) > 200 or not x.isprintable() for x in
                       (company, key, original, code, name, manager)):
                    raise ValueError("нужны однострочные названия и коды длиной до 200 знаков")
                if currency.upper() != "RUB" or org not in (None, company):
                    raise ValueError("используйте одну организацию и валюту RUB")
                org = company
                if key in entries:
                    raise ValueError("повторяется код операции")
                if names.setdefault(code, name) != name:
                    raise ValueError("у кода клиента разные названия")
                kind = norm(kind)
                if kind not in ("продажа", "возврат"):
                    raise ValueError("ожидается Продажа или Возврат")
                if bool(original) != (kind == "возврат"):
                    raise ValueError("код продажи заполняют только для возврата и обязательно")
                if not original and managers.setdefault((code, when), manager) != manager:
                    raise ValueError("разные менеджеры у одного клиента в день продажи")
                amount = number(total)
                if not 0 < amount <= 10**9:
                    raise ValueError("укажите сумму от 0,01 до 1 000 000 000 ₽")
                entries[key] = Entry(i, when, key, original, code, name, manager, money(amount))
            except ValueError as exc:
                raise ValueError(f"Строка {i}. {exc}") from exc
    if not entries:
        raise ValueError("Нет операций на дату среза.")
    refunds = Counter()
    for event in entries.values():
        if event.original:
            sale = entries.get(event.original)
            if not sale or sale.original or sale.when > event.when or sale.code != event.code:
                raise ValueError(f"Строка {event.row}. Проверьте ссылку на продажу, дату и клиента возврата.")
            refunds[event.original] += event.amount
            if refunds[event.original] > sale.amount:
                raise ValueError(f"Строка {event.row}. Сумма возвратов превышает продажу.")
    # A same-day return may come first in the file. Apply sales before refunds.
    return org, sorted(entries.values(), key=lambda e: (e.when, bool(e.original))), skipped


def snapshot(entries, cutoff):
    """Subtract only refunds known at this cutoff, on the original purchase day."""
    by_day = defaultdict(Counter)
    latest, sales = {}, {}
    for event in entries:
        if event.when > cutoff:
            break
        if not event.original:
            sales[event.key] = event
            latest[event.code] = event
            by_day[event.code][event.when] += event.amount
        else:
            by_day[event.code][sales[event.original].when] -= event.amount
    return by_day, latest


def profile(totals, client, cutoff, horizon):
    retained = sorted(d for d, x in totals.items() if x > 0)
    recent = retained[-7:]
    last = recent[-1] if recent else None
    idle = (cutoff - last).days if last else None
    cycle = ticket = due = None
    status, baseline = "Мало данных", ZERO
    if len(recent) >= 4:
        gaps = [Decimal((b - a).days) for a, b in zip(recent, recent[1:])]
        cycle = median(gaps)
        size = median([totals[d] for d in recent])
        ticket = money(size)
        if max(gaps) > 3 * cycle:
            status = "Нерегулярно"
        elif idle > max(180, 6 * cycle):
            status = "Архив"
        else:
            due = (last + timedelta(days=int(cycle.to_integral_value(rounding=ROUND_CEILING)))).isoformat()
            baseline = money(size * horizon / cycle)
            if idle >= 3 * cycle:
                status = "Пауза"
            elif 2 * idle >= 3 * cycle:
                status = "Задержка"
            else:
                status = "В ритме"
    return dict(code=client.code, name=client.name, manager=client.manager,
                days=len(retained), last=last.isoformat() if last else None, idle=idle,
                cycle=cycle, ticket=ticket, due=due, status=status, baseline=baseline,
                risk=baseline if status in WATCH else ZERO, action=ACTIONS[status])


def pct(shortfall, risk):
    return money(shortfall * 100 / risk) if risk else None


def history(entries, cutoff, horizon):
    # Each cohort is fixed before the next period starts. Never select customers
    # using their current status or credit later refunds to an earlier snapshot.
    step = timedelta(days=horizon)
    cut = cutoff - 6 * step
    totals, latest = snapshot(entries, cut)
    windows, cohorts, missed = [], [], Counter()
    for _ in range(6):
        end = cut + step
        cohort = {}
        for code, client in latest.items():
            row = profile(totals[code], client, cut, horizon)
            if row["status"] in WATCH:
                cohort[code] = row["risk"]
        totals, latest = snapshot(entries, end)
        shortfall = actual = ZERO
        returned = 0
        for code, expected in cohort.items():
            amount = sum((x for d, x in totals[code].items() if d > cut), ZERO)
            actual += amount
            gap = max(ZERO, expected - amount)
            shortfall += gap
            missed[code] += gap
            returned += int(amount > 0)
        risk = sum(cohort.values(), ZERO)
        windows.append(dict(cut=cut.isoformat(), end=end.isoformat(), at_risk=len(cohort),
                            risk=risk, actual=actual, shortfall=shortfall,
                            returned=returned, loss_pct=pct(shortfall, risk)))
        cohorts.append(cohort)
        cut = end
    return windows, cohorts, totals, latest, missed


def calibration(windows, cohorts):
    clients = len(set().union(*cohorts))
    observations = sum(map(len, cohorts))
    risk = sum((w["risk"] for w in windows), ZERO)
    shortfall = sum((w["shortfall"] for w in windows), ZERO)
    if clients < 2 or observations < 3 or not risk:
        return None, observations, clients
    # Keep numerator and denominator so that rounding happens only at the end.
    return (shortfall, risk), observations, clients


def estimate(amount, factor):
    if not factor:
        return None
    return money(amount * factor[0] / factor[1])


def sensitivity(missed, cohorts, factor, clients, exposures, current):
    """Omit one code from calibration only. Keep the current at-risk portfolio fixed."""
    if not factor or not factor[0] or not current:
        return None
    code = min(missed, key=lambda k: (-missed[k], k))
    amounts = [group[code] for group in cohorts if code in group]
    remaining = factor[1] - sum(amounts, ZERO)
    adjusted = None
    if clients >= 3 and exposures - len(amounts) >= 3 and remaining > 0:
        alternative = (factor[0] - missed[code], remaining)
        adjusted = sum((estimate(x, alternative) for x in current), ZERO)
    return dict(code=code, observations=len(amounts), shortfall=missed[code],
                share_pct=pct(missed[code], factor[0]), forecast_without=adjusted)


def validate(windows, cohorts):
    factor, _, _ = calibration(windows[:-1], cohorts[:-1])
    pred = None
    if factor and cohorts[-1]:
        pred = sum((estimate(x, factor) for x in cohorts[-1].values()), ZERO)
    actual = windows[-1]["shortfall"]
    return dict(loss_pct=pct(*factor) if factor else None, forecast=pred,
                actual=actual, error=abs(pred - actual) if pred is not None else None)


def summary(rows):
    counts = Counter(x["status"] for x in rows)
    delayed, paused = counts["Задержка"], counts["Пауза"]
    regular = delayed + paused + counts["В ритме"]
    forecast = None if any(x["forecast"] is None for x in rows) else sum(
        (x["forecast"] for x in rows), ZERO)
    return dict(total=len(rows), regular=regular, at_risk=delayed + paused,
                delayed=delayed, paused=paused, excluded=len(rows) - regular,
                baseline=sum((x["baseline"] for x in rows), ZERO),
                risk=sum((x["risk"] for x in rows), ZERO), forecast=forecast)

def analyze(path, as_of, horizon=30, sheet=None):
    if type(horizon) is not int or not 7 <= horizon <= 90:
        raise ValueError("Горизонт должен быть целым числом от 7 до 90 дней.")
    cutoff = as_of if type(as_of) is date else day(str(as_of))
    org, entries, skipped = read(path, cutoff, sheet)
    with localcontext() as ctx:
        ctx.prec = 48
        try:
            end = (cutoff + timedelta(days=horizon)).isoformat()
            windows, cohorts, totals, latest, missed = history(entries, cutoff, horizon)
            customers = [profile(totals[k], c, cutoff, horizon) for k, c in latest.items()]
        except OverflowError as exc:
            raise ValueError("Дата выходит за границы календаря. Проверьте даты продаж и среза.") from exc
        factor, exposures, clients = calibration(windows, cohorts)
        check = validate(windows, cohorts)
        customers.sort(key=lambda row: (-row["risk"], row["code"]))
        groups = defaultdict(list)
        for item in customers:
            item["forecast"] = estimate(item["risk"], factor) if item["status"] in WATCH else ZERO
            groups[item["manager"]].append(item)
        managers = [dict(manager=k, **summary(v)) for k, v in groups.items()]
        managers.sort(key=lambda row: (-row["risk"], row["manager"]))
        overall = dict(**summary(customers), loss_pct=pct(*factor) if factor else None,
                       exposures=exposures, clients=clients)
        influence = sensitivity(missed, cohorts, factor, clients, exposures,
                                [x["risk"] for x in customers if x["status"] in WATCH])
        start = entries[0].when
        warnings = []
        if skipped:
            warnings.append(f"После среза исключено строк — {skipped}.")
        if overall["excluded"]:
            warnings.append(f"Клиентов вне прогноза — {overall['excluded']}. Проверьте статусы и договоры.")
        if (cutoff - start).days <= 6 * horizon:
            warnings.append("История короткая. Для ранних периодов может не хватать покупок.")
        if not factor:
            warnings.append("Недостаточно истории задержек для оценки доли потерь.")
        elif clients < 10:
            warnings.append("История задержек охватывает менее 10 клиентов. Оценка чувствительна к отдельным сделкам.")
        if any(c["status"] in WATCH and c["cycle"] > horizon for c in customers):
            warnings.append("Для части клиентов горизонт короче цикла закупок. Проверьте даты отдельных поставок.")
        if check["error"] is None:
            warnings.append("Не удалось проверить прогноз на последнем периоде.")
        if not overall["at_risk"]:
            warnings.append("Нет задержек у клиентов с устойчивым ритмом. Проверьте исключённых.")
        if (cutoff - entries[-1].when).days >= horizon:
            warnings.append("За последний период нет операций. Проверьте полноту выгрузки.")
        return dict(org=org, as_of=cutoff.isoformat(), horizon=horizon, end=end, start=start.isoformat(),
                    rows=len(entries), skipped=skipped, customers=customers, managers=managers,
                    windows=windows, summary=overall, validation=check, sensitivity=influence,
                    warnings=warnings)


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
    p = argparse.ArgumentParser(description="Оценка риска оттока и выпадающей выручки по продажам из 1С.")
    p.add_argument("file", type=Path)
    p.add_argument("--as-of", required=True, help="Дата среза на конец дня ГГГГ-ММ-ДД.")
    p.add_argument("--horizon", default=30, type=int, help="Горизонт в днях, 7–90.")
    p.add_argument("--sheet", help="Лист книги XLSX.")
    p.add_argument("--top", type=int, default=10, help="Сколько клиентов и менеджеров показать в JSON, 0–100.")
    p.add_argument("--xlsx", type=Path, help="Новый файл с полным отчётом.")
    opts = p.parse_args()
    if not 0 <= opts.top <= 100:
        p.error("--top от 0 до 100")
    try:
        report = analyze(opts.file, opts.as_of, opts.horizon, opts.sheet)
        if opts.xlsx:
            export(opts.xlsx, report)
        if not opts.top:
            report.pop("org")
            if report["sensitivity"]:
                report["sensitivity"].pop("code")
        for key in ("customers", "managers"):
            report[key + "_count"] = len(report[key])
            report[key] = report[key][:opts.top]
        print(json.dumps(report, ensure_ascii=False, indent=2, default=lambda d: format(d, "f")))
    except (ValueError, OSError, ImportError, ArithmeticError) as exc:
        p.exit(2, f"Ошибка. {exc}\n")


if __name__ == "__main__":
    main()
