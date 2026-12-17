"""Daily cash projections from one local 1C payment calendar. No network or bank access."""
from __future__ import annotations

import argparse
import json
import sys
from collections import defaultdict
from contextlib import closing
from datetime import date, timedelta
from decimal import Decimal
from pathlib import Path

from formats import day, lines, norm, number

ZERO = Decimal("0.00")
LIMIT = Decimal("9999999999999.99")
IN, OUT = "Поступление", "Выплата"
PLAN, DONE, VOID = "План", "Исполнено", "Отменено"
HEADERS = {
    "date": ("Дата", "Дата платежа", "Плановая дата"),
    "document": ("Документ", "Код платежа", "Номер документа", "Идентификатор"),
    "direction": ("Направление", "Вид движения", "Вид движения ДС"),
    "amount": ("Сумма", "Сумма платежа", "Сумма, руб.", "Сумма к оплате"),
    "confirmed": ("Подтверждено", "Подтверждено поступление", "Подтверждение"),
    "status": ("Статус", "Статус платежа"),
    "party": ("Контрагент", "Партнер"), "stage": ("Этап", "Этап оплаты", "Транш"),
    "category": ("Статья", "Статья ДДС", "Назначение платежа"),
    "currency": ("Валюта", "Валюта платежа"), "company": ("Организация", "Наша организация"),
}
REQUIRED = ("date", "document", "direction", "amount", "confirmed", "status")
ALIASES = {norm(label): key for key, labels in HEADERS.items() for label in labels}
DIRECTION = {"поступление": IN, "приход": IN, "выплата": OUT, "списание": OUT, "расход": OUT}
STATUS = {"план": PLAN, "запланировано": PLAN, "исполнено": DONE, "отменено": VOID}
FLAGS = {"да": True, "1": True, "true": True, "нет": False, "0": False, "false": False}


def parse_day(s):
    value = day(s)
    if value.year < 1900:
        raise ValueError("проверьте дату, ожидается год от 1900")
    return value


def rub(s):
    value = number(str(s).strip())
    if value > LIMIT:
        raise ValueError("слишком большая сумма для точности до копеек")
    return value.quantize(ZERO)


def columns(fields):
    if len(fields) > 128 or not all(fields) or len(set(map(norm, fields))) != len(fields):
        raise ValueError("Нужны до 128 непустых уникальных заголовков.")
    mapping = {}
    for i, label in enumerate(fields):
        key = ALIASES.get(norm(label))
        if key is not None:
            if key in mapping:
                raise ValueError(f"Есть несколько вариантов поля «{HEADERS[key][0]}». Оставьте один.")
            mapping[key] = i
    missing = [HEADERS[k][0] for k in REQUIRED if k not in mapping]
    if missing:
        raise ValueError("Отсутствуют поля: " + ", ".join(missing))
    return mapping


def identity(s):
    return " ".join(s.casefold().split())


def parse(raw, line, start, end, delay):
    if any(len(s) > 256 for s in raw.values()):
        raise ValueError("длина поля превышает 256 символов")
    if not raw["document"] or norm(raw["document"]).strip(":") in ("итого", "всего", "общий итог"):
        raise ValueError("нужен уникальный код платежа или документа, удалите итоги")
    if "currency" in raw and norm(raw["currency"]) not in {"руб", "руб.", "рубль", "₽", "rub", "643"}:
        raise ValueError("нужен один календарь в рублях, проверьте поле «Валюта»")
    status = STATUS.get(norm(raw["status"]))
    if not status:
        raise ValueError("статус должен быть «План», «Исполнено» или «Отменено»")
    direction = DIRECTION.get(norm(raw["direction"]))
    if not direction:
        raise ValueError("уточните направление: «Поступление» или «Выплата»")
    amount = rub(raw["amount"])
    if not amount:
        raise ValueError("нужна положительная сумма, направление задаётся отдельно")
    flag = norm(raw["confirmed"])
    if (flag or (status == PLAN and direction == IN)) and flag not in FLAGS:
        raise ValueError("в поле «Подтверждено» укажите «да» или «нет»")
    confirmed = FLAGS.get(flag, False) if direction == IN else False
    when = parse_day(raw["date"])
    if status == DONE and when >= start:
        raise ValueError("исполненная операция не предшествует прогнозу. Проверьте дату начального остатка")
    if status == PLAN and when < start:
        raise ValueError("плановая дата уже прошла. Сверьте оплату или укажите новую ожидаемую дату")
    plan = delayed = firm = ""
    if status == DONE:
        note = "Исполнено до начала прогноза. Сверить с начальным остатком."
    elif status == VOID:
        note = "Отменено. Исключено из расчёта."
    elif when > end:
        note = "За горизонтом прогноза."
    else:
        plan = when.isoformat()
        if direction == OUT or confirmed:
            firm = delayed = plan
            note = "Во всех сценариях по плану."
        else:
            later = when + timedelta(days=delay)
            if later <= end:
                delayed = later.isoformat()
                note = "Без подтверждения. В третьем сценарии исключено."
            else:
                note = (f"После сдвига дата {later:%d.%m.%Y} за горизонтом. "
                        "В третьем сценарии исключено.")
    return dict(line=line, document=raw["document"], stage=raw.get("stage", ""), company=raw.get("company", ""),
                party=raw.get("party", ""), category=raw.get("category", ""),
                direction=direction, amount=amount, confirmed=confirmed, status=status,
                date=when.isoformat(), plan=plan, delayed=delayed, confirmed_date=firm, note=note)


def read(path, sheet, start, end, delay):
    seen, documents, company = {}, {}, None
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
                    raise ValueError(f"Строка {line}. Нужна одна организация во всех строках.")
                company = current
            try:
                row = parse(raw, line, start, end, delay)
            except (ValueError, OverflowError) as err:
                raise ValueError(f"Строка {line}. {err}") from err
            code, stage = identity(row["document"]), identity(row["stage"])
            if (code, stage) in seen:
                raise ValueError(f"Строки {seen[code, stage]} и {line}. Повтор платежа или этапа.")
            if documents.setdefault(code, bool(stage)) != bool(stage):
                raise ValueError(f"Строка {line}. Документ целиком и по этапам учтён дважды.")
            seen[code, stage] = line
            yield row
    if not seen:
        raise ValueError("Нет строк под заголовком.")


def windows(days):
    """Return disjoint negative-closing intervals without summing daily deficits."""
    result = []
    active = None
    for row in days:
        d, gap = row["date"], row["gap"]
        if gap:
            if active is None:
                active = dict(start=d, days=0, peak_date=d, peak_gap=gap, recovery="")
                result.append(active)
            active["end"] = d
            active["days"] += 1
            if gap > active["peak_gap"]:
                active.update(peak_date=d, peak_gap=gap)
        elif active is not None:
            active["recovery"] = d
            active = None
    return result


def scenario(key, label, field, rows, dates, opening, reserve):
    ins, outs = defaultdict(lambda: ZERO), defaultdict(lambda: ZERO)
    for row in rows:
        if row[field]:
            group = ins if row["direction"] == IN else outs
            group[row[field]] += row["amount"]
    days = []
    balance = opening
    for d in dates:
        # Continue the unfunded balance through a gap. Never inject a fictitious loan.
        low = balance - outs[d]
        closing = low + ins[d]
        days.append(dict(date=d, opening=balance, inflow=ins[d], outflow=outs[d], closing=closing,
                         gap=max(ZERO, -closing), reserve_need=max(ZERO, reserve - closing),
                         intraday_need=max(ZERO, -low)))
        balance = closing
    worst = min(days, key=lambda x: x["closing"])

    def first(metric):
        return next((r["date"] for r in days if r[metric]), "")

    totals = dict(inflow=sum(ins.values(), ZERO), outflow=sum(outs.values(), ZERO), ending=balance,
                  minimum=worst["closing"], min_date=worst["date"], first_gap=first("gap"),
                  first_gap_amount=next((r["gap"] for r in days if r["gap"]), ZERO),
                  peak_gap=worst["gap"], gap_days=sum(bool(r["gap"]) for r in days),
                  first_reserve=first("reserve_need"), reserve_need=worst["reserve_need"],
                  first_intraday=first("intraday_need"),
                  first_intraday_amount=next((r["intraday_need"] for r in days if r["intraday_need"]), ZERO),
                  intraday_need=max(r["intraday_need"] for r in days))
    if max(totals["inflow"], totals["outflow"], totals["reserve_need"],
           max(abs(r["closing"]) for r in days)) > LIMIT:
        raise ValueError("Превышена точность отчёта в копейках. Сократите период.")
    return dict(key=key, label=label, totals=totals, days=days, gaps=windows(days))


def analyze(path, start, opening, horizon=30, reserve="0", delay=7, sheet=None):
    if type(horizon) is not int or not 1 <= horizon <= 366:
        raise ValueError("Горизонт должен быть от 1 до 366 календарных дней.")
    if type(delay) is not int or not 0 <= delay <= 365:
        raise ValueError("Задержка должна быть от 0 до 365 календарных дней.")
    at = parse_day(start)
    if (date.max - at).days < horizon - 1 + delay:
        raise ValueError("Проверьте дату начала и горизонт.")
    opening, reserve = rub(opening), rub(reserve)
    end = at + timedelta(days=horizon - 1)
    dates = [(at + timedelta(days=i)).isoformat() for i in range(horizon)]
    rows = sorted(read(path, sheet, at, end, delay),
                  key=lambda r: (r["date"], r["document"], r["stage"]))
    counts = dict(included=sum(bool(r["plan"]) for r in rows),
                  excluded=sum(r["status"] != PLAN for r in rows),
                  beyond=sum(r["status"] == PLAN and not r["plan"] for r in rows))
    profiles = [("plan", "По плану", "plan"), ("delayed", f"Сдвиг на {delay} дн.", "delayed"),
                ("confirmed", "Только подтверждённые", "confirmed_date")]
    scenarios = [scenario(*p, rows, dates, opening, reserve) for p in profiles]
    warnings = []
    if not counts["included"]:
        warnings.append("В выбранном периоде нет плановых операций. Проверьте даты и полноту календаря.")
    elif not scenarios[0]["totals"]["outflow"]:
        warnings.append("В периоде нет плановых выплат. Проверьте полноту календаря расходов.")
    elif not scenarios[0]["totals"]["inflow"]:
        warnings.append("В периоде нет плановых поступлений. Проверьте полноту календаря поступлений.")
    return dict(start=dates[0], end=dates[-1], horizon=horizon, delay=delay, currency="RUB", warnings=warnings,
                opening=opening, reserve=reserve, counts=counts, scenarios=scenarios, rows=rows)


def export(path, report):
    from workbook import write_workbook
    target = Path(path)
    if target.suffix.lower() != ".xlsx":
        raise ValueError("Укажите новое имя файла с расширением .xlsx.")
    try:
        stream = target.open("xb")
    except FileExistsError:
        raise ValueError("Файл уже существует. Выберите новое имя для отчёта.") from None
    try:
        with stream:
            write_workbook(stream, report)
    except Exception:
        target.unlink(missing_ok=True)
        raise


def main():
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8")
    p = argparse.ArgumentParser(description="Кассовые разрывы по локальному платёжному календарю в рублях.")
    p.add_argument("file", type=Path)
    p.add_argument("--start", required=True, help="Первый день прогноза, ГГГГ-ММ-ДД.")
    p.add_argument("--opening", required=True, help="Доступный остаток до начала первого дня, ₽.")
    p.add_argument("--horizon", type=int, default=30, help="Количество календарных дней, включая первый.")
    p.add_argument("--delay", type=int, default=7, help="Сдвиг неподтверждённых поступлений в днях.")
    p.add_argument("--reserve", default="0", help="Желаемый минимальный остаток на конец дня, ₽.")
    p.add_argument("--sheet", help="Название листа XLSX.")
    p.add_argument("--top", type=int, default=5, help="Лимит строк каждой таблицы в консоли, 0–100.")
    p.add_argument("--xlsx", type=Path, help="Новая книга с полной детализацией.")
    opts = p.parse_args()
    if not 0 <= opts.top <= 100:
        p.error("--top от 0 до 100")
    try:
        report = analyze(opts.file, opts.start, opts.opening, opts.horizon,
                         opts.reserve, opts.delay, opts.sheet)
        if opts.xlsx:
            export(opts.xlsx, report)
        report["rows"] = report["rows"][:opts.top]
        for item in report["scenarios"]:
            for k in ("days", "gaps"):
                item[k + "_count"] = len(item[k])
                item[k] = item[k][:opts.top]
        print(json.dumps(report, ensure_ascii=False, indent=2, default=str))
    except (ValueError, OSError, ImportError, OverflowError) as exc:
        p.exit(2, f"Ошибка. {exc}\n")


if __name__ == "__main__":
    main()
