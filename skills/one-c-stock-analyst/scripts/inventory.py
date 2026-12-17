"""Point-in-time inventory screening. No network access, writes only an explicitly named workbook."""
from __future__ import annotations

import argparse
from collections import defaultdict
from datetime import timedelta
from decimal import Decimal as D, ROUND_HALF_UP, ROUND_CEILING
import json
from pathlib import Path
import sys

from formats import day, lines, norm, number

FIELDS = {
    "warehouse": ("склад", "warehouse"),
    "sku": ("артикул", "код номенклатуры", "sku"),
    "item": ("номенклатура", "товар", "item"),
    "unit": ("единица", "ед. изм.", "единица измерения", "unit"),
    "qty": ("остаток", "конечный остаток", "остаток на складе", "qty"),
    "reserved": ("резерв", "в резерве", "reserved"),
    "unit_cost": ("себестоимость единицы", "себестоимость за единицу", "цена учета", "unit_cost"),
    "as_of": ("дата среза", "дата остатков", "as_of"),
    "window": ("период продаж, дней", "период продаж", "window_days"),
    "sold": ("продано", "продано за период", "sold"),
    "last_sale": ("последняя продажа", "дата последней продажи", "last_sale"),
    "history_days": ("дней истории", "дней наблюдения", "history_days"),
    "special": ("особый запас", "исключение", "special"),
}
REQUIRED = ("warehouse", "sku", "item", "unit", "qty", "reserved", "unit_cost")
COUNTS = {"шт", "шт.", "штук", "штука", "штуки", "pcs", "pc"}
MONEY = ("value", "reserved_value", "review_value", "excess_value")
STATUSES = ("Без продаж", "Избыток", "Ниже цели", "В норме", "Проверить", "В резерве", "Нет остатка", "Особый запас")
MAX_ROWS = 25000
ZERO = D("0")


def money(amount):
    return amount.quantize(D("0.01"), rounding=ROUND_HALF_UP)


def decimal_string(x):
    return format(x, "f") if isinstance(x, D) else x


def columns(header):
    if len(header) > 128:
        raise ValueError("Допустимо до 128 столбцов.")
    indices = {}
    for field, aliases in FIELDS.items():
        found = [j for j, h in enumerate(header) if norm(h) in aliases]
        if len(found) > 1:
            raise ValueError(f"Неоднозначный столбец «{aliases[0]}». Оставьте один.")
        if found:
            indices[field] = found[0]
        elif field in REQUIRED:
            raise ValueError(f"Нужен столбец «{aliases[0]}».")
    return indices


def parse_number(fields, key, digits=3, optional=False):
    raw = fields.get(key, "")
    if not raw and optional:
        return None
    try:
        result = number(raw, digits) if digits else number(raw, 3)
        if result >= 10**11 or (not digits and result != result.to_integral_value()):
            raise ValueError("проверьте размер и точность числа")
        return int(result) if not digits else result
    except ValueError as exc:
        raise ValueError(f"«{FIELDS[key][0]}» — {exc}") from exc


def parse_row(fields, line, as_of, window):
    for k in ("warehouse", "sku", "item", "unit"):
        if not 1 <= len(fields[k]) <= 200:
            raise ValueError(f"«{FIELDS[k][0]}» — заполните поле, максимум 200 символов")
    if "as_of" in fields and day(fields["as_of"]) != as_of:
        raise ValueError("дата среза отличается от выбранной")
    if "window" in fields and parse_number(fields, "window", 0) != window:
        raise ValueError("период продаж не совпадает с --window-days")
    unit = fields["unit"]
    if norm(unit) in COUNTS:
        unit = "шт"
    q = parse_number(fields, "qty")
    r = parse_number(fields, "reserved")
    cost = parse_number(fields, "unit_cost", 4)
    s = parse_number(fields, "sold", optional=True)
    if r > q:
        raise ValueError("резерв превышает остаток")
    if q and not cost:
        raise ValueError("нулевая себестоимость при ненулевом остатке. Сверьте оценку")
    if unit == "шт" and any(x is not None and x != int(x) for x in (q, r, s)):
        raise ValueError("дробное количество в штуках")
    h = parse_number(fields, "history_days", 0, optional=True)
    if h is not None and h > 100000:
        raise ValueError("проверьте число дней истории")
    last = day(fields["last_sale"]) if fields.get("last_sale") else None
    days = (as_of - last).days if last else None
    if days is not None:
        if days < 0:
            raise ValueError("последняя продажа позже даты среза")
        if s is not None and (s > 0) != (days < window):
            raise ValueError("последняя продажа противоречит количеству за период")
    flag = norm(fields.get("special", ""))
    if flag not in ("", "нет", "0", "no", "false", "да", "1", "yes", "true"):
        raise ValueError("особый запас отметьте «да» или «нет»")
    return dict(line=line, warehouse=fields["warehouse"], sku=fields["sku"], item=fields["item"],
                unit=unit, qty=q, reserved=r, free=q-r, unit_cost=cost, value=money(q*cost),
                reserved_value=money(r*cost), last_sale=last.isoformat() if last else None,
                days_idle=days, history_days=h, sold=s, special=flag in ("да", "1", "yes", "true"),
                coverage_days=None, target_qty=None, need_qty=None, excess_qty=ZERO, transfer_qty=ZERO,
                review_value=money(ZERO), excess_value=money(ZERO))


def classify(row, window, target, idle):
    """One status per row. Missing history and exceptional stock never become transfer sources."""
    q, free, sold, history, days = (row[k] for k in ("qty", "free", "sold", "history_days", "days_idle"))
    valid = history is not None and history >= window and sold is not None and not row["special"]
    recent = idle >= window or (days is not None and days < idle)
    if valid and sold and recent:
        step = D(1) if row["unit"] == "шт" else D("0.001")
        goal = (sold * target / window).quantize(step, rounding=ROUND_CEILING)
        row["target_qty"] = goal
        row["need_qty"] = max(ZERO, goal-free)
        row["coverage_days"] = (free * window / sold).quantize(D("0.1"), rounding=ROUND_HALF_UP)
    if not q:
        return "Нет остатка", "На дату среза остаток нулевой.", "Уточнить спрос и ближайшие поставки."
    if not free:
        return "В резерве", "Всё количество зарезервировано.", "Сверить сроки заказов и отгрузок."
    if row["special"]:
        return "Особый запас", "Действует исключение из общей нормы.", "Сверить с планом сезона, проекта или страховым нормативом."
    if history is None or history < window:
        return "Проверить", "Мало подтверждённых дней наблюдения.", "Уточнить дату появления товара и перерывы в наличии."
    if sold is None:
        return "Проверить", "Нет данных о продажах за окно.", "Сверить количество продаж с 1С."
    if not sold and (history < idle or (idle > window and (days is None or days < idle))):
        return "Проверить", "За окно продаж нет, порог простоя не подтверждён.", "Расширить историю продаж и проверить даты."
    if sold and idle < window and days is None:
        return "Проверить", "Для короткого порога нужна дата последней продажи.", "Добавить дату последней продажи."
    if (not sold or (days is not None and days >= idle)) and history >= idle:
        row["review_value"] = money(free * row["unit_cost"])
        row["target_qty"] = row["need_qty"] = row["coverage_days"] = None
        return "Без продаж", f"Нет продаж за последние {idle} дн.", "Проверить сезонность и спрос на других складах."
    if not sold:
        return "Проверить", "Нет базы для оценки спроса.", "Сверить историю."
    if free > row["target_qty"]:
        row["excess_qty"] = free-row["target_qty"]
        row["excess_value"] = money(row["excess_qty"]*row["unit_cost"])
        return "Избыток", f"Запас превышает норму покрытия ({target} дн.).", "Сверить план закупок и возможность перемещения."
    if row["need_qty"]:
        return "Ниже цели", f"Запас ниже нормы покрытия ({target} дн.).", "Сверить поставки и потребность в пополнении."
    return "В норме", "Свободный запас соответствует цели.", "Сверить ближайшую поставку."


def transfers(rows):
    """Allocate each free excess unit once, matching SKU, unit and item. No writes to 1C."""
    supply, demand = defaultdict(list), defaultdict(list)
    for r in rows:
        key = norm(r["sku"]), norm(r["unit"]), norm(r["item"])
        if r["status"] in ("Избыток", "Без продаж"):
            supply[key].append(r)
        if r["status"] in ("Ниже цели", "Нет остатка", "В резерве") and r["need_qty"]:
            demand[key].append(r)
    result = []
    for key in sorted(supply.keys() & demand.keys()):
        sources = sorted(supply[key], key=lambda x: (x["status"] != "Без продаж", x["line"]))
        # Displayed days are rounded. Rank by the underlying ratio instead.
        targets = sorted(demand[key], key=lambda x: (x["free"] / x["sold"], x["line"]))
        i = 0
        for dst in targets:
            need = dst["need_qty"]
            while need and i < len(sources):
                src = sources[i]
                available = src["free"] if src["status"] == "Без продаж" else src["excess_qty"]
                take = min(available - src["transfer_qty"], need)
                result.append(dict(sku=src["sku"], item=src["item"], unit=src["unit"], source=src["warehouse"],
                                   destination=dst["warehouse"], qty=take, source_line=src["line"],
                                   destination_line=dst["line"]))
                src["transfer_qty"] += take
                need -= take
                if src["transfer_qty"] == available:
                    i += 1
    return result


def summary(rows):
    out = {key: sum((r[key] for r in rows), money(ZERO)) for key in MONEY}
    out.update(positions=len(rows), unknown_count=sum(r["status"] == "Проверить" for r in rows),
               attention_value=out["review_value"] + out["excess_value"])
    return out


def analyze(path, as_of=None, *, window_days=90, target_days=45, idle_days=90,
            sheet=None, warehouse=None, sku=None):
    if not all(type(n) is int and 1 <= n <= 3650 for n in (window_days, target_days, idle_days)):
        raise ValueError("Пороги и длительность окна задайте целым числом дней от 1 до 3650.")
    cutoff = day(as_of) if as_of else None
    data = lines(Path(path), sheet)
    rows, seen, stock = [], {}, ZERO
    try:
        head = next(data, None)
        if not head:
            raise ValueError("Пустой файл.")
        header = head[1]
        pos = columns(header)
        for ln, cells in data:
            if len(seen) >= MAX_ROWS:
                raise ValueError(f"Максимум {MAX_ROWS} позиций на файл.")
            if len(cells) != len(header):
                raise ValueError(f"Строка {ln}. Число полей отличается от заголовка.")
            f = {k: cells[i] for k, i in pos.items()}
            try:
                if not cutoff:
                    if not f.get("as_of"):
                        raise ValueError("нужна дата среза или --as-of")
                    cutoff = day(f["as_of"])
                r = parse_row(f, ln, cutoff, window_days)
                key = norm(r["warehouse"]), norm(r["sku"])
                if key in seen:
                    raise ValueError(f"такая пара склада и артикула уже есть в строке {seen[key]}. Сверьте партии")
                seen[key] = ln
                if (warehouse and key[0] != norm(warehouse)) or (sku and key[1] != norm(sku)):
                    continue
                r["status"], r["reason"], r["action"] = classify(r, window_days, target_days, idle_days)
                stock += r["value"]
                if stock > D("9999999999999.99"):
                    raise ValueError("сумма остатков превышает точность отчёта")
                rows.append(r)
            except ValueError as exc:
                raise ValueError(f"Строка {ln}. {exc}") from exc
    finally:
        data.close()
    if not rows:
        raise ValueError("Нет позиций. Проверьте файл и фильтры.")
    by_store, by_status = defaultdict(list), defaultdict(list)
    for r in rows:
        by_store[norm(r["warehouse"])].append(r)
        by_status[r["status"]].append(r)
    moves = transfers(rows)
    rows.sort(key=lambda r: (-(r["review_value"] + r["excess_value"]), -r["value"], r["line"]))
    report = dict(as_of=cutoff.isoformat(), window_start=(cutoff-timedelta(days=window_days-1)).isoformat(),
                  window_days=window_days, target_days=target_days, idle_days=idle_days, currency="RUB",
                  totals=summary(rows), rows=rows, transfers=moves,
                  warehouses=[dict(warehouse=group[0]["warehouse"], **summary(group))
                              for group in by_store.values()],
                  statuses=[dict(status=key, **summary(by_status[key])) for key in STATUSES if by_status[key]])
    return json.loads(json.dumps(report, default=decimal_string, ensure_ascii=False))


def main():
    parser = argparse.ArgumentParser(description="Остатки и неликвиды по складам из плоской выгрузки 1С.")
    parser.add_argument("file", type=Path)
    parser.add_argument("--as-of", help="Дата среза включительно. Обязательна без столбца даты.")
    parser.add_argument("--window-days", type=int, default=90, help="Длительность периода продаж в выгрузке (90).")
    parser.add_argument("--target-days", type=int, default=45, help="Целевое покрытие в днях (45).")
    parser.add_argument("--idle-days", type=int, default=90, help="Срок без продаж в днях (90).")
    parser.add_argument("--sheet")
    parser.add_argument("--warehouse")
    parser.add_argument("--sku")
    parser.add_argument("--top", type=int, default=5, help="Сколько строк каждой детализации показать, 0–100.")
    parser.add_argument("--xlsx", type=Path, help="Новый отчёт Excel по всем выбранным позициям.")
    args = parser.parse_args()
    if not 0 <= args.top <= 100:
        parser.error("--top от 0 до 100")
    try:
        report = analyze(args.file, args.as_of, window_days=args.window_days, target_days=args.target_days,
                         idle_days=args.idle_days, sheet=args.sheet, warehouse=args.warehouse, sku=args.sku)
        if args.xlsx:
            from workbook import export_xlsx
            if args.xlsx.suffix.lower() != ".xlsx":
                raise ValueError("Выберите расширение .xlsx")
            export_xlsx(args.xlsx, report)
        report["warehouses"].sort(key=lambda r: -D(r["attention_value"]))
        for key in ("rows", "transfers", "warehouses"):
            report[key + "_count"] = len(report[key])
            report[key] = report[key][:args.top]
        print(json.dumps(report, ensure_ascii=False, indent=2))
    except (OSError, ValueError, OverflowError, ImportError) as exc:
        parser.exit(2, f"Ошибка. {exc}\n")


if __name__ == "__main__":
    main()
