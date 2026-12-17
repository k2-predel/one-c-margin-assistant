"""Local, read-only 1C sales analysis. Monetary amounts in memory are integer kopecks."""
from __future__ import annotations

import argparse
import csv
import io
import json
import re
import sys
from calendar import monthrange
from collections import defaultdict
from dataclasses import dataclass
from datetime import date, datetime
from decimal import Decimal, ROUND_HALF_UP
from pathlib import Path

MAX_ROWS = 25_000
MB = 1024 * 1024
HEADERS = {
    'day': ('дата', 'период'),
    'doc': ('документ', 'регистратор'),
    'order': ('заказ', 'заказ клиента'),
    'kind': ('операция', 'вид операции'),
    'item': ('номенклатура', 'товар'),
    'qty': ('количество', 'кол-во'),
    'net': ('выручка без ндс', 'сумма без ндс', 'выручка (без ндс)'),
    'cost': ('себестоимость', 'себестоимость продаж', 'себестоимость без ндс'),
    'currency': ('валюта', 'валюта документа', 'валюта операции', 'код валюты', 'currency', 'currency code'),
}
RUBLES = {'rub', 'руб.', 'руб', '₽', 'рубль', 'рубля', 'рублей', 'российский рубль', '643'}
SALES = {'продажа', 'реализация', 'реализация товаров и услуг'}
RETURNS = {'возврат', 'возврат от покупателя', 'возврат товаров от клиента', 'возврат от клиента'}
DIMS = {'item': 'Товар', 'order': 'Заказ', 'doc': 'Документ', 'month': 'Месяц'}


@dataclass(frozen=True)
class Row:
    line: int
    day: date
    doc: str
    order: str
    item: str
    sale: bool
    net: int
    cost: int

    def key(self, dim):
        return self.day.isoformat()[:7] if dim == 'month' else getattr(self, dim)


def norm(s):
    return ' '.join(s.lower().replace('ё', 'е').split())


def number(s, digits=2):
    pattern = r'(?:[0-9]+|[0-9]{1,3}(?: [0-9]{3})+)(?:[.,][0-9]{1,' + str(digits) + r'})?'
    s = s.replace('\u00a0', ' ').replace('\u202f', ' ')
    if len(s) > 30 or not re.fullmatch(pattern, s):
        raise ValueError(f'нужно число без знака, до {digits} знаков после запятой')
    return Decimal(s.replace(' ', '').replace(',', '.'))


def day(s):
    try:
        if re.fullmatch(r'[0-9]{4}-[0-9]{2}-[0-9]{2}', s):
            return date.fromisoformat(s)
        if re.fullmatch(r'[0-9]{1,2}\.[0-9]{1,2}\.[0-9]{4}', s):
            return datetime.strptime(s, '%d.%m.%Y').date()
    except ValueError:
        pass
    raise ValueError('ожидается существующая дата ДД.ММ.ГГГГ или ГГГГ-ММ-ДД')


def period(value):
    if not value:
        return None
    if re.fullmatch(r'[0-9]{4}-[0-9]{2}', value):
        start = day(value + '-01')
        return start, start.replace(day=monthrange(start.year, start.month)[1])
    parts = value.split('..')
    if len(parts) != 2:
        raise ValueError('Период задайте как 2026-11 или 2026-11-01..2026-11-30.')
    start, end = map(day, parts)
    if start > end:
        raise ValueError('Начало периода позже конца.')
    return start, end


def lines(path, sheet=None):
    if path.suffix.lower() == '.xlsx':
        from workbook import read_sheet
        yield from read_sheet(path, sheet)
        return
    if sheet:
        raise ValueError('Выбор листа применим только к XLSX.')
    if path.suffix.lower() not in ('.csv', '.tsv', '.txt'):
        raise ValueError('Ожидается плоская выгрузка CSV, TSV или XLSX.')
    with path.open('rb') as f:
        data = f.read(5 * MB + 1)
    if len(data) > 5 * MB:
        raise ValueError('Выгрузка превышает 5 МиБ.')
    try:
        text = data.decode('utf-8-sig')
    except UnicodeDecodeError:
        text = data.decode('cp1251')
    if re.search(r'[\x00-\x08\x0b\x0c\x0e-\x1f]', text):
        raise ValueError('В файле есть управляющие символы.')
    sep = None
    for i, line in enumerate(io.StringIO(text, newline=None), 1):
        if not line.strip():
            continue
        if not sep:
            sep = '\t' if '\t' in line else ';' if ';' in line else ','
        try:
            row = next(csv.reader([line], delimiter=sep, strict=True, skipinitialspace=True))
        except csv.Error as e:
            raise ValueError(f'Строка {i}. Проверьте кавычки и переносы внутри полей.') from e
        yield i, [s.strip() for s in row]


def columns(header):
    result = {}
    if len(header) > 128:
        raise ValueError('Оставьте до 128 столбцов.')
    for key, aliases in HEADERS.items():
        choices = [j for j, h in enumerate(header) if norm(h) in aliases]
        if len(choices) > 1:
            raise ValueError(f'Неоднозначный столбец «{aliases[0]}».')
        if not choices and key not in ('order', 'qty', 'currency'):
            raise ValueError(f'Нужен столбец «{aliases[0]}».')
        if choices:
            result[key] = choices[0]
    return result


def read(path, sheet=None):
    src = lines(Path(path), sheet)
    try:
        head = next(src, None)
        if not head:
            raise ValueError('Пустой файл.')
        header = head[1]
        try:
            pos = columns(header)
        except ValueError as e:
            raise ValueError(f'Строка {head[0]}. {e}') from e
        rows, seen, limit = [], {}, 0
        invalid_currencies = []
        for count, (i, cells) in enumerate(src, 1):
            if count > MAX_ROWS:
                raise ValueError('В файле больше 25 000 операций.')
            if len(cells) != len(header):
                raise ValueError(f'Строка {i}. Число полей отличается от заголовка.')
            f = {k: cells[j] for k, j in pos.items()}
            if 'currency' in f and norm(f['currency']) not in RUBLES:
                value = f['currency'][:30]
                reason = f'Валюта «{value}» не поддерживается.' if value else 'Валюта не указана.'
                invalid_currencies.append(f'Строка {i}. {reason}')
                continue
            try:
                doc, item, order = f['doc'], f['item'], f.get('order', '')
                if not doc or not item or any(len(s) > 200 or re.match(r'^(итого|всего)(\s|$)', norm(s))
                                               for s in (doc, item, order)):
                    raise ValueError('проверьте документ, товар, заказ и уберите строки итогов')
                kind = norm(f['kind'])
                if kind not in SALES | RETURNS:
                    raise ValueError('нужна операция «Продажа» или «Возврат»')
                sign = 1 if kind in SALES else -1
                when = day(f['day'])
                if when.year < 1900:
                    raise ValueError('дата раньше 1900 года')
                amounts = []
                for key in ('net', 'cost'):
                    try:
                        amounts.append(sign * int(number(f[key]) * 100))
                    except ValueError as e:
                        raise ValueError(f'{HEADERS[key][0]} — {e}') from e
                net, cost = amounts
                limit += abs(net) + abs(cost)
                if limit > 2**52:
                    raise ValueError('суммы вне диапазона точного расчёта ассистента')
                qty = number(f['qty'], 6) if f.get('qty') else None
                if qty is not None and qty <= 0:
                    raise ValueError('количество должно быть положительным')
                fingerprint = (when, doc, order, item, sign, net, cost, qty)
                if fingerprint in seen:
                    raise ValueError(f'возможный повтор строки {seen[fingerprint]}. Сверьте детализацию документа')
                seen[fingerprint] = i
                rows.append(Row(i, when, doc, order, item, sign == 1, net, cost))
            except ValueError as e:
                raise ValueError(f'Строка {i}. {e}') from e
        if invalid_currencies:
            message = ' '.join(invalid_currencies[:5])
            if len(invalid_currencies) > 5:
                message += f' Ещё строк с ошибками — {len(invalid_currencies) - 5}.'
            raise ValueError(message + ' Допустимы только российские рубли (RUB, руб. или ₽). Смешивать валюты нельзя.')
        if not rows:
            raise ValueError('Под заголовком нет операций.')
        return rows
    finally:
        src.close()


def pct(profit, revenue):
    return Decimal(profit) * 100 / revenue if revenue > 0 else None


def rounded(x):
    if x is None:
        return None
    v = x.quantize(Decimal('0.01'), rounding=ROUND_HALF_UP)
    return format(abs(v) if not v else v, '.2f')


def rub(k):
    return format(Decimal(k) / 100, '.2f')


def difference(a, b):
    return None if a is None or b is None else rounded(a - b)


@dataclass(frozen=True)
class Total:
    count: int
    net: int
    cost: int

    @property
    def profit(self):
        return self.net - self.cost

    @property
    def margin(self):
        return pct(self.profit, self.net)

    def show(self):
        return dict(rows=self.count, revenue=rub(self.net), cost=rub(self.cost),
                    gross_profit=rub(self.profit), margin_pct=rounded(self.margin))


def total(rows):
    return Total(len(rows), sum(r.net for r in rows), sum(r.cost for r in rows))


def split(rows, dim):
    groups = defaultdict(list)
    for row in rows:
        groups[row.key(dim)].append(row)
    return {k: total(values) for k, values in groups.items()}


def select(source, dates, filters, label):
    selected = [r for r in source if (not dates or dates[0] <= r.day <= dates[1])
                and all(r.key(k) == v for k, v in filters.items())]
    if not selected:
        raise ValueError(f'{label}. Нет операций по заданным условиям. Отсутствие строк не равно нулевым продажам.')
    return selected


def summary(rows, bounds):
    all_ops = total(rows)
    before = total([r for r in rows if r.sale])
    dates = [r.day for r in rows]
    observed = (min(dates), max(dates))
    notes = []
    if all_ops.net <= 0:
        notes.append('Выручка неположительна, маржа не определена.')
    if any(not r.order for r in rows):
        notes.append('Есть строки без номера заказа. Не считайте их одним заказом.')
    if any(r.cost == 0 and r.net for r in rows):
        notes.append('Проверьте нулевую себестоимость и закрытие периода.')
    # No claim that an operation was linked to a particular sale unless the export proves it.
    if all_ops.count != before.count:
        notes.append('Возвраты учтены по дате операции. Продажи могли быть в другом периоде.')
    return dict(period=[d.isoformat() for d in (bounds or observed)],
                observed=[d.isoformat() for d in observed], **all_ops.show(),
                sales_only=before.show(), return_rows=all_ops.count-before.count,
                refund_amount=rub(before.net-all_ops.net),
                returns_profit_effect=rub(all_ops.profit-before.profit),
                returns_margin_pp=difference(all_ops.margin, before.margin), warnings=notes)


def grouped(rows, previous, dim):
    now, old = split(rows, dim), split(previous, dim)
    blank = Total(0, 0, 0)
    result = []
    for key in sorted(now.keys() | old.keys()):
        a, b = now.get(key, blank), old.get(key, blank)
        entry = dict(key=key or None, current=a.show() if a.count else None)
        if previous:
            entry.update(previous=b.show() if b.count else None,
                         delta_profit=rub(a.profit - b.profit),
                         delta_margin_pp=difference(a.margin, b.margin))
        result.append(entry)
    return result


def make_report(rows, previous, dim, bounds, prior, filters):
    if dim == 'order' and not any(r.order for r in rows + previous):
        raise ValueError('Нет номеров заказов. Для группировки выгрузите столбец «Заказ».')
    result = dict(currency='RUB', dimension=dim, filters=filters, current=summary(rows, bounds))
    if previous:
        a, b = total(rows), total(previous)
        result.update(previous=summary(previous, prior),
                      change=dict(revenue=rub(a.net-b.net), cost=rub(a.cost-b.cost),
                                  gross_profit=rub(a.profit-b.profit), margin_pp=difference(a.margin,b.margin)))
        if (bounds[1]-bounds[0]) != (prior[1]-prior[0]):
            result['current']['warnings'].append('В периодах разное число календарных дней.')
    entries = grouped(rows, previous, dim)
    for key, subset in [('current', rows), ('previous', previous)]:
        if not subset:
            continue
        for field, expected in [('revenue', total(subset).net), ('cost', total(subset).cost),
                                ('gross_profit', total(subset).profit)]:
            if sum(Decimal(x[key][field]) for x in entries if x[key]) != Decimal(rub(expected)):
                raise ArithmeticError('Суммы по группам не сошлись с общим итогом.')
    return result, entries


def brief(result, entries, top):
    current = [e for e in entries if e['current']]
    losses = sorted((e for e in current if Decimal(e['current']['gross_profit']) < 0),
                    key=lambda e: Decimal(e['current']['gross_profit']))
    winners = sorted((e for e in current if Decimal(e['current']['gross_profit']) > 0),
                     key=lambda e: -Decimal(e['current']['gross_profit']))
    result.update(groups=len(current), loss_groups=len(losses))
    if not top:
        return
    result.update(leaders=winners[:top], losses=losses[:top])
    if len(entries) <= top:
        result['all_groups'] = entries
        result.pop('leaders')
        result.pop('losses')
    if 'previous' in result and len(entries) > top:
        result['largest_changes'] = sorted(entries, key=lambda e: -abs(Decimal(e['delta_profit'])))[:top]


def run(argv=None):
    parser = argparse.ArgumentParser(description='Анализ продаж и возвратов из 1С, суммы в рублях без НДС.')
    parser.add_argument('file', type=Path)
    parser.add_argument('--sheet')
    parser.add_argument('--period', help='ГГГГ-ММ или ГГГГ-ММ-ДД..ГГГГ-ММ-ДД включительно')
    parser.add_argument('--compare', help='более ранний период')
    parser.add_argument('--prior-file', type=Path)
    parser.add_argument('--prior-sheet')
    parser.add_argument('--by', choices=DIMS, default='item')
    for key in ('item','doc','order'):
        parser.add_argument('--'+key)
    parser.add_argument('--top', type=int, default=5, help='0 отключает вывод названий групп')
    parser.add_argument('--trace', action='store_true', help='строки и документы, максимум 100')
    parser.add_argument('--xlsx', type=Path, help='новая книга с отчётом')
    args = parser.parse_args(argv)
    if not 0 <= args.top <= 100:
        raise ValueError('Допустимо от 0 до 100 групп.')
    current, prior = period(args.period), period(args.compare)
    if (args.prior_file or args.prior_sheet) and not prior:
        raise ValueError('Для второй выгрузки укажите --period и --compare.')
    if prior and (not current or prior[1] >= current[0]):
        raise ValueError('Для сравнения нужны два непересекающихся периода, --compare раньше --period.')
    if prior and args.by == 'month':
        raise ValueError('Для помесячного ряда задайте один общий диапазон без --compare.')
    filters = {key: getattr(args,key) for key in ('item','doc','order') if getattr(args,key) is not None}
    if any(not value.strip() for value in filters.values()):
        raise ValueError('Пустой фильтр.')
    source = read(args.file, args.sheet)
    rows = select(source, current, filters, 'Текущий период')
    previous = []
    if prior:
        before = read(args.prior_file or args.file, args.prior_sheet) if args.prior_file or args.prior_sheet else source
        previous = select(before, prior, filters, 'База сравнения')
    result, entries = make_report(rows, previous, args.by, current, prior, filters)
    brief(result, entries, args.top)
    if args.trace:
        if len(rows) + len(previous) > 100:
            raise ValueError('Для расшифровки свыше 100 строк сузьте фильтр или закажите --xlsx без --trace.')
        result['trace'] = [dict(period=p, line=r.line, date=r.day.isoformat(), document=r.doc,
                              order=r.order or None, item=r.item, operation='sale' if r.sale else 'return',
                              revenue=rub(r.net), cost=rub(r.cost), gross_profit=rub(r.net-r.cost))
                           for p, group in [('current',rows), ('previous',previous)] for r in group]
    if args.xlsx:
        from workbook import write_report
        write_report(args.xlsx, result, entries, rows, previous)
        result['excel_written'] = True
    return result


if __name__ == '__main__':
    for stream in (sys.stdout, sys.stderr):
        if hasattr(stream, 'reconfigure'):
            stream.reconfigure(encoding='utf-8')
    try:
        print(json.dumps(run(), ensure_ascii=False, indent=2))
    except (OSError, ValueError, ArithmeticError, ImportError) as exc:
        print('Ошибка:', exc, file=sys.stderr)
        sys.exit(2)
