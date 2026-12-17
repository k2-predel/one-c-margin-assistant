"""Read local CSV, TSV and optional Excel files. Never execute formulas or change the source."""
from __future__ import annotations

import csv
import io
import re
import zipfile
from datetime import date, datetime
from decimal import Decimal


def read_sheet(path, sheet):
    try:
        import openpyxl
    except ImportError as exc:
        raise ValueError('Для чтения XLSX нужен openpyxl. Можно сохранить лист в CSV.') from exc
    if path.stat().st_size > 10 * 1024**2:
        raise ValueError('Размер книги превышает 10 МиБ.')
    try:
        with zipfile.ZipFile(path) as z:
            if sum(f.file_size for f in z.infolist()) > 64 * 1024**2 or len(z.infolist()) > 2000:
                raise ValueError('Слишком большая распакованная книга. Сохраните лист в CSV.')
            if any(n.lower().endswith('vbaproject.bin') for n in z.namelist()):
                raise ValueError('Используйте книгу без макросов.')
        book = openpyxl.load_workbook(path, read_only=True, data_only=False, keep_links=False)
        try:
            if not sheet and len(book.worksheets) != 1:
                raise ValueError('В книге несколько листов. Укажите --sheet с названием листа.')
            tabs = [s for s in book.worksheets if not sheet or s.title == sheet]
            if len(tabs) != 1:
                raise ValueError('Проверьте название листа.')
            ws = tabs[0]
            if (ws.max_column or 0) > 128 or (ws.max_row or 0) > 50000:
                raise ValueError('Оставьте до 128 столбцов и 50 000 строк с учётом пустых.')
            ws.reset_dimensions()
            width = None
            for i, cells in enumerate(ws.iter_rows(), 1):
                if len(cells) > 128 or i > 50000:
                    raise ValueError('Сократите размер листа.')
                values = []
                for c in cells:
                    if c.data_type in ('f', 'e'):
                        raise ValueError(f'Ячейка {c.coordinate}. Сохраните проверенные значения без формул и ошибок.')
                    v = c.value
                    if isinstance(v, datetime):
                        v = v.date()
                    if isinstance(v, date):
                        v = v.isoformat()
                    if type(v) in (float, int) and '%' in c.number_format:
                        # Only a true percentage cell stores 10% as 0.1. Reject ambiguous formats.
                        if not re.fullmatch(r'0(?:[.,]0+)?%', c.number_format):
                            raise ValueError(f'Ячейка {c.coordinate}. Укажите процент обычным числом, например 10.')
                        v = format((Decimal(str(v)) * 100).normalize(), 'f') + '%'
                    if isinstance(v, float):
                        v = format(Decimal(str(v)), 'f')
                    values.append(str(v).strip() if v is not None else '')
                if not any(values):
                    continue
                if width is None:
                    width = len(values)
                    while width and not values[width - 1]:
                        width -= 1
                if any(values[width:]):
                    raise ValueError(f'Строка {i}. Есть значения за пределами заголовка.')
                yield i, (values + [''] * width)[:width]
        finally:
            book.close()
    except ValueError:
        raise
    except (OSError, zipfile.BadZipFile, KeyError, TypeError, IndexError, RuntimeError, SyntaxError) as e:
        raise ValueError('Не удалось прочитать XLSX. Проверьте книгу или сохраните плоский лист в CSV.') from e


MB = 1024 * 1024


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


def lines(path, sheet=None):
    if path.suffix.lower() == '.xlsx':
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
        if i > 50000:
            raise ValueError("Сократите файл до 50 000 строк с учётом пустых.")
        if not line.strip():
            continue
        if not sep:
            sep = '\t' if '\t' in line else ';' if ';' in line else ','
        try:
            row = next(csv.reader([line], delimiter=sep, strict=True, skipinitialspace=True))
        except csv.Error as e:
            raise ValueError(f'Строка {i}. Проверьте кавычки и переносы внутри полей.') from e
        yield i, [s.strip() for s in row]
