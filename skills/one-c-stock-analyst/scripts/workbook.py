"""Write a local, static inventory snapshot. No formulas, macros or external links."""
from datetime import date
from decimal import Decimal
from io import BytesIO
from pathlib import Path
from textwrap import wrap

NAVY, BLUE, CORAL = '#102439', '#215B91', '#FF8660'
INK, MUTED, PAPER = '#142E43', '#46627D', '#EFF4F9'
MONEY = '#,##0.00'
PALETTE = {
    'Без продаж': ('#FFE8DF', '#923716', '#FF8660'),
    'Избыток': ('#FFF0D3', '#794805', '#E5A43D'),
    'Ниже цели': ('#DDF2FE', '#16577C', '#3992BD'),
    'В норме': ('#DAF3ED', '#14655C', '#239D8E'),
    'Проверить': ('#EDE8FF', '#55398F', '#8876CE'),
    'В резерве': ('#DDEDFD', '#214C7D', '#3774A8'),
    'Нет остатка': ('#F1F3F6', '#555F6C', '#ACB7C3'),
    'Особый запас': ('#E2EBF4', '#294A69', '#627992'),
}


def export_xlsx(path, report):
    """Assemble before opening a new file, including when the destination races us."""
    path = Path(path)
    if path.suffix.lower() != '.xlsx':
        raise ValueError('Для отчёта укажите расширение .xlsx.')
    if path.exists():
        raise ValueError('Отчёт уже существует. Выберите новое имя.')
    try:
        import xlsxwriter
    except ImportError as exc:
        raise ValueError('Для записи XLSX нужен XlsxWriter. Можно выполнить анализ без --xlsx.') from exc
    with BytesIO() as output:
        options = {'in_memory': True, 'strings_to_urls': False, 'strings_to_formulas': False}
        with xlsxwriter.Workbook(output, options) as book:
            _render(book, report)
        with path.open('xb') as stream:
            stream.write(output.getbuffer())


def _number(value):
    if value is None:
        return None
    number = Decimal(value)
    if not number.is_finite() or len(number.normalize().as_tuple().digits) > 15:
        raise ValueError('Значение превышает точность Excel. Выполните анализ без --xlsx.')
    return float(number)


def _height(value, width):
    return 15 * max(1, len(wrap(str(value), int(width * .82) - 3))) + 7


def _render(book, report):
    total = report['totals']
    day = date.fromisoformat(report['as_of']).strftime('%d.%m.%Y')
    book.set_properties({'title': f'Запасы на {day}', 'author': 'Drandidis-AI'})

    def style(**kw):
        return book.add_format(dict({'font_name': 'Calibri', 'font_size': 11,
                                     'font_color': INK, 'valign': 'vcenter'}, **kw))

    banner = style(bg_color=NAVY, font_color='white', font_size=18, bold=True, indent=1)
    info = style(bg_color=PAPER, font_color=MUTED, text_wrap=True, indent=1)
    section = style(bg_color=BLUE, font_color='white', bold=True, indent=1)
    head = style(bg_color=NAVY, font_color='white', font_size=10, bold=True,
                 align='center', text_wrap=True)
    badges = {key: style(bg_color=bg, font_color=fg, align='center', bold=True)
              for key, (bg, fg, _) in PALETTE.items()}
    formats = {}
    for band, bg in enumerate(('white', PAPER)):
        for kind, mask in (('money', MONEY), ('count', '#,##0'), ('days', '#,##0.0'),
                           ('cost', '#,##0.00##'),
                           ('date', 'dd.mm.yyyy'), ('share', '0.0%'), ('qty', '#,##0.000'),
                           ('text', None), ('code', None)):
            options = dict(num_format=mask, align='right', shrink=True) if mask else dict(
                align='left', text_wrap=True)
            formats[band, kind] = style(bg_color=bg, indent=1, **options)

    def sheet(name, color, title, width):
        ws = book.add_worksheet(name)
        ws.set_tab_color(color)
        ws.hide_gridlines(2)
        ws.set_zoom(85)
        ws.set_landscape()
        ws.set_paper(9)
        ws.fit_to_pages(1, 1 if name == 'Обзор' else 0)
        ws.set_margins(.25, .25, .4, .45)
        ws.set_footer('&LDrandidis-AI   /   Запасы&R&P / &N')
        ws.set_default_row(24)
        ws.set_row(0, 40)
        ws.merge_range(0, 0, 0, width - 1, title + '     /     ' + day, banner)
        return ws

    def grid(name, color, title, hint, columns, records, freeze):
        end = len(columns) - 1
        ws = sheet(name, color, title, len(columns))
        ws.merge_range(1, 0, 1, end, hint, info)
        ws.set_row(1, 32)
        ws.set_row(2, 43)
        ws.freeze_panes(3, freeze)
        ws.repeat_rows(0, 2)
        for col, (_, label, width, _) in enumerate(columns):
            ws.set_column(col, col, width)
            ws.write_string(2, col, label, head)
        for i, row in enumerate(records, 3):
            height = 24
            for col, (key, _, width, kind) in enumerate(columns):
                value = row[key]
                fmt = formats[i % 2, kind]
                if value is None:
                    ws.write_blank(i, col, None, fmt)
                elif kind in ('text', 'code'):
                    text = str(value)
                    if key == 'status':
                        fmt = badges.get(text, fmt)
                    elif len(text) > width * .82 - 3:
                        height = max(height, _height(text, width))
                    if ws.write_string(i, col, text, fmt) < 0:
                        raise ValueError('Текст превышает допустимую длину ячейки Excel.')
                elif kind == 'date':
                    ws.write_datetime(i, col, date.fromisoformat(value), fmt)
                else:
                    if kind == 'qty' and Decimal(value) % 1 == 0:
                        fmt = formats[i % 2, 'count']
                    ws.write_number(i, col, _number(value), fmt)
            if height > 24:
                ws.set_row(i, min(400, height))
        if records:
            ws.autofilter(2, 0, 2 + len(records), end)
        return ws

    overview = sheet('Обзор', CORAL, 'Складские запасы', 12)
    overview.set_column('A:L', 13)
    overview.set_row(1, 28)
    overview.merge_range('A2:L2',
        f"Продажи за {report['window_days']} дн.     •     Цель запаса на {report['target_days']} дн."
        f"     •     Порог без продаж от {report['idle_days']} дн."
        f"     •     Складов — {len(report['warehouses'])}     •     Позиций — {total['positions']}", info)
    overview.set_row(2, 9)
    overview.set_row(4, 35)
    overview.set_row(5, 9)
    for col, label, key, bg, fg in [
        (0, 'Стоимость запасов, ₽', 'value', NAVY, 'white'),
        (3, 'Без продаж, ₽', 'review_value', '#FFE8DF', NAVY),
        (6, 'Сверх нормы, ₽', 'excess_value', '#FFF0D3', NAVY),
        (9, 'Всего к разбору, ₽', 'attention_value', CORAL, NAVY),
    ]:
        opts = dict(bg_color=bg, font_color=fg, bold=True, align='center')
        overview.merge_range(3, col, 3, col + 2, label, style(**opts))
        overview.merge_range(4, col, 4, col + 2, _number(total[key]),
                             style(font_size=18, num_format=MONEY, shrink=True, **opts))

    overview.merge_range('A7:F7', 'Полная стоимость запасов по статусам', section)
    overview.merge_range('A8:B8', 'Статус', head)
    overview.write('C8', 'Позиций', head)
    overview.merge_range('D8:E8', 'Стоимость, ₽', head)
    overview.write('F8', 'Доля', head)
    amount = Decimal(total['value'])
    statuses = sorted(report['statuses'], key=lambda s: Decimal(s['value']), reverse=True)
    for i, record in enumerate(statuses + [dict(total, status='Итого')], 8):
        status = record['status']
        amount_i = Decimal(record['value'])
        overview.merge_range(i, 0, i, 1, status, badges.get(status, head))
        overview.write_number(i, 2, _number(record['positions']), formats[i % 2, 'count'])
        overview.merge_range(i, 3, i, 4, _number(amount_i), formats[i % 2, 'money'])
        share = float(amount_i / amount) if amount else None
        overview.write(i, 5, share, formats[i % 2, 'share'])

    # Chart reads only the unfiltered, fixed overview. Sorting other sheets has no effect.
    if statuses:
        chart = book.add_chart({'type': 'bar'})
        end = 7 + len(statuses)
        chart.add_series({
            'name': 'Стоимость, ₽', 'categories': ['Обзор', 8, 0, end, 0],
            'values': ['Обзор', 8, 3, end, 3], 'border': {'none': True},
            'points': [{'fill': {'color': PALETTE[s['status']][2]}} for s in statuses],
            'gap': 68,
        })
        chart.set_title({'name': 'Как распределены запасы, ₽',
                         'name_font': {'size': 12, 'color': NAVY}})
        chart.set_legend({'none': True})
        chart.set_chartarea({'border': {'none': True}})
        chart.set_y_axis({'reverse': True, 'label_position': 'low', 'num_font': {'size': 10}})
        chart.set_x_axis({'num_format': '#,##0', 'num_font': {'size': 9}, 'min': 0,
                          'major_gridlines': {'visible': True, 'line': {'color': '#DFE8F0'}}})
        chart.set_size({'width': 552, 'height': 300})
        overview.insert_chart('G7', chart)

    overview.set_row(16, 10 if len(statuses) < 8 else 24)
    overview.merge_range('A18:L18', 'С чего начать   /   До пяти позиций с наибольшей суммой к разбору', section)
    for start, stop, label in [(0, 1, 'Склад'), (2, 3, 'Артикул'), (4, 7, 'Товар'),
                               (8, 9, 'Статус'), (10, 11, 'К разбору, ₽')]:
        overview.merge_range(18, start, 18, stop, label, head)

    def at_stake(row):
        return Decimal(row['review_value']) + Decimal(row['excess_value'])

    ranked = sorted((row for row in report['rows'] if at_stake(row) > 0), key=at_stake, reverse=True)
    if not ranked:
        overview.merge_range('A20:L20', 'По заданным условиям нет позиций с ненулевой суммой к разбору.', info)
    for i, row in enumerate(ranked[:5], 19):
        for left, right, key in [(0, 1, 'warehouse'), (2, 3, 'sku'), (4, 7, 'item')]:
            # Put user-controlled strings through write_string even inside merged cells.
            fmt = formats[i % 2, 'text']
            overview.merge_range(i, left, i, right, '', fmt)
            overview.write_string(i, left, str(row[key]), fmt)
        overview.merge_range(i, 8, i, 9, row['status'], badges[row['status']])
        overview.merge_range(i, 10, i, 11, _number(at_stake(row)), formats[i % 2, 'money'])
        overview.set_row(i, min(75, max(32, _height(row['warehouse'], 26),
                                          _height(row['sku'], 26), _height(row['item'], 52))))
    foot = 20 + min(5, max(1, len(ranked)))
    overview.set_row(foot - 1, 9)
    reserved = f"{Decimal(total['reserved_value']):,.2f}".replace(',', ' ').replace('.', ',')
    notes = [
        'К разбору относятся свободные запасы без продаж и излишек продающихся товаров. Оценка основана на учётной стоимости.',
        f"В резерве — {reserved} ₽. Позиций со статусом «Проверить» — {total['unknown_count']}. "
        'Перед решением проверьте сезонность, заказы и сроки поставки.',
        'Детали расчёта и исходные строки — на листе «Остатки». Итоги отражают срез на дату отчёта. Фильтры не меняют сводку.',
    ]
    if report.get('transfers'):
        notes.append('На листе «Перемещения» приведены варианты перераспределения. Их стоимость уже включена в запасы.')
    for i, message in enumerate(notes, foot):
        overview.set_row(i, 27)
        overview.merge_range(i, 0, i, 11, message, info)
    overview.freeze_panes(2, 0)
    overview.print_area(0, 0, foot + len(notes) - 1, 11)

    sku = ('sku', 'Артикул', 18, 'code')
    name = ('item', 'Номенклатура', 32, 'text')
    warehouse = ('warehouse', 'Склад', 21, 'text')
    unit = ('unit', 'Ед.', 9, 'text')
    review = ('review_value', 'Без продаж, ₽', 20, 'money')
    surplus = ('excess_value', 'Сверх нормы, ₽', 20, 'money')
    value = ('value', 'Стоимость, ₽', 21, 'money')
    details = grid('Остатки', BLUE, 'Остатки по складам и артикулам',
        'Пустая ячейка означает, что показателя нет. Стоимость дана по всем единицам, суммы к разбору исключают резерв.',
        [warehouse, sku, name, ('status', 'Статус', 20, 'text'), review, surplus,
         ('action', 'Действие', 38, 'text'), ('reason', 'Основание', 42, 'text'),
         ('line', 'Строка файла', 12, 'count'), unit, ('qty', 'Остаток', 15, 'qty'),
         ('reserved', 'Резерв', 15, 'qty'), ('free', 'Свободно', 15, 'qty'),
         ('unit_cost', 'Цена учёта, ₽', 21, 'cost'), value,
         ('sold', 'Продано', 15, 'qty'), ('last_sale', 'Последняя продажа', 17, 'date'),
         ('days_idle', 'Дней без продаж', 14, 'count'), ('history_days', 'История, дн.', 14, 'count'),
         ('coverage_days', 'Запас, дн.', 15, 'days'), ('target_qty', 'Целевой запас', 16, 'qty'),
         ('excess_qty', 'Избыток', 15, 'qty'), ('need_qty', 'До цели', 15, 'qty'),
         ('transfer_qty', 'К передаче', 15, 'qty')], report['rows'], 3)
    details.set_paper(8)
    details.fit_to_pages(2, 0)
    details.repeat_columns(0, 2)

    by_site = sorted(report['warehouses'], key=lambda r: Decimal(r['attention_value']), reverse=True)
    grid('Склады', NAVY, 'Сравнение складов',
         'Доля к разбору рассчитана от полной стоимости запасов своего склада. При нулевой стоимости доля не задана.',
         [warehouse, ('positions', 'Позиций', 13, 'count'), value,
          ('reserved_value', 'В резерве, ₽', 20, 'money'), review, surplus,
          ('attention_value', 'К разбору, ₽', 21, 'money'), ('share', 'Доля к разбору', 15, 'share'),
          ('unknown_count', 'Проверить, поз.', 16, 'count')],
         [dict(r, share=round(Decimal(r['attention_value']) / Decimal(r['value']), 12)
               if Decimal(r['value']) else None) for r in by_site], 1)
    if report.get('transfers'):
        grid('Перемещения', '#239D8E', 'Варианты перемещения',
             'Сценарий для проверки. Сверьте спрос, стоимость и сроки перевозки. Товары не перемещаются автоматически.',
             [sku, name, unit, ('source', 'Откуда', 25, 'text'), ('destination', 'Куда', 25, 'text'),
              ('qty', 'Количество', 17, 'qty'), ('source_line', 'Строка отправителя', 19, 'count'),
              ('destination_line', 'Строка получателя', 19, 'count')], report['transfers'], 2)
