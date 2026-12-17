"""Static sales comparison workbook. The CLI and all six sheets share one report."""
from datetime import date
from decimal import Decimal
from math import isfinite
from textwrap import wrap

NAVY, BLUE, TEAL, ORANGE = '#102439', '#245F96', '#137566', '#B34218'
INK, MUTED, PAPER = '#142E43', '#415D75', '#EFF4F9'
PATTERN = {
    'amount': '#,##0.00;-#,##0.00;0.00',
    'effect': '+#,##0.00;-#,##0.00;0.00',
    'rate': '+0.00%;-0.00%;0.00%',
    'price': '#,##0.0000',
    'qty': '#,##0.0##',
    'line': '0',
}
SHORT = {
    'volume': 'Объём',
    'price': 'Цена',
    'discount': 'Скидки',
    'lost_customer': 'Клиенты только в базе',
    'new_customer': 'Клиенты только в отчёте',
    'lost_pair': 'Перестали покупать товар',
    'new_pair': 'Начали покупать товар',
    'refund': 'Возвраты',
}


def _number(value, kind):
    n = Decimal(value)
    if not n.is_finite() or not isfinite(float(n)):
        raise ValueError('Число вне диапазона Excel.')
    if kind != 'rate' and len(n.as_tuple().digits) - _trailing_zeros(n) > 15:
        raise ValueError('Число превышает точность Excel. Выполните расчёт без --xlsx.')
    return float(n)


def _trailing_zeros(n):
    digits = n.as_tuple().digits
    for i, digit in enumerate(reversed(digits)):
        if digit:
            return i
    return len(digits)


def write_workbook(target, report):
    """Write to an open binary stream without links, executable cells or temporary files."""
    try:
        import xlsxwriter
    except ImportError as exc:
        raise ValueError('Для отчёта Excel нужен XlsxWriter. Можно выполнить расчёт без --xlsx.') from exc
    options = {'in_memory': True, 'strings_to_urls': False, 'strings_to_formulas': False}
    with xlsxwriter.Workbook(target, options) as book:
        _render(book, report)


def _render(book, report):
    def period(prefix):
        return ' – '.join(date.fromisoformat(report[prefix + key]).strftime('%d.%m.%Y')
                          for key in ('start', 'end'))

    dates = 'База   ' + period('base_') + '       /       Отчёт   ' + period('')
    total = report['totals']
    factors = report['factors']
    book.set_properties({'title': 'Динамика продаж   /   ' + dates, 'author': 'Drandidis-AI'})

    def style(**kwargs):
        return book.add_format({'font_name': 'Calibri', 'font_size': 11, 'font_color': INK,
                                'valign': 'vcenter', **kwargs})

    banner = style(bg_color=NAVY, font_color='white', bold=True, font_size=16, indent=1, shrink=True)
    section = style(bg_color=BLUE, font_color='white', bold=True, shrink=True, indent=1)
    note = style(bg_color=PAPER, font_color=MUTED, text_wrap=True, indent=1)
    head = style(bg_color=NAVY, font_color='white', font_size=10, text_wrap=True, align='center', bold=True)
    alert = style(bg_color='#FFE9DE', font_color=ORANGE, align='center', bold=True)
    fmt = {}
    for i, color in enumerate(('white', PAPER)):
        fmt[i, 'text'] = style(bg_color=color, align='left', indent=1, text_wrap=True)
        fmt[i, 'date'] = style(bg_color=color, align='center', num_format='dd.mm.yyyy')
        for kind, pattern in PATTERN.items():
            fmt[i, kind] = style(bg_color=color, align='right', shrink=True, indent=1, num_format=pattern)
    for sign, color, tint in ((-1, ORANGE, '#FFE9DE'), (1, TEAL, '#E0F4EF')):
        for kind in ('effect', 'rate'):
            fmt[sign, kind, 'accent'] = style(bg_color=tint, font_color=color, bold=True,
                                              align='right', indent=1, shrink=True, num_format=PATTERN[kind])

    def put(ws, row, col, value, form, kind='text', span=1):
        if span > 1:
            ws.merge_range(row, col, row, col + span - 1, '', form)
        if value is None or value == '':
            ws.write_string(row, col, '—', form)
        elif kind == 'date':
            ws.write_datetime(row, col, date.fromisoformat(value), form)
        elif kind in PATTERN:
            ws.write_number(row, col, _number(value, kind), form)
        elif ws.write_string(row, col, str(value), form) < 0:
            raise ValueError('Слишком длинное значение в ячейке Excel.')

    def cell(ws, i, j, value, kind, span=1):
        form = fmt[i % 2, kind]
        if isinstance(value, bool):
            if value:
                form = alert
            value = 'Да' if value else 'Нет'
        elif value and kind in ('effect', 'rate'):
            form = fmt[1 if value > 0 else -1, kind, 'accent']
        put(ws, i, j, value, form, kind, span)

    def sheet(name, title, width, color):
        ws = book.add_worksheet(name)
        ws.hide_gridlines(2)
        ws.set_zoom(85)
        ws.set_tab_color(color)
        ws.set_landscape()
        ws.set_paper(8 if width > 16 else 9)
        ws.fit_to_pages(1, 1 if name == 'Обзор' else 0)
        ws.set_margins(.25, .25, .4, .45)
        ws.set_footer('&LDrandidis-AI   /   Динамика продаж&R&P / &N')
        ws.set_default_row(23)
        ws.set_row(0, 38)
        put(ws, 0, 0, title, banner, span=width)
        return ws

    def grid(name, columns, records, hint, color=BLUE, freeze=2):
        ws = sheet(name, name + '       /       ' + dates, len(columns), color)
        put(ws, 1, 0, hint, note, span=len(columns))
        ws.set_row(1, 37)
        ws.set_row(2, 44)
        ws.freeze_panes(3, freeze)
        ws.repeat_rows(0, 2)
        for j, (_, heading, width, _) in enumerate(columns):
            ws.set_column(j, j, width)
            ws.write_string(2, j, heading, head)
        if not records:
            put(ws, 3, 0, 'Замечаний нет.', note, span=len(columns))
            return
        ws.autofilter(2, 0, len(records) + 2, len(columns) - 1)
        for i, rec in enumerate(records, 3):
            height = 25
            for j, (key, _, width, kind) in enumerate(columns):
                val = rec[key]
                if val and kind == 'text':
                    height = max(height, 15 * len(wrap(str(val), int(width * .8) - 3)) + 8)
                cell(ws, i, j, val, kind)
            ws.set_row(i, min(height, 400))

    main = sheet('Обзор', 'Динамика выручки     /     ' + report['company'], 16, NAVY)
    main.set_column(0, 15, 10)
    main.freeze_panes(2, 0)
    put(main, 1, 0, dates + '       /       Рубли без НДС', note, span=16)
    for i in (2, 5, 16, 20):
        main.set_row(i, 8)
    for i in (4, 19):
        main.set_row(i, 32)
    accent = ORANGE if total['delta'] < 0 else TEAL
    cards = [
        ('Выручка в базе, ₽', 'base', 'amount', NAVY),
        ('Выручка за отчёт, ₽', 'current', 'amount', BLUE),
        ('Изменение, ₽', 'delta', 'effect', accent),
        ('Изменение, %', 'rate', 'rate', accent),
        ('Продажи в базе, ₽', 'base_sales', 'amount', NAVY),
        ('Продажи за отчёт, ₽', 'sales', 'amount', BLUE),
        ('Возвраты в базе, ₽', 'base_returns', 'amount', NAVY),
        ('Возвраты за отчёт, ₽', 'returns', 'amount', BLUE),
    ]
    for i, (title, key, kind, color) in enumerate(cards):
        row, col = 3 if i < 4 else 18, 4 * (i % 4)
        caption = style(bg_color=color, font_color='white', bold=True, align='center')
        figure = style(bg_color=PAPER, font_color=color, bold=True, font_size=15,
                       num_format=PATTERN[kind], align='center', shrink=True)
        put(main, row, col, title, caption, span=4)
        put(main, row + 1, col, total[key], figure, kind, span=4)

    put(main, 6, 0, '01     /     Что изменило выручку', section, span=5)
    put(main, 6, 5, 'Вклад, ₽', section, span=3)
    put(main, 6, 8, '02     /     Снижение и рост, ₽', section, span=8)
    chart_data = []
    for i, factor in enumerate(factors, 7):
        main.set_row(i, 31)
        cell(main, i, 0, factor['label'], 'text', 5)
        cell(main, i, 5, factor['value'], 'effect', 3)
        if factor['value'] is not None:
            chart_data.append((SHORT[factor['key']], factor['value']))
    put(main, 15, 0, 'Итого по всем факторам', section, span=5)
    cell(main, 15, 5, total['delta'], 'effect', 3)
    if any(n for _, n in chart_data):
        for i, (label, n) in enumerate(chart_data, 7):
            put(main, i, 16, label, fmt[0, 'text'])
            put(main, i, 17, n, fmt[0, 'amount'], 'amount')
        main.set_column(16, 17, 22, None, {'hidden': True})
        chart = book.add_chart({'type': 'bar'})
        points = [{'fill': {'color': TEAL if n >= 0 else '#F17D47'}} for _, n in chart_data]
        last = 6 + len(chart_data)
        chart.add_series({'name': 'Изменение выручки, ₽', 'categories': ['Обзор', 7, 16, last, 16],
                          'values': ['Обзор', 7, 17, last, 17], 'points': points,
                          'border': {'none': True}, 'gap': 64})
        chart.set_y_axis({'reverse': True, 'label_position': 'low', 'num_font': {'size': 10},
                          'major_tick_mark': 'none', 'line': {'color': '#B5CADA'}})
        chart.set_x_axis({'num_format': '#,##0.##', 'num_font': {'size': 9}, 'label_position': 'low',
                          'major_gridlines': {'visible': True, 'line': {'color': '#E2EAF2'}}})
        chart.set_chartarea({'border': {'none': True}})
        chart.set_legend({'none': True})
        chart.show_hidden_data()
        chart.set_size({'width': 585, 'height': 350})
        main.insert_chart('I8', chart, {'x_offset': 7, 'y_offset': 4})
    else:
        put(main, 10, 8, 'Все рассчитанные вклады равны нулю.', note, span=8)

    put(main, 17, 0, '03     /     Выручка равна продажам после скидок за вычетом возвратов', section, span=16)
    put(main, 21, 0, '04     /     Как проверить результат', section, span=16)
    discount_note = ('Для повторных покупок цена показана до скидок. Изменение скидок выделено отдельно.'
                     if report['discounts'] else
                     'Отдельных сумм скидок нет. Изменения скидок входят в фактическую цену продажи.')
    notes = [
        'Изменение в процентах рассчитано только при положительной выручке в базе. Прочерк означает отсутствие данных или неприменимость расчёта.',
        discount_note + ' Рост возвратов уменьшает выручку.',
        'Клиенты и товары показывают одни и те же продажи с разных сторон. Их итоги нельзя складывать. Детализация доступна на листе «Клиент и товар».',
        'Покупка в одном периоде ещё не доказывает уход или привлечение клиента. Сверьте строки на листах «Операции» и «Проверка».',
    ]
    for i, line in enumerate(notes, 22):
        main.set_row(i, 29)
        put(main, i, 0, line, note, span=16)
    main.print_area(0, 0, 25, 15)

    client = [('customer', 'Клиент', 31, 'text')]
    product = [('sku', 'Артикул', 18, 'text'), ('name', 'Товар', 30, 'text')]
    result = [('base', 'Выручка в базе, ₽', 18, 'amount'), ('current', 'Выручка за отчёт, ₽', 18, 'amount'),
              ('delta', 'Изменение, ₽', 18, 'effect'), ('rate', 'Изменение, %', 15, 'rate')]
    effects = [(f['key'], SHORT[f['key']] + ', ₽', 20, 'effect') for f in factors]
    facts = [('base_sales', 'Продажи в базе, ₽', 18, 'amount'), ('sales', 'Продажи за отчёт, ₽', 18, 'amount'),
             ('base_returns', 'Возвраты в базе, ₽', 18, 'amount'), ('returns', 'Возвраты за отчёт, ₽', 18, 'amount')]
    unit = [('unit', 'Ед.', 10, 'text')]
    qty = unit + [('base_qty', 'Продано в базе', 16, 'qty'), ('qty', 'Продано за отчёт', 16, 'qty')]
    prices = [('base_price', 'Цена в базе, ₽', 18, 'price'), ('unit_price', 'Цена за отчёт, ₽', 18, 'price')]
    grid('Клиенты', client + result + effects + facts, report['customers'],
         'Отсортируйте изменение по возрастанию. Разберите падение по позициям на листе «Клиент и товар». ' + discount_note, freeze=1)
    grid('Товары', product + result + qty + effects + facts, report['products'],
         'Объём и цена рассчитаны для каждой пары клиента и товара. Количество относится к продажам до вычета возвратов. ' + discount_note, TEAL)
    grid('Клиент и товар', client + product + result + [('status', 'Сравнение', 28, 'text')] + qty + prices + effects + facts,
         report['pairs'], 'Средние цены показаны с четырьмя знаками после запятой. ' + discount_note, TEAL)
    grid('Операции', [('period', 'Период', 14, 'text'), ('date', 'Дата', 15, 'date'),
                     ('doc', 'Документ', 20, 'text'), ('id', 'Код строки', 20, 'text')] + client + product +
         [('operation', 'Операция', 16, 'text')] + unit +
         [('quantity', 'Количество', 16, 'qty'), ('revenue', 'Сумма, ₽', 18, 'amount'),
          ('discount', 'Скидка, ₽', 17, 'amount'), ('net', 'Выручка, ₽', 18, 'amount'),
          ('stockout', 'Дефицит', 14, 'text'), ('line', 'Строка файла', 14, 'line')],
         report['rows'], 'Скидка уже учтена в сумме продажи. Для возврата указана положительная сумма и отрицательная выручка.', NAVY)
    grid('Проверка', client + product[:1] + [('issue', 'Что проверить', 50, 'text'), ('action', 'Следующий шаг', 56, 'text')],
         report['checks'], 'Сверьте замечания с первичными документами. У одной позиции может быть несколько замечаний.', ORANGE)
