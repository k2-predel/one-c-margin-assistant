"""Static, filterable plan vs actual workbook from the calculated report."""
from datetime import date
from decimal import Decimal
from math import isfinite
from textwrap import wrap


NAVY, BLUE, TEAL, RUST = '#102439', '#235F97', '#116F61', '#AF411E'
INK, MUTED, PAPER = '#142E43', '#415D75', '#EFF4F9'
DIMS = {'department': 'Подразделение', 'manager': 'Менеджер',
        'product': 'Товар', 'customer': 'Клиент'}
PATTERNS = {
    'money': '#,##0.00;-#,##0.00;0.00',
    'delta': '+#,##0.00;-#,##0.00;0.00',
    'ratio': '0.00%;-0.00%;0.00%',
    'points': '+0.00" п.п.";-0.00" п.п.";0.00" п.п."',
    'count': '#,##0',
}


def _number(value, kind):
    n = Decimal(value)
    if not n.is_finite() or not isfinite(float(n)):
        raise ValueError('Число вне диапазона Excel.')
    if kind == 'points':
        return float(n * 100)
    if kind != 'ratio' and len(''.join(map(str, n.as_tuple().digits)).rstrip('0')) > 15:
        raise ValueError('Число превышает точность Excel. Выполните расчёт без --xlsx.')
    return float(n)


def write_workbook(stream, report):
    """Write literal text, true numeric cells and one chart without external resources."""
    try:
        import xlsxwriter
    except ImportError as exc:
        raise ValueError('Для отчёта Excel нужен XlsxWriter. Можно выполнить расчёт без --xlsx.') from exc
    options = {'in_memory': True, 'strings_to_urls': False, 'strings_to_formulas': False}
    with xlsxwriter.Workbook(stream, options) as book:
        _render(book, report)


def _render(book, report):
    as_of = date.fromisoformat(report['as_of']).strftime('%d.%m.%Y')
    start = date.fromisoformat(report['start'] + '-01').strftime('%d.%m.%Y')
    unit = '₽' if report['currency'] == 'RUB' else report['currency']
    dates = f'{start} — {as_of}'
    period = f'{dates}       /       {unit}'
    if report['partial']:
        period += '       /       Последний месяц ещё не завершён. План полный.'
    total = report['totals']
    dims = report['dimensions']
    book.set_properties({'title': 'План и факт продаж   /   ' + as_of, 'author': 'Drandidis-AI'})

    def style(**kw):
        return book.add_format({'font_name': 'Calibri', 'font_size': 11,
                                'font_color': INK, 'valign': 'vcenter', **kw})

    title = style(bg_color=NAVY, font_color='white', font_size=16, bold=True, shrink=True, indent=1)
    note = style(bg_color=PAPER, font_color=MUTED, text_wrap=True, indent=1)
    section = style(bg_color=BLUE, font_color='white', bold=True, indent=1, shrink=True)
    head = style(bg_color=NAVY, font_color='white', font_size=10, align='center', bold=True, text_wrap=True)
    fmt = {}
    for i, bg in enumerate(('white', PAPER)):
        fmt[i, 'text'] = style(bg_color=bg, align='left', text_wrap=True, indent=1)
        fmt[i, 'date'] = style(bg_color=bg, num_format='dd.mm.yyyy', align='center')
        for key, pattern in PATTERNS.items():
            fmt[i, key] = style(bg_color=bg, num_format=pattern, align='right', shrink=True, indent=1)
    for direction, fg, bg in ((1, TEAL, '#E0F4EF'), (-1, RUST, '#FFE9DE')):
        for key in ('delta', 'points'):
            fmt[direction, key, 'signal'] = style(bg_color=bg, font_color=fg, bold=True,
                                                  num_format=PATTERNS[key], align='right', shrink=True, indent=1)

    def put(ws, i, j, value, form, kind='text', span=1):
        if span > 1:
            ws.merge_range(i, j, i, j + span - 1, '', form)
        if value is None or value == '':
            ws.write_string(i, j, '—', form)
        elif kind == 'date':
            ws.write_datetime(i, j, date.fromisoformat(value), form)
        elif kind in PATTERNS:
            ws.write_number(i, j, _number(value, kind), form)
        elif ws.write_string(i, j, str(value), form) < 0:
            raise ValueError('Слишком длинное значение для ячейки Excel. Сократите период отчёта.')

    def cell(ws, i, j, value, kind, span=1):
        form = fmt[i % 2, kind]
        if value and kind in ('delta', 'points'):
            form = fmt[1 if value > 0 else -1, kind, 'signal']
        put(ws, i, j, value, form, kind, span)

    def sheet(name, caption, width, color):
        ws = book.add_worksheet(name)
        ws.hide_gridlines(2)
        ws.set_zoom(85)
        ws.set_tab_color(color)
        ws.set_landscape()
        ws.set_paper(8 if width > 16 else 9)
        ws.fit_to_pages(1, 1 if name == 'Обзор' else 0)
        ws.set_margins(.25, .25, .4, .45)
        ws.set_footer('&LDrandidis-AI   /   План и факт продаж&R&P / &N')
        ws.set_default_row(23)
        ws.set_row(0, 38)
        put(ws, 0, 0, caption, title, span=width)
        return ws

    def grid(name, columns, records, hint, color=BLUE, empty='Замечаний нет.'):
        caption = name + '       /       ' + (dates if name == 'Проверка' else period)
        ws = sheet(name, caption, len(columns), color)
        put(ws, 1, 0, hint, note, span=len(columns))
        ws.set_row(1, 37)
        ws.set_row(2, 49)
        ws.freeze_panes(3, 2 if name in ('Разрезы', 'Детали', 'Операции') else 1)
        ws.repeat_rows(0, 2)
        for j, (_, label, width, _) in enumerate(columns):
            ws.set_column(j, j, width)
            put(ws, 2, j, label, head)
        if not records:
            put(ws, 3, 0, empty, note, span=len(columns))
            return
        ws.autofilter(2, 0, len(records) + 2, len(columns) - 1)
        for i, rec in enumerate(records, 3):
            height = 25
            for j, (key, _, width, kind) in enumerate(columns):
                value = rec[key]
                if key == 'dimension':
                    value = DIMS[value]
                if isinstance(value, str) and kind == 'text':
                    height = max(height, 15 * len(wrap(value, int(width * .8) - 3)) + 8)
                cell(ws, i, j, value, kind)
            ws.set_row(i, min(height, 400))

    main = sheet('Обзор', 'План и факт продаж     /     ' + report['company'], 16, NAVY)
    main.set_column(0, 15, 10)
    main.freeze_panes(2, 0)
    put(main, 1, 0, period, note, span=16)
    for i in (2, 5, 8, 18):
        main.set_row(i, 8)
    for i in (4, 7):
        main.set_row(i, 32)
    for row, metric, label in ((3, 'revenue', 'Выручка'), (6, 'profit', 'Валовая прибыль')):
        signal = TEAL if total[metric + '_delta'] >= 0 else RUST
        cards = [('План', 'plan_' + metric, 'money', NAVY),
                 ('Факт', 'actual_' + metric, 'money', BLUE),
                 ('Отклонение', metric + '_delta', 'delta', signal),
                 ('Выполнение', metric + '_rate', 'ratio', signal if total[metric + '_rate'] is not None else MUTED)]
        for j, (caption, key, kind, color) in enumerate(cards):
            cap = style(bg_color=color, font_color='white', bold=True, align='center', shrink=True)
            val = style(bg_color=PAPER, font_color=color, font_size=15, bold=True, num_format=PATTERNS[kind],
                        align='center', shrink=True)
            put(main, row, j * 4, label + '   /   ' + caption, cap, span=4)
            put(main, row + 1, j * 4, total[key], val, kind, span=4)

    put(main, 9, 0, '01     /     Маржинальность продаж', section, span=8)
    put(main, 13, 0, f'02     /     Как изменилась валовая прибыль, {unit}', section, span=8)
    for i, label, key, kind in (
            (10, 'План', 'plan_margin', 'ratio'),
            (11, 'Факт', 'actual_margin', 'ratio'),
            (12, 'Изменение в процентных пунктах', 'margin_delta', 'points'),
            (14, 'Вклад изменения выручки', 'revenue_effect', 'delta'),
            (15, 'Вклад изменения маржинальности', 'margin_effect', 'delta'),
            (16, 'Итого к плану', 'profit_delta', 'delta')):
        main.set_row(i, 30)
        cell(main, i, 0, label, 'text', 5)
        cell(main, i, 5, total[key], kind, 3)
    main.set_row(17, 42)
    explanation = ('Изменение выручки умножено на плановую маржинальность. '
                   'Остальное отклонение связано с изменением маржинальности.'
                   if total['revenue_effect'] is not None else
                   'Для разделения вкладов выручки и маржинальности нужна положительная выручка и в плане, и в факте.')
    put(main, 17, 0, explanation, note, span=8)

    # One slice only. Including several dimensions in a chart would count the same sales twice.
    dimension = next((d for d in dims if sum(g['dimension'] == d for g in report['groups']) > 1),
                     dims[0] if dims else None)
    source = [(g['name'], g['profit_delta']) for g in report['groups'] if g['dimension'] == dimension]
    category = DIMS.get(dimension, 'Месяц')
    if not source:
        source = [(p['month'], p['profit_delta']) for p in report['periods']]
    sample = sorted(sorted(source, key=lambda x: -abs(x[1]))[:6], key=lambda x: x[1])
    put(main, 9, 8, f'03     /     {category}    ·    Отклонение валовой прибыли, {unit}', section, span=8)
    for i, (name, value) in enumerate(sample, 10):
        label = name if len(name) <= 23 else name[:22] + '…'
        cell(main, i, 16, label, 'text')
        cell(main, i, 17, value, 'money')
    main.set_column(16, 17, 22, None, {'hidden': True})
    if sample:
        chart = book.add_chart({'type': 'bar'})
        last = 9 + len(sample)
        colors = [{'fill': {'color': TEAL if n >= 0 else RUST}} for _, n in sample]
        chart.add_series({'name': 'Факт минус план', 'categories': ['Обзор', 10, 16, last, 16],
                          'values': ['Обзор', 10, 17, last, 17], 'points': colors, 'gap': 70,
                          'border': {'none': True}, 'data_labels': {'value': True, 'position': 'outside_end',
                          'num_format': '+#,##0;-#,##0;0', 'font': {'size': 10, 'color': INK}}})
        extent = max(abs(float(v)) for _, v in sample) or 1
        chart.set_x_axis({'visible': False, 'min': -1.7 * extent if sample[0][1] < 0 else 0,
                          'max': 1.7 * extent if sample[-1][1] >= 0 else 0,
                          'major_gridlines': {'visible': False}})
        chart.set_y_axis({'reverse': True, 'label_position': 'low', 'major_tick_mark': 'none',
                          'num_font': {'size': 10, 'color': INK}, 'line': {'color': '#B5CADA'}})
        chart.set_chartarea({'border': {'none': True}})
        chart.set_legend({'none': True})
        chart.show_hidden_data()
        chart.set_size({'width': 582, 'height': 256})
        main.insert_chart('I11', chart, {'x_offset': 7, 'y_offset': 5})
    put(main, 17, 8, 'До шести крупнейших отклонений по модулю, округлено до целых. '
        'Оранжевый цвет показывает отставание от плана, зелёный — превышение.', note, span=8)

    put(main, 19, 0, '04     /     Как сверить цифры', section, span=16)
    notes = [
        'Валовая прибыль равна выручке за вычетом себестоимости. Факт уже учитывает возвраты и продажи вне плана.',
        'Прочерк означает, что значения нет. Выполнение рассчитывается только при положительном плане, '
        'маржинальность — при положительной выручке.',
        '«Обзор» и «Разрезы» охватывают весь период. За отдельный месяц смотрите «Периоды» '
        'и фильтр по месяцу на листе «Детали». Документы есть в «Операциях».',
        f"Строк в расчёте — {len(report['rows'])}. За границами периода — {report['skipped']}. "
        f"Пояснений на листе «Проверка» — {len(report['checks'])}.",
    ]
    for i, text in enumerate(notes, 20):
        main.set_row(i, 28)
        put(main, i, 0, text, note, span=16)
    main.print_area(0, 0, 23, 15)

    def amount(key, label, kind='money'):
        return key, f'{label}, {unit}', 20, kind

    month = [('month', 'Месяц', 14, 'text')]
    axes = [(d, label, 26, 'text') for d, label in DIMS.items()]
    metrics = [
        amount('plan_revenue', 'План выручки'), amount('actual_revenue', 'Факт выручки'),
        amount('revenue_delta', 'Отклонение выручки', 'delta'), ('revenue_rate', 'План выручки выполнен', 15, 'ratio'),
        amount('plan_profit', 'План валовой прибыли'), amount('actual_profit', 'Факт валовой прибыли'),
        amount('profit_delta', 'Отклонение прибыли', 'delta'), ('profit_rate', 'План прибыли выполнен', 15, 'ratio'),
        ('plan_margin', 'Маржинальность по плану', 18, 'ratio'), ('actual_margin', 'Маржинальность по факту', 18, 'ratio'),
        ('margin_delta', 'Изменение маржинальности', 18, 'points'),
        amount('revenue_effect', 'Вклад выручки', 'delta'), amount('margin_effect', 'Вклад маржинальности', 'delta'),
        amount('plan_cost', 'План себестоимости'), amount('actual_cost', 'Факт себестоимости'),
        amount('cost_delta', 'Отклонение себестоимости'), amount('sales_revenue', 'Продажи до возвратов'),
        amount('returns_revenue', 'Вычет выручки по возвратам'), amount('returns_profit', 'Вычет прибыли по возвратам'),
        amount('unplanned_revenue', 'В т. ч. выручка вне плана'), amount('unplanned_profit', 'В т. ч. прибыль вне плана'),
        ('plan_count', 'Строк плана', 13, 'count'), ('sales_count', 'Строк продаж', 13, 'count'),
        ('return_count', 'Строк возвратов', 13, 'count')]
    grid('Периоды', month + metrics, report['periods'],
         'План каждого месяца показан целиком. Отклонение равно факту за вычетом плана. '
         'Отрицательный вычет при возврате убыточного товара увеличивает прибыль.', TEAL)
    grid('Разрезы', [('dimension', 'Разрез', 23, 'text'), ('name', 'Название', 30, 'text')] + metrics,
         report['groups'], 'Итоги за весь период. Выберите один разрез в фильтре. Суммы разных разрезов пересекаются. '
         'Вклад выручки и маржинальности рассчитан заново внутри каждой группы.',
         empty='План задан только на уровне компании. Смотрите лист «Периоды».')
    grid('Детали', month + [col for col in axes if col[0] in dims] + [('status', 'Статус', 27, 'text')]
         + metrics + [('plan_docs', 'Документы плана', 36, 'text'), ('actual_docs', 'Документы факта', 40, 'text')],
         report['items'], 'Одна строка объединяет план и факт за месяц на уровне детализации плана. '
         'Продажи вне плана входят в факт. Для поиска исходных строк используйте номера документов справа.')
    grid('Операции', [('row', 'Строка файла', 12, 'count'), ('date', 'Дата', 16, 'date'),
                      ('kind', 'Операция', 16, 'text'), ('doc', 'Документ', 23, 'text'),
                      ('line', 'Строка документа', 15, 'text')] + axes +
         [amount('revenue', 'Выручка'), amount('cost', 'Себестоимость'), amount('profit', 'Валовая прибыль')],
         report['rows'], 'Фильтруйте план отдельно. Для сверки факта выберите продажи и возвраты. '
         'Здесь возвраты уже записаны со знаком движения.', NAVY)
    grid('Проверка', [('id', '№', 10, 'count'), ('issue', 'Что проверить в исходных данных', 114, 'text')],
         [{'id': i, 'issue': issue} for i, issue in enumerate(report['checks'], 1)],
         'Сверьте строки с исходными документами, прежде чем делать выводы о выполнении плана.', RUST)
