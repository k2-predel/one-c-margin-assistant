"""Static ABC/XYZ workbook. All calculations come from the same report as the CLI."""
from decimal import Decimal
from math import isfinite
from textwrap import wrap

NAVY, BLUE, TEAL, GOLD = '#102439', '#245F96', '#137566', '#91501A'
INK, MUTED, PAPER = '#142E43', '#415D75', '#EFF4F9'
PATTERN = {
    'amount': '#,##0.00;[Red](#,##0.00);0.00',
    'ratio': '0.00%',
    'count': '#,##0',
    'quantity': '#,##0.0#####',
    'mean': '#,##0.0#####',
}


def _number(value, kind):
    n = Decimal(value)
    if not n.is_finite() or not isfinite(float(n)):
        raise ValueError('Число вне диапазона Excel.')
    if kind not in ('ratio', 'mean') and len(n.normalize().as_tuple().digits) > 15:
        raise ValueError('Число превышает точность Excel. Выполните расчёт без --xlsx.')
    return float(n)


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
    period = f"{report['start']}  —  {report['end']}"
    label = report['label']
    total = report['totals']
    book.set_properties({'title': 'ABC/XYZ   /   ' + period, 'author': 'Drandidis-AI'})

    def style(**options):
        return book.add_format({'font_name': 'Calibri', 'font_size': 11, 'font_color': INK,
                                'valign': 'vcenter', **options})

    banner = style(bg_color=NAVY, font_color='white', font_size=18, bold=True, indent=1, shrink=True)
    section = style(bg_color=BLUE, font_color='white', bold=True, indent=1, shrink=True)
    note = style(bg_color=PAPER, font_color=MUTED, text_wrap=True, indent=1)
    head = style(bg_color=NAVY, font_color='white', font_size=10, text_wrap=True, align='center', bold=True)
    warning = style(bg_color='#FFF0D3', font_color=GOLD, align='center', shrink=True, bold=True)
    fmt = {}
    for i, color in enumerate(('white', PAPER)):
        fmt[i, 'text'] = style(bg_color=color, align='left', indent=1, text_wrap=True)
        fmt[i, 'mark'] = style(bg_color=color, align='center', bold=True, font_color=BLUE)
        for kind, pattern in PATTERN.items():
            fmt[i, kind] = style(bg_color=color, align='right', shrink=True, indent=1, num_format=pattern)

    def put(ws, row, col, value, form, kind='text', span=1):
        # Force literal text even when the string begins with '=' or resembles an array formula.
        if span > 1:
            ws.merge_range(row, col, row, col + span - 1, '', form)
        if value is None or value == '':
            ws.write_string(row, col, '—', form)
        elif kind in PATTERN:
            ws.write_number(row, col, _number(value, kind), form)
        elif ws.write_string(row, col, str(value), form) < 0:
            raise ValueError('Слишком длинное значение в ячейке Excel.')

    def sheet(name, title, width, color):
        ws = book.add_worksheet(name)
        ws.hide_gridlines(2)
        ws.set_zoom(85)
        ws.set_tab_color(color)
        ws.set_landscape()
        ws.set_paper(8 if width > 16 else 9)
        ws.fit_to_pages(1, 1 if name == 'Матрица' else 0)
        ws.set_margins(.25, .25, .4, .45)
        ws.set_footer('&LDrandidis-AI   /   Ассортимент&R&P / &N')
        ws.set_default_row(23)
        ws.set_row(0, 38)
        put(ws, 0, 0, title + '     /     ' + period, banner, span=width)
        return ws

    def grid(name, title, hint, columns, records, color):
        ws = sheet(name, title, len(columns), color)
        put(ws, 1, 0, hint, note, span=len(columns))
        ws.set_row(1, 38)
        ws.set_row(2, 44)
        ws.freeze_panes(3, 2)
        ws.repeat_rows(0, 2)
        for j, (_, heading, width, _) in enumerate(columns):
            ws.set_column(j, j, width)
            ws.write_string(2, j, heading, head)
        if not records:
            put(ws, 3, 0, 'Замечаний нет.', note, span=len(columns))
            return
        ws.autofilter(2, 0, len(records) + 2, len(columns) - 1)
        for i, record in enumerate(records, 3):
            height = 25
            for j, (key, _, width, kind) in enumerate(columns):
                value = record[key]
                form = fmt[i % 2, kind]
                if isinstance(value, bool):
                    if value:
                        form = warning
                    value = 'Да' if value else 'Нет'
                if key == 'group' and not value:
                    value, form = 'Вне матрицы', warning
                if kind == 'text' and value:
                    height = max(height, 15 * len(wrap(str(value), int(width * .8) - 3)) + 8)
                put(ws, i, j, value, form, kind)
            ws.set_row(i, min(height, 400))

    main = sheet('Матрица', 'ABC / XYZ     •     ' + label + '     /     ' + report['company'], 16, NAVY)
    main.set_column(0, 15, 10)
    main.set_column(9, 9, 2)
    main.freeze_panes(1, 0)
    main.set_row(1, 7)
    main.set_row(3, 30)
    main.set_row(4, 8)
    main.set_row(18, 8)
    coverage = total['covered'] / total['base'] if total['base'] else None
    cards = [
        ('Товаров в выборке', total['items'], 'count', NAVY),
        ('В матрице', total['classified'], 'count', TEAL),
        ('Вне матрицы', total['items'] - total['classified'], 'count', GOLD),
        ('Охват базы ABC', coverage, 'ratio', BLUE),
        ('Выручка, ₽', total['revenue'], 'amount', NAVY),
        ('Себестоимость, ₽', total['cost'], 'amount', NAVY),
        ('Валовая прибыль, ₽', total['profit'], 'amount', TEAL),
        ('Остаток на конец, ₽', total['stock'], 'amount', BLUE),
    ]
    for i, (caption, value, kind, color) in enumerate(cards):
        row, col = 2 if i < 4 else 20, 4 * (i % 4)
        title = style(bg_color=color, font_color='white', align='center', bold=True)
        number = style(bg_color=PAPER, font_size=16, bold=True, font_color=color,
                       num_format=PATTERN[kind], align='center', shrink=True)
        put(main, row, col, caption, title, span=4)
        put(main, row + 1, col, value, number, kind, 4)

    put(main, 5, 0, '01     /     Группа   ·   товаров   ·   сумма в рублях   ·   доля базы ABC', section, span=9)
    put(main, 5, 10, '02     /     Лидеры по доле базы ABC', section, span=6)
    cells = {item['group']: item for item in report['matrix']}
    for j, (letter, color, tint) in enumerate(zip('XYZ', (TEAL, BLUE, GOLD), ('#E0F4EF', PAPER, '#FFF1DD'))):
        col = 3 * j
        title = style(bg_color=color, font_color='white', align='center', bold=True, font_size=12)
        amount = style(bg_color=tint, font_color=color, bold=True, font_size=14,
                       align='center', num_format=PATTERN['amount'], shrink=True)
        pct = style(bg_color=tint, font_color=INK, align='center', num_format=PATTERN['ratio'])
        for i, rank in enumerate('ABC'):
            row = 7 + 4 * i
            cell = cells[rank + letter]
            main.set_row(row - 1, 6)
            main.set_row(row + 1, 27)
            put(main, row, col, cell['group'] + '     /     ' + str(cell['count']) + ' шт.', title, span=3)
            put(main, row + 1, col, cell['value'], amount, 'amount', 3)
            put(main, row + 2, col, cell['share'], pct, 'ratio', 3)

    leaders = sorted((r for r in report['items'] if r['abc'] and r['share'] is not None),
                     key=lambda r: (-r['value'], r['sku']))[:6]
    if leaders:
        for i, r in enumerate(leaders, 7):
            put(main, i, 16, r['sku'], fmt[0, 'text'])
            put(main, i, 17, r['share'], fmt[0, 'ratio'], 'ratio')
        main.set_column(16, 17, 19, None, {'hidden': True})
        chart = book.add_chart({'type': 'bar'})
        chart.add_series({'name': 'Доля базы ABC', 'categories': ['Матрица', 7, 16, 6 + len(leaders), 16],
                          'values': ['Матрица', 7, 17, 6 + len(leaders), 17],
                          'fill': {'color': TEAL}, 'border': {'none': True},
                          'data_labels': {'value': True, 'num_format': '0.0%', 'position': 'outside_end'}})
        chart.set_x_axis({'visible': False, 'min': 0, 'max': float(leaders[0]['share']) * 1.35,
                          'major_gridlines': {'visible': False}})
        chart.set_y_axis({'reverse': True, 'line': {'none': True}, 'num_font': {'size': 10, 'color': INK}})
        chart.set_chartarea({'border': {'none': True}})
        chart.set_legend({'none': True})
        chart.show_hidden_data()
        chart.set_size({'width': 442, 'height': 310})
        main.insert_chart('K7', chart)
    else:
        put(main, 9, 10, 'Нет положительных значений для ABC.', note, span=6)

    put(main, 19, 0, '03     /     Итоги по всем строкам выгрузки, включая позиции вне матрицы', section, span=16)
    main.set_row(21, 30)
    main.set_row(22, 8)
    put(main, 23, 0, '04     /     Как читать результат', section, span=16)

    def pct_text(key):
        return format((report[key] * 100).normalize(), 'f').replace('.', ',') + '%'

    def rub(value):
        return f'{value:,.2f}'.replace(',', ' ').replace('.', ',') + ' ₽'

    notes = [
        f"Полных рядов — {total['complete']} из {total['items']}. База ABC включает положительные значения "
        f"по полным рядам. В матрице {rub(total['covered'])} из {rub(total['base'])}.",
        f"ABC по убыванию вклада. Доля до группы равных значений ниже {pct_text('a')} — A, "
        f"далее до {pct_text('b')} без включения — B, остальные — C.",
        f"XYZ по количеству продаж. Коэффициент вариации до {pct_text('x')} включительно — X, "
        f"до {pct_text('y')} включительно — Y, выше — Z.",
        f"Для XYZ нужно минимум {report['min_months']} мес., полный ряд, положительный средний спрос и отсутствие дефицита. "
        "Прочерк означает, что данных нет или расчёт неприменим.",
        "На листе «Товары» выберите группу в фильтре. История по артикулу есть на листе «По месяцам», "
        "замечания и действия — на листе «Проверка».",
    ]
    for i, line in enumerate(notes, 24):
        main.set_row(i, 29)
        put(main, i, 0, line, note, span=16)
    main.print_area(0, 0, 28, 15)

    product = [('sku', 'Артикул', 18, 'text'), ('name', 'Товар', 32, 'text')]
    facts = [
        ('unit', 'Ед.', 10, 'text'), ('quantity', 'Продано', 15, 'quantity'),
        ('revenue', 'Выручка, ₽', 19, 'amount'), ('cost', 'Себестоимость, ₽', 19, 'amount'),
        ('profit', 'Валовая прибыль, ₽', 19, 'amount'), ('stock', 'Остаток на конец, ₽', 19, 'amount'),
        ('stockout', 'Дефицит', 14, 'mark'), ('seasonal', 'Сезонность', 15, 'mark'),
    ]
    grid('Товары', 'Товары   /   ' + label,
         'Доли и группа рассчитаны по выбранному показателю. Среднее и коэффициент вариации (CV) относятся к количеству продаж за месяц. Прочерк означает отсутствие данных или класса.',
         product + [
             ('group', 'Группа', 18, 'mark'), ('abc_revenue', 'ABC по выручке', 15, 'mark'),
             ('abc_profit', 'ABC по прибыли', 15, 'mark'), ('xyz', 'XYZ', 10, 'mark'),
             ('share', 'Доля базы', 14, 'ratio'), ('cumulative', 'Накопленная доля', 16, 'ratio'),
             ('cv', 'CV', 13, 'ratio'), ('action', 'Что сделать', 44, 'text'),
             ('note', 'Пояснение', 40, 'text'), ('months', 'Месяцев', 14, 'count'),
             ('mean', 'Среднее в месяц', 16, 'mean'),
         ] + facts, report['items'], TEAL)
    grid('По месяцам', 'Месячные продажи',
         'Отфильтруйте строки по артикулу для сверки с выгрузкой. Пропущенные месяцы не подставлены. Остатки разных месяцев не суммируются.',
         product + [('month', 'Месяц', 14, 'text'), ('line', 'Строка файла', 14, 'count')] + facts,
         report['rows'], BLUE)
    grid('Проверка', 'Проверка данных',
         'У одного артикула может быть несколько замечаний. Используйте артикул для сверки с листом «По месяцам».',
         product + [('issue', 'Что проверить', 48, 'text'), ('action', 'Что сделать', 54, 'text')],
         report['checks'], GOLD)
