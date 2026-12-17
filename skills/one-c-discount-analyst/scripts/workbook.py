"""Filterable discount review with actuals and two price scenarios, without live formulas."""
from datetime import date
from decimal import Decimal
from math import isfinite
from textwrap import wrap


NAVY, BLUE, TEAL, RUST = '#102439', '#235F97', '#116F61', '#AF411E'
INK, MUTED, PAPER = '#142E43', '#415D75', '#EFF4F9'
PATTERNS = {
    'money': '#,##0.00;-#,##0.00;0.00',
    'delta': '+#,##0.00;-#,##0.00;0.00',
    'ratio': '0.00%;-0.00%;0.00%',
    'qty': '#,##0.000;-#,##0.000;0.000',
    'count': '#,##0',
}


def _number(value, kind):
    n = Decimal(value)
    if not n.is_finite() or not isfinite(float(n)):
        raise ValueError('Число вне диапазона Excel.')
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
    start = date.fromisoformat(report['start']).strftime('%d.%m.%Y')
    unit = '₽' if report['currency'] == 'RUB' else report['currency']
    dates = f'{start} — {as_of}'
    period = f'{dates}       /       {unit}'
    total = report['totals']
    drop = format(Decimal(report['volume_drop']) * 100, 'f')
    drop = (drop.rstrip('0').rstrip('.') if '.' in drop else drop).replace('.', ',') + ' %'
    book.set_properties({'title': 'Скидки и валовая прибыль   /   ' + as_of, 'author': 'Drandidis-AI'})

    def style(**kw):
        return book.add_format({'font_name': 'Calibri', 'font_size': 11,
                                'font_color': INK, 'valign': 'vcenter', **kw})

    title = style(bg_color=NAVY, font_color='white', font_size=16, bold=True, shrink=True, indent=1)
    note = style(bg_color=PAPER, font_color=MUTED, text_wrap=True, indent=1)
    section = style(bg_color=BLUE, font_color='white', bold=True, indent=1, shrink=True)
    heads = {c: style(bg_color=c, font_color='white', font_size=10, align='center', bold=True,
                      text_wrap=True) for c in (NAVY, TEAL, BLUE, RUST)}
    fmt = {}
    for i, bg in enumerate(('white', PAPER)):
        fmt[i, 'text'] = style(bg_color=bg, align='left', text_wrap=True, indent=1)
        fmt[i, 'date'] = style(bg_color=bg, num_format='dd.mm.yyyy', align='center')
        for key, pattern in PATTERNS.items():
            fmt[i, key] = style(bg_color=bg, num_format=pattern, align='right', shrink=True, indent=1)
    for direction, fg, bg in ((1, TEAL, '#E0F4EF'), (-1, RUST, '#FFE9DE')):
        for key in ('delta', 'money', 'count', 'ratio'):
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

    def cell(ws, i, j, value, kind, span=1, field=''):
        form = fmt[i % 2, kind]
        if value and kind == 'delta':
            form = fmt[1 if value > 0 else -1, kind, 'signal']
        elif value and (field in ('excess', 'loss', 'violations', 'unknown_discount') or
                        (field in ('profit', 'margin') and value < 0)):
            form = fmt[-1, kind, 'signal']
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
        ws.set_footer('&LDrandidis-AI   /   Скидки и валовая прибыль&R&P / &N')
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
        ws.freeze_panes(3, 2 if name in ('Сделки', 'Операции') else 1)
        ws.repeat_rows(0, 2)
        for j, (key, label, width, _) in enumerate(columns):
            ws.set_column(j, j, width)
            shade = NAVY
            if key in ('excess', 'loss', 'violations', 'unknown', 'loss_count', 'unknown_discount'):
                shade = RUST
            elif key in ('target_price', 'target_profit', 'stress_profit', 'stress_delta', 'break_even_drop'):
                shade = TEAL
            elif key in ('discount', 'discount_rate', 'profit', 'margin', 'revenue', 'gross', 'cost', 'premium'):
                shade = BLUE
            put(ws, 2, j, label, heads[shade])
        if not records:
            put(ws, 3, 0, empty, note, span=len(columns))
            return
        ws.autofilter(2, 0, len(records) + 2, len(columns) - 1)
        for i, rec in enumerate(records, 3):
            height = 25
            for j, (key, _, width, kind) in enumerate(columns):
                value = rec[key]
                if key in ('excess', 'violations') and rec['unknown'] == rec['active'] > 0:
                    value = None
                if isinstance(value, str) and kind == 'text':
                    height = max(height, 15 * len(wrap(value, int(width * .8) - 3)) + 8)
                cell(ws, i, j, value, kind, field=key)
            ws.set_row(i, min(height, 400))

    main = sheet('Обзор', 'Скидки и валовая прибыль     /     ' + report['company'], 16, NAVY)
    main.set_column(0, 15, 10)
    main.freeze_panes(2, 0)
    put(main, 1, 0, period + '       /       Продажи за вычетом возвратов', note, span=16)
    for i in (2, 8, 19):
        main.set_row(i, 8)

    def cards(row, data):
        main.set_row(row, 27)
        main.set_row(row + 1, 32)
        for j, (caption, key, kind, color) in enumerate(data):
            cap = style(bg_color=color, font_color='white', bold=True, align='center', shrink=True)
            val = style(bg_color=PAPER, font_color=color, font_size=15, bold=True, num_format=PATTERNS[kind],
                        align='center', shrink=True)
            put(main, row, j * 4, caption, cap, span=4)
            amount_known = key != 'excess' or total['unknown'] != total['active'] or not total['active']
            put(main, row + 1, j * 4, total[key] if amount_known else None, val, kind, span=4)

    cards(3, [('Сумма скидок', 'discount', 'money', NAVY),
              ('Скидки к сумме по прайсу', 'discount_rate', 'ratio', NAVY),
              ('Валовая прибыль', 'profit', 'money', BLUE),
              ('Маржинальность', 'margin', 'ratio', BLUE)])
    put(main, 5, 0, 'Сценарий     /     Повышаем цены до допустимого минимума там, где скидка превышает лимит',
        section, span=16)
    cards(6, [('Скидки сверх лимита', 'excess', 'money', RUST),
              ('Прибыль при прежнем объёме', 'target_profit', 'money', TEAL),
              (f'Прибыль при спаде на {drop}', 'stress_profit', 'money', TEAL),
              ('При спаде  /  Разница с фактом', 'stress_delta', 'delta', TEAL if total['stress_delta'] >= 0 else RUST)])

    put(main, 9, 0, f'01     /     Продажи и скидки, {unit}', section, span=8)
    put(main, 14, 0, '02     /     Сколько строк проверить', section, span=8)
    for i, label, key, kind in (
            (10, 'Сумма по прайсу', 'gross', 'money'),
            (11, 'Фактическая выручка', 'revenue', 'money'),
            (12, 'Скидки с неизвестным лимитом', 'unknown_discount', 'money'),
            (13, 'Убыток от продаж ниже себестоимости', 'loss', 'money'),
            (15, 'Скидка выше лимита', 'violations', 'count'),
            (16, 'Лимит не указан', 'unknown', 'count'),
            (17, 'Цена ниже себестоимости', 'loss_count', 'count')):
        main.set_row(i, 30)
        cell(main, i, 0, label, 'text', 5)
        missing = key == 'violations' and total['unknown'] == total['active'] > 0
        cell(main, i, 5, None if missing else total[key], kind, 3, key)
    main.set_row(18, 41)
    premium = format(total['premium'], ',.2f').replace(',', ' ').replace('.', ',')
    put(main, 18, 0, f'Выручка равна сумме по прайсу за вычетом скидок плюс надбавки {premium} {unit}. '
        'Убыток уже учтён в прибыли.', note, span=8)

    # Keep one dimension on the chart. Use a factual fallback when there is no excessive discount.
    key, caption, color = 'excess', 'Скидки сверх лимита', RUST
    if not total['excess']:
        key, caption, color = ('discount', 'Все скидки', BLUE) if total['discount'] else ('revenue', 'Выручка', BLUE)
    source = [(r['name'], r[key]) for r in report['managers'] if r[key] > 0]
    sample = sorted(source, key=lambda pair: (-pair[1], pair[0]))[:6]
    put(main, 9, 8, f'03     /     {caption} по менеджерам, {unit}', section, span=8)
    if sample:
        for i, (name, value) in enumerate(sample, 10):
            label = name if len(name) <= 24 else name[:16] + '…' + name[-7:]
            cell(main, i, 16, label, 'text')
            cell(main, i, 17, value, 'money')
        main.set_column(16, 17, 22, None, {'hidden': True})
        chart = book.add_chart({'type': 'bar'})
        last = 9 + len(sample)
        chart.add_series({'name': caption, 'categories': ['Обзор', 10, 16, last, 16],
                          'values': ['Обзор', 10, 17, last, 17], 'fill': {'color': color},
                          'gap': 90 if len(sample) >= 3 else 210, 'border': {'none': True},
                          'data_labels': {'value': True, 'position': 'outside_end',
                                          'num_format': '#,##0.00', 'font': {'size': 10, 'color': INK}}})
        chart.set_x_axis({'visible': False, 'min': 0, 'max': 1.55 * float(sample[0][1]),
                          'major_gridlines': {'visible': False}})
        chart.set_y_axis({'reverse': True, 'label_position': 'low', 'major_tick_mark': 'none',
                          'num_font': {'size': 10, 'color': INK}, 'line': {'color': '#B5CADA'}})
        chart.set_chartarea({'border': {'none': True}})
        chart.set_legend({'none': True})
        chart.show_hidden_data()
        chart.set_size({'width': 578, 'height': 288})
        main.insert_chart('I11', chart, {'x_offset': 6, 'y_offset': 5})
    else:
        put(main, 13, 8, 'Нет положительных сумм для сравнения.', note, span=8)
    put(main, 18, 8, 'До шести крупнейших сумм. Сверьте объём продаж, договоры и индивидуальные лимиты '
        'по каждому менеджеру.', note, span=8)

    put(main, 20, 0, '04     /     Как читать сценарии и сверить документы', section, span=16)
    baseline = ('При прежнем объёме рост валовой прибыли равен скидкам сверх лимита. Это оценка при сохранении спроса. '
                'По строкам без лимита цену оставляем прежней.')
    stress = (f'Во втором сценарии объём снижается на {drop} только у позиций с повышенной ценой. '
              'В правой карточке показано изменение валовой прибыли относительно факта.')
    if not total['active']:
        baseline = 'Все позиции полностью возвращены. Вклад этих строк в суммы равен нулю.'
        stress = 'Для расчёта сценариев выберите период с продажами, которые остались у клиентов.'
    elif total['unknown'] == total['active']:
        baseline = 'Лимиты скидок по всем оставшимся позициям неизвестны. Оценить эффект изменения цен пока нельзя.'
        stress = 'В обоих сценариях сохранены исходные цены. Проверьте действующие условия и повторите расчёт.'
    elif total.get('portfolio_drop') is not None:
        threshold = format(total['portfolio_drop'], '.2%').replace('.', ',').replace('%', ' %')
        stress = (f'При повышении цены объём снижается на {drop} только по затронутым позициям. '
                  f'Порог снижения объёма по этим строкам — {threshold}.')
    notes = [
        baseline, stress,
        'На листе «Сделки» проверьте цену, лимит и согласование. Сопоставьте отгрузку и возвраты на листе '
        '«Операции» по коду продажи. Прочерк означает отсутствие значения.',
        f"Строк продаж за вычетом полных возвратов — {total['active']}. Полных возвратов — {total['full_returns']}. "
        f"Строк вне периода — {report['skipped']}. Пояснений на листе «Проверка» — {len(report['checks'])}.",
    ]
    for i, text in enumerate(notes, 21):
        main.set_row(i, 30)
        put(main, i, 0, text, note, span=16)
    main.print_area(0, 0, 24, 15)

    def amount(key, label, kind='money'):
        return key, f'{label}, {unit}', 20, kind

    facts = [amount('discount', 'Сумма скидок'), ('discount_rate', 'Скидки к прайсу', 16, 'ratio'),
             amount('revenue', 'Выручка'), amount('profit', 'Валовая прибыль'),
             ('margin', 'Маржинальность', 18, 'ratio'), amount('loss', 'Убыток от продаж ниже себестоимости')]
    scenarios = [amount('target_profit', 'Прибыль при прежнем объёме'),
                 amount('stress_profit', f'Прибыль при спаде на {drop}'),
                 amount('stress_delta', 'Разница с фактом при спаде', 'delta')]
    reconcile = [amount('gross', 'Сумма по прайсу'), amount('premium', 'Надбавка к прайсу'),
                 amount('cost', 'Себестоимость')]
    metrics = [amount('excess', 'Скидки сверх лимита'), ('violations', 'Строк сверх лимита', 15, 'count'),
               *facts, *scenarios, amount('unknown_discount', 'Скидки без лимита'), *reconcile,
               ('active', 'Строк с продажами', 15, 'count'), ('approved', 'Особый лимит', 15, 'count'),
               ('unknown', 'Без лимита', 15, 'count'), ('loss_count', 'С убытком', 15, 'count'),
               ('full_returns', 'Полный возврат', 15, 'count')]
    for name, key, label in (('Менеджеры', 'managers', 'Менеджер'), ('Клиенты', 'customers', 'Клиент'),
                             ('Товары', 'products', 'Товар')):
        grid(name, [('name', label, 33, 'text'), *metrics], report[key],
             'Показатели учитывают возвраты. Надбавки показаны отдельно. Для сценариев меняются только цены ниже '
             'допустимой границы. Сравнивайте группы с похожим объёмом и условиями продаж.',
             empty='Нет продаж для сравнения.')

    code = ('id', 'Код продажи', 20, 'text')
    axes = [('manager', 'Менеджер', 24, 'text'), ('customer', 'Клиент', 28, 'text'),
            ('product', 'Товар', 27, 'text')]
    details = [('date', 'Дата', 16, 'date'), ('doc', 'Документ', 19, 'text'), ('line', 'Строка', 13, 'text')]
    grid('Сделки', [code, *details[1:], ('status', 'Результат проверки', 26, 'text'), *axes,
                    amount('excess', 'Скидка сверх лимита'), *facts, *scenarios,
                    ('break_even_drop', 'Допустимый спад объёма', 18, 'ratio'),
                    amount('list_price', 'Цена по прайсу'), amount('price', 'Цена продажи'),
                    amount('unit_cost', 'Себестоимость единицы'), amount('floor', 'Минимальная цена по лимиту'),
                    amount('target_price', 'Цена в сценарии'), ('base_limit', 'Базовый лимит', 15, 'ratio'),
                    ('approved_limit', 'Особый лимит', 15, 'ratio'), ('limit', 'Применённый лимит', 16, 'ratio'),
                    ('approval', 'Основание', 31, 'text'), ('unit', 'Ед. изм.', 12, 'text'),
                    ('quantity', 'Отгружено', 16, 'qty'), ('returned', 'Возвращено', 16, 'qty'),
                    ('net_qty', 'После возвратов', 16, 'qty'), *reconcile, details[0]],
         report['items'], 'Допустимый спад объёма рассчитан для прибыльных строк с повышением цены. '
         'Прочерк в превышении означает, что лимит неизвестен. Сверьте условия с договором.', TEAL)
    grid('Операции', [('row', 'Строка файла', 13, 'count'), code, ('kind', 'Операция', 16, 'text'),
                      *details, *axes, ('unit', 'Ед. изм.', 12, 'text'), ('quantity', 'Количество', 16, 'qty')],
         report['rows'], 'Для проверки выберите код продажи. Положительное количество означает отгрузку, '
         'отрицательное — возврат по той же позиции.', NAVY)
    grid('Проверка', [('id', '№', 10, 'count'), ('issue', 'Что проверить', 114, 'text')],
         [{'id': i, 'issue': issue} for i, issue in enumerate(report['checks'], 1)],
         'Сверьте цены и лимиты с действовавшими на дату сделки условиями, прежде чем менять политику скидок.', RUST)
