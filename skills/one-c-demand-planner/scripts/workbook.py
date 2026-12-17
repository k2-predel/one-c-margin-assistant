"""Purchasing plan as six static Excel sheets. All business logic stays in the planner."""
from datetime import date
from decimal import Decimal
from math import isfinite
from textwrap import wrap

NAVY, BLUE, TEAL, ORANGE = '#102439', '#245F96', '#137566', '#B34218'
INK, MUTED, PAPER = '#142E43', '#415D75', '#EFF4F9'
PATTERN = {
    'amount': '#,##0.00;[Red](#,##0.00);0.00',
    'rate': '0.00%',
    'qty': '#,##0.0##',
    'estimate': '#,##0.0#####',
    'count': '#,##0',
}


def _number(value, kind):
    n = Decimal(value)
    if not n.is_finite() or not isfinite(float(n)):
        raise ValueError('Число вне диапазона Excel.')
    if kind not in ('rate', 'estimate') and len(n.as_tuple().digits) - _trailing_zeros(n) > 15:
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
    as_of = date.fromisoformat(report['as_of']).strftime('%d.%m.%Y')
    dates = f"План на {as_of}       /       Интервал между заказами, дней — {report['review']}"
    total, items = report['totals'], report['items']
    book.set_properties({'title': 'План закупок   /   ' + as_of, 'author': 'Drandidis-AI'})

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
    for key, kind, tint, color in (
            ('gap', 'estimate', '#FFE9DE', ORANGE),
            ('shortage_date', 'date', '#FFE9DE', ORANGE),
            ('order', 'qty', '#E0F4EF', TEAL),
            ('amount', 'amount', '#E0F4EF', TEAL)):
        pattern = 'dd.mm.yyyy' if kind == 'date' else PATTERN[kind]
        fmt[key] = style(bg_color=tint, font_color=color, bold=True, shrink=True,
                         align='right', indent=1, num_format=pattern)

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

    def cell(ws, i, j, value, kind, key=None, span=1):
        form = fmt[i % 2, kind]
        if isinstance(value, bool):
            if value and key == 'stockout':
                form = alert
            value = 'Да' if value else 'Нет'
        elif value and key in fmt:
            form = fmt[key]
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
        ws.set_footer('&LDrandidis-AI   /   План закупок&R&P / &N')
        ws.set_default_row(23)
        ws.set_row(0, 38)
        put(ws, 0, 0, title, banner, span=width)
        return ws

    def grid(name, columns, records, hint, color=BLUE, empty="Замечаний нет."):
        ws = sheet(name, name + '       /       ' + dates, len(columns), color)
        put(ws, 1, 0, hint, note, span=len(columns))
        ws.set_row(1, 37)
        ws.set_row(2, 44)
        ws.freeze_panes(3, 2)
        ws.repeat_rows(0, 2)
        for j, (_, heading, width, _) in enumerate(columns):
            ws.set_column(j, j, width)
            ws.write_string(2, j, heading, head)
        if not records:
            put(ws, 3, 0, empty, note, span=len(columns))
            return
        ws.autofilter(2, 0, len(records) + 2, len(columns) - 1)
        for i, rec in enumerate(records, 3):
            height = 25
            for j, (key, _, width, kind) in enumerate(columns):
                val = None if key == 'arrival' and not rec['order'] else rec[key]
                if isinstance(val, str) and kind == 'text':
                    height = max(height, 15 * len(wrap(str(val), int(width * .8) - 3)) + 8)
                cell(ws, i, j, val, kind, key)
            ws.set_row(i, min(height, 400))

    main = sheet('Обзор', 'Спрос и закупки     /     ' + report['company'], 16, NAVY)
    main.set_column(0, 15, 10)
    main.freeze_panes(2, 0)
    put(main, 1, 0, dates + '       /       Суммы в рублях', note, span=16)
    for i in (2, 5, 8, 18):
        main.set_row(i, 8)
    for i in (4, 7):
        main.set_row(i, 31)
    cards = [
        ('Новые заказы, ₽', total['budget'], 'amount', NAVY),
        ('По известным ценам, ₽', total['known_budget'], 'amount', BLUE),
        ('Позиций к заказу', total['orders'], 'count', TEAL),
        ('Риск дефицита до прихода', total['urgent'], 'count', ORANGE),
        ('Всего артикулов', total['items'], 'count', NAVY),
        ('С прогнозом', total['planned'], 'count', TEAL),
        ('С проверкой на истории', total['validated'], 'count', BLUE),
        ('Без прогноза', total['items'] - total['planned'], 'count', ORANGE),
    ]
    for i, (title, value, kind, color) in enumerate(cards):
        row, col = 3 if i < 4 else 6, 4 * (i % 4)
        caption = style(bg_color=color, font_color='white', bold=True, align='center', shrink=True)
        figure = style(bg_color=PAPER, font_color=color, bold=True, font_size=15,
                       num_format=PATTERN[kind], align='center', shrink=True)
        put(main, row, col, title, caption, span=4)
        put(main, row + 1, col, value, figure, kind, span=4)

    put(main, 9, 0, '01     /     Риск дефицита до поставки', section, span=8)
    put(main, 9, 8, '02     /     Крупнейшие закупки по известным ценам, ₽', section, span=8)
    for j, label in enumerate(('Артикул', 'Первый день', 'Пик нехватки', 'Единица')):
        put(main, 10, j * 2, label, head, span=2)
    risks = sorted((r for r in items if r['gap'] and r['gap'] > 0),
                   key=lambda r: (r['shortage_date'] or '', r['sku']))
    for i in range(11, 17):
        main.set_row(i, 31)
    for i, r in enumerate(risks[:6], 11):
        for j, (key, kind) in enumerate((('sku', 'text'), ('shortage_date', 'date'),
                                         ('gap', 'estimate'), ('unit', 'text'))):
            cell(main, i, j * 2, r[key], kind, key, 2)
    if not risks:
        put(main, 11, 0, 'По рассчитанным позициям раннего дефицита не выявлено.'
            if total['planned'] else 'Нет позиций с прогнозом.', note, span=8)
    main.set_row(17, 34)
    put(main, 17, 0, 'До шести ближайших случаев. Проверьте сроки на листе «План закупок». '
        'Не прибавляйте пик нехватки к рекомендованному заказу.', note, span=8)

    largest = sorted((r for r in items if r['amount'] and r['amount'] > 0),
                     key=lambda r: (-r['amount'], r['sku']))[:6]
    if largest:
        for i, r in enumerate(largest, 10):
            put(main, i, 16, r['sku'], fmt[0, 'text'])
            put(main, i, 17, r['amount'], fmt[0, 'amount'], 'amount')
        main.set_column(16, 17, 22, None, {'hidden': True})
        chart = book.add_chart({'type': 'bar'})
        last = 9 + len(largest)
        chart.add_series({'name': 'К закупке, ₽', 'categories': ['Обзор', 10, 16, last, 16],
                          'values': ['Обзор', 10, 17, last, 17], 'fill': {'color': TEAL},
                          'border': {'none': True}, 'gap': 60,
                          'data_labels': {'value': True, 'num_format': '#,##0.00',
                                          'position': 'outside_end', 'font': {'size': 10}}})
        chart.set_y_axis({'reverse': True, 'num_font': {'size': 10}, 'major_tick_mark': 'none',
                          'line': {'color': '#B5CADA'}})
        chart.set_x_axis({'visible': False, 'min': 0, 'max': 1.5 * float(largest[0]['amount']),
                          'major_gridlines': {'visible': False}})
        chart.set_chartarea({'border': {'none': True}})
        chart.set_legend({'none': True})
        chart.show_hidden_data()
        chart.set_size({'width': 580, 'height': 310})
        main.insert_chart('I11', chart, {'x_offset': 7, 'y_offset': 4})
    else:
        put(main, 11, 8, 'Нет заказов с положительной известной суммой.', note, span=8)

    put(main, 19, 0, '03     /     Что проверить перед заказом', section, span=16)
    notes = [
        ('Не удалось рассчитать заказ ни для одного товара. Проверьте историю продаж.' if not total['planned'] else
         'У части заказов нет цены. Сумма по известным ценам покрывает только часть плана. Позиции без прогноза исключены.'
         if total['budget'] is None else
         'В сумму входят только новые заказы с учётом кратности и минимальной партии. Поставки в пути и позиции без прогноза исключены.'),
        'При раннем дефиците согласуйте ускорение поставки или перемещение товара. После изменения графика пересчитайте план.',
        'На листе «Прогноз» проверьте спрос и ошибки модели. Учитывайте предстоящие акции, сезонность и разовые крупные заявки.',
        'Прочерк означает отсутствие данных или неприменимость показателя. Причины ограничений и действия по артикулам собраны на листе «Проверка».',
    ]
    for i, line in enumerate(notes, 20):
        main.set_row(i, 29)
        put(main, i, 0, line, note, span=16)
    main.print_area(0, 0, 23, 15)

    product = [('sku', 'Артикул', 18, 'text'), ('name', 'Товар', 30, 'text')]
    unit = [('unit', 'Ед.', 10, 'text')]
    timing = [('arrival', 'Приход при заказе в день расчёта', 20, 'date'), ('end', 'Конец расчёта', 17, 'date')]
    demand = [('demand', 'Спрос за период', 17, 'estimate'), ('incoming', 'В пути до конца периода', 18, 'qty')]
    grid('План закупок', product + [
        ('supplier', 'Поставщик', 26, 'text'), ('status', 'Статус', 24, 'text'),
        ('deadline', 'Заказать до', 17, 'date'), ('order', 'К заказу', 15, 'qty')] + unit + [
        ('amount', 'Бюджет, ₽', 19, 'amount'), ('shortage_date', 'Начало нехватки', 17, 'date'),
        ('gap', 'Пик нехватки до поставки', 18, 'estimate'), ('action', 'Что сделать', 48, 'text'),
        ('price', 'Цена, ₽ за ед.', 17, 'amount'), ('lead', 'Срок, дней', 13, 'count')] + timing + [
        ('stock', 'На складе', 15, 'qty'), ('reserved', 'В резерве', 15, 'qty'),
        ('available', 'Доступно', 15, 'qty'), ('safety', 'Страховой запас', 15, 'qty')] + demand + [
        ('need', 'Потребность до округления', 18, 'estimate'), ('minimum', 'Минимальная партия', 16, 'qty'),
        ('pack', 'Упаковка', 15, 'qty'), ('closing', 'Остаток на конец с заказом', 19, 'estimate')],
        items, 'Сначала проверьте дефицит до прихода нового заказа. Потребность учитывает график поступлений и страховой запас. Суммируйте только рубли или количества в одинаковых единицах.')
    grid('Прогноз', product + unit + [
        ('weeks', 'Недель подряд без дефицита', 18, 'count'), ('method', 'Метод', 25, 'text'),
        ('weekly', 'Спрос в неделю', 16, 'estimate'), ('daily', 'Спрос в день', 16, 'estimate'),
        ('mae4', 'MAE за неделю, модель 4 нед.', 19, 'estimate'),
        ('mae8', 'MAE за неделю, модель 8 нед.', 19, 'estimate'),
        ('wape', 'WAPE модели', 16, 'rate'), ('lead', 'Срок, дней', 13, 'count')] + timing + demand + [
        ('closing', 'Остаток на конец с заказом', 19, 'estimate')],
        items, 'При 12 полных неделях без дефицита модели сравниваются на последних четырёх. MAE — средняя абсолютная ошибка в единицах товара. WAPE — сумма абсолютных ошибок относительно фактического объёма.', TEAL)
    quantity = [('quantity', 'Количество', 18, 'qty')]
    line = [('line', 'Строка файла', 16, 'count')]
    grid('История', product + [('date', 'Начало недели', 18, 'date')] + quantity + unit +
         [('stockout', 'Дефицит', 14, 'text')] + line, report['rows'],
         'Сверьте продажи за завершённые недели. Дефицит мог ограничить продажи. Пропуск недели не равен нулевому спросу.',
         NAVY, 'Нет строк истории.')
    grid('В пути', product + [('date', 'Дата прихода', 18, 'date'), ('doc', 'Документ', 23, 'text')] +
         quantity + unit + [('used', 'В пределах периода', 18, 'text')] + line, report['deliveries'],
         'Сверьте ожидаемые даты. Поздние поставки за пределами расчётного периода не снижают текущую потребность.',
         TEAL, 'Нет ожидаемых поставок.')
    grid('Проверка', product + [('issue', 'Что проверить', 46, 'text'),
         ('action', 'Следующий шаг', 55, 'text')], report['checks'],
         'Проверьте данные и условия поставки до отправки заказа. У одного артикула может быть несколько замечаний.', ORANGE)
