"""Six static worksheets for supplier performance, built from the CLI report."""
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
    'estimate': '#,##0.00##',
    'percent': '+0.00%;-0.00%;0.00%',
    'count': '#,##0',
}


def _number(value, kind):
    n = Decimal(value)
    if not n.is_finite() or not isfinite(float(n)):
        raise ValueError('Число вне диапазона Excel.')
    if kind not in ('rate', 'estimate', 'percent') and len(n.as_tuple().digits) - _trailing_zeros(n) > 15:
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
    dates = f"На конец дня {as_of}       /       Минимум заказов для рейтинга — {report['min_orders']}"
    total, suppliers = report['totals'], report['suppliers']
    book.set_properties({'title': 'Поставщики   /   ' + as_of, 'author': 'Drandidis-AI'})

    def style(**kwargs):
        return book.add_format({'font_name': 'Calibri', 'font_size': 11, 'font_color': INK,
                                'valign': 'vcenter', **kwargs})

    banner = style(bg_color=NAVY, font_color='white', bold=True, font_size=16, indent=1, shrink=True)
    section = style(bg_color=BLUE, font_color='white', bold=True, shrink=True, indent=1)
    note = style(bg_color=PAPER, font_color=MUTED, text_wrap=True, indent=1)
    head = style(bg_color=NAVY, font_color='white', font_size=10, text_wrap=True, align='center', bold=True)
    alert = style(bg_color='#FFE9DE', font_color=ORANGE, align='center', bold=True)
    good = style(bg_color='#E0F4EF', font_color=TEAL, align='center', bold=True)
    fmt = {}
    for i, color in enumerate(('white', PAPER)):
        fmt[i, 'text'] = style(bg_color=color, align='left', indent=1, text_wrap=True)
        fmt[i, 'date'] = style(bg_color=color, align='center', num_format='dd.mm.yyyy')
        for kind, pattern in PATTERN.items():
            fmt[i, kind] = style(bg_color=color, align='right', shrink=True, indent=1, num_format=pattern)
    for key, kind, tint, color in (
            ('gap_value', 'amount', '#FFE9DE', ORANGE),
            ('short_value', 'amount', '#FFE9DE', ORANGE),
            ('delay', 'count', '#FFE9DE', ORANGE),
            ('rank', 'count', '#E0F4EF', TEAL),
            ('otif', 'rate', '#DAEAF8', BLUE),
            ('up', 'percent', '#FFE9DE', ORANGE),
            ('down', 'percent', '#E0F4EF', TEAL)):
        fmt[key] = style(bg_color=tint, font_color=color, bold=True, shrink=True,
                         align='right', indent=1, num_format=PATTERN[kind])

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
            form = good if value else alert
            value = 'Да' if value else 'Нет'
        elif key == 'change' and value:
            form = fmt['up' if value > 0 else 'down']
        elif (value or key == 'otif' and value is not None) and key in fmt:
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
        ws.set_footer('&LDrandidis-AI   /   Поставщики&R&P / &N')
        ws.set_default_row(23)
        ws.set_row(0, 38)
        put(ws, 0, 0, title, banner, span=width)
        return ws

    def grid(name, columns, records, hint, color=BLUE, empty="Замечаний нет."):
        ws = sheet(name, name + '       /       ' + dates, len(columns), color)
        put(ws, 1, 0, hint, note, span=len(columns))
        ws.set_row(1, 37)
        ws.set_row(2, 49)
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
                val = rec[key]
                if isinstance(val, str) and kind == 'text':
                    height = max(height, 15 * len(wrap(str(val), int(width * .8) - 3)) + 8)
                cell(ws, i, j, val, kind, key)
            ws.set_row(i, min(height, 400))

    main = sheet('Обзор', 'Эффективность поставщиков     /     ' + report['company'], 16, NAVY)
    main.set_column(0, 15, 10)
    main.freeze_panes(2, 0)
    put(main, 1, 0, dates + '       /       Суммы в рублях', note, span=16)
    for i in (2, 5, 8, 18):
        main.set_row(i, 8)
    for i in (4, 7):
        main.set_row(i, 31)
    cards = [
        ('В срок и полностью, OTIF', 'otif', 'rate', TEAL),
        ('Оценено заказов', 'due', 'count', NAVY),
        ('Заказы с нарушениями', 'late', 'count', ORANGE),
        ('Заказы в ожидании оценки', 'pending', 'count', BLUE),
        ('Заказано к дате, ₽', 'ordered_value', 'amount', NAVY),
        ('Недопоставка, ₽', 'short_value', 'amount', ORANGE),
        ('Возвращено, ₽', 'returned_value', 'amount', BLUE),
        ('Нехватка после возвратов, ₽', 'gap_value', 'amount', ORANGE),
    ]
    for i, (title, key, kind, color) in enumerate(cards):
        row, col = 3 if i < 4 else 6, 4 * (i % 4)
        caption = style(bg_color=color, font_color='white', bold=True, align='center', shrink=True)
        figure = style(bg_color=PAPER, font_color=color, bold=True, font_size=15,
                       num_format=PATTERN[kind], align='center', shrink=True)
        put(main, row, col, title, caption, span=4)
        put(main, row + 1, col, total[key], figure, kind, span=4)

    put(main, 9, 0, '01     /     Нехватка после возвратов по позициям', section, span=8)
    put(main, 9, 8, '02     /     OTIF и число оценённых заказов', section, span=8)
    widths = [('supplier', 'Поставщик', 3), ('order', 'Заказ', 2),
              ('position', 'Поз.', 1), ('gap_value', 'Нехватка, ₽', 2)]
    j = 0
    for _, label, width in widths:
        put(main, 10, j, label, head, span=width)
        j += width
    risks = sorted((r for r in report['items'] if r['gap'] and r['gap'] > 0),
                   key=lambda r: (-r['gap_value'], r['due'], r['supplier'], r['order'], r['position']))
    compact = [style(bg_color=c, align='left', indent=1, shrink=True) for c in ('white', PAPER)]
    for i in range(11, 17):
        main.set_row(i, 31)
    for i, r in enumerate(risks[:6], 11):
        j = 0
        for key, _, width in widths:
            if key == 'gap_value':
                cell(main, i, j, r[key], 'amount', key, width)
            else:
                put(main, i, j, r[key], compact[i % 2], span=width)
            j += width
    if not risks:
        put(main, 11, 0, 'По наступившим срокам текущей нехватки нет.'
            if total['lines'] else 'Срок поставки ещё не наступил ни по одной позиции.', note, span=8)
    main.set_row(17, 34)
    put(main, 17, 0, 'До шести крупнейших сумм. Сверьте заказ и номер позиции на листе «Позиции».', note, span=8)

    # Use the largest samples, even when none meets the minimum for ranking.
    sample = sorted((s for s in suppliers if s['otif'] is not None),
                    key=lambda s: (-s['due'], s['supplier']))[:6]
    if sample:
        for i, r in enumerate(sample, 10):
            name = r['supplier']
            label = (name if len(name) <= 19 else name[:18] + '…') + '  (' + str(r['due']) + ')'
            put(main, i, 16, label, fmt[0, 'text'])
            put(main, i, 17, r['otif'], fmt[0, 'rate'], 'rate')
        main.set_column(16, 17, 22, None, {'hidden': True})
        chart = book.add_chart({'type': 'bar'})
        last = 9 + len(sample)
        colors = [{'fill': {'color': TEAL if s['rank'] is not None else '#869BAF'}} for s in sample]
        chart.add_series({'name': 'OTIF', 'categories': ['Обзор', 10, 16, last, 16],
                          'values': ['Обзор', 10, 17, last, 17], 'points': colors,
                          'border': {'none': True}, 'gap': 60,
                          'data_labels': {'value': True, 'num_format': '0.0%',
                                          'position': 'outside_end', 'font': {'size': 10}}})
        chart.set_y_axis({'reverse': True, 'num_font': {'size': 10}, 'major_tick_mark': 'none',
                          'line': {'color': '#B5CADA'}})
        chart.set_x_axis({'visible': False, 'min': 0, 'max': 1.24,
                          'major_gridlines': {'visible': False}})
        chart.set_chartarea({'border': {'none': True}})
        chart.set_legend({'none': True})
        chart.show_hidden_data()
        chart.set_size({'width': 580, 'height': 263})
        main.insert_chart('I11', chart, {'x_offset': 7, 'y_offset': 4})
    else:
        put(main, 11, 8, 'Пока нет заказов, по которым наступили сроки всех позиций.', note, span=8)
    put(main, 17, 8, 'До шести поставщиков с наибольшим числом оценённых заказов (в скобках). '
        'Серым показаны поставщики без места в рейтинге.', note, span=8)

    put(main, 19, 0, '03     /     Как читать показатели', section, span=16)
    notes = [
        'OTIF — доля заказов, по которым к сроку каждой позиции получено всё количество с учётом возвратов на этот срок. Заказ оценивается после наступления всех его сроков.',
        'Суммы на карточках относятся ко всем позициям с наступившим сроком. В них могут входить отдельные строки заказов, ещё не попавших в OTIF.',
        'Недопоставка учитывает поступления до даты отчёта. Нехватка дополнительно учитывает возвраты. Эти суммы пересекаются, складывать их нельзя.',
        'Более поздний возврат не меняет OTIF задним числом. Сверьте замены и решения по возвратам на листе «Операции». Прочерк означает, что показателя или данных нет.',
    ]
    for i, line in enumerate(notes, 20):
        main.set_row(i, 31)
        put(main, i, 0, line, note, span=16)
    main.print_area(0, 0, 23, 15)

    supplier = [('supplier', 'Поставщик', 29, 'text')]
    order = supplier + [('order', 'Заказ', 18, 'text'), ('position', 'Позиция', 15, 'text')]
    product = [('sku', 'Артикул', 18, 'text'), ('name', 'Товар', 27, 'text'), ('unit', 'Ед.', 10, 'text')]
    money = [('short_value', 'Недопоставка, ₽', 19, 'amount'),
             ('gap_value', 'Нехватка после возвратов, ₽', 20, 'amount')]
    grid('Рейтинг', [('rank', 'Место', 10, 'count')] + supplier + [
        ('otif', 'В срок и полностью, OTIF', 16, 'rate'), ('due', 'Оценено заказов', 15, 'count'),
        ('success', 'Выполнено в срок', 14, 'count'), ('late', 'Заказы с нарушениями', 16, 'count'),
        ('pending', 'Ожидают оценки', 15, 'count'), ('orders', 'Всего заказов', 13, 'count'),
        ('return_rate', 'Доля возвратов по стоимости', 17, 'rate')] + money + [
        ('action', 'Что проверить', 45, 'text'), ('lines', 'Позиций к дате', 13, 'count'),
        ('short_lines', 'Позиций с недопоставкой', 17, 'count'),
        ('on_time_rate', 'Первый приход в срок, доля позиций', 19, 'rate'),
        ('fill_rate', 'Полнота поставок по стоимости', 18, 'rate'),
        ('worst_days', 'Макс. задержка, дней', 15, 'count'),
        ('ordered_value', 'Заказано к дате, ₽', 19, 'amount'),
        ('received_value', 'Получено, ₽', 19, 'amount'), ('returned_value', 'Возвращено, ₽', 19, 'amount')],
        suppliers, 'Место определяется только по OTIF при достаточном числе оценённых заказов. '
        'Полнота поставок ограничена заказанным количеством каждой позиции. Доля возвратов рассчитана от стоимости поступлений.', TEAL)
    grid('Позиции', order + product + [
        ('due', 'Срок поставки', 16, 'date'), ('met', 'Всё в срок', 13, 'text'),
        ('status', 'Статус', 26, 'text'), ('quantity', 'Заказано', 15, 'qty'),
        ('on_due', 'К сроку за вычетом возвратов', 17, 'qty'),
        ('received', 'Получено', 15, 'qty'), ('returned', 'Возвращено', 15, 'qty'),
        ('net', 'После возвратов', 16, 'qty'), ('short', 'Недопоставка', 16, 'qty'),
        ('gap', 'Нехватка после возвратов', 17, 'qty')] + money + [
        ('delay', 'Задержка до полного прихода, дней', 20, 'count'), ('date', 'Дата заказа', 16, 'date'),
        ('first_date', 'Первый приход', 16, 'date'), ('full_date', 'Полный приход', 16, 'date'),
        ('price', 'Цена за ед., ₽', 17, 'amount'), ('action', 'Что сделать', 45, 'text')],
        report['items'], 'Задержка считается до полного поступления без вычета возвратов или до даты отчёта, если поставка ещё не завершена. '
        'Количества указаны в единицах артикула.')
    grid('Цены', supplier + product + [
        ('first_date', 'Первый заказ', 16, 'date'), ('first_price', 'Начальная цена, ₽', 19, 'estimate'),
        ('last_date', 'Последний заказ', 16, 'date'), ('last_price', 'Последняя цена, ₽', 19, 'estimate'),
        ('change', 'Изменение цены', 15, 'percent'), ('quantity', 'Заказано в последнюю дату', 17, 'qty'),
        ('impact', 'Разница на последнем объёме, ₽', 21, 'amount')],
        report['prices'], 'Цены взвешены по количеству на первую и последнюю даты заказа у одного поставщика. '
        'Разница показывает изменение стоимости последнего объёма при прочих равных. Проверьте условия договоров.', TEAL,
        'Нет артикулов с двумя разными датами заказа у одного поставщика.')
    grid('Операции', order + [
        ('date', 'Дата операции', 16, 'date'), ('operation', 'Операция', 18, 'text'),
        ('doc', 'Документ', 21, 'text')] + product + [
        ('quantity', 'Количество', 16, 'qty'), ('price', 'Цена за ед., ₽', 17, 'amount'),
        ('due', 'Срок поставки', 16, 'date'), ('id', 'Код строки', 20, 'text'),
        ('line', 'Строка файла', 14, 'count')], report['rows'],
        'Сверяйте операции по поставщику, заказу и позиции. Заказ определяет обязательство, поступления и возвраты отражают движение товара.', NAVY)
    grid('Проверка', order + [('issue', 'Что проверить', 43, 'text'), ('action', 'Следующий шаг', 54, 'text')],
         report['checks'], 'У одной позиции возможно несколько замечаний. Откройте исходные документы и проверьте условия поставки.', ORANGE)
