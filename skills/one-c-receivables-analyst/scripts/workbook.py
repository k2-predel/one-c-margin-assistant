"""Static, local Excel view of a validated accounts receivable snapshot."""
from datetime import date
from decimal import Decimal
from textwrap import wrap


NAVY, BLUE, CORAL, TEAL = '#102439', '#245F96', '#FF8660', '#137566'
INK, MUTED, PAPER = '#142E43', '#415D75', '#EFF4F9'
MONEY = '#,##0.00;[Red](#,##0.00);0.00'


def _number(value):
    amount = Decimal(value)
    if not amount.is_finite() or len(amount.normalize().as_tuple().digits) > 15:
        raise ValueError('Сумма превышает точность Excel. Выполните расчёт без --xlsx.')
    return float(amount)


def write_workbook(target, report):
    """Write into a caller-owned binary stream. Do not create temporary files."""
    try:
        import xlsxwriter
    except ImportError as exc:
        raise ValueError('Для записи XLSX нужен XlsxWriter. Можно выполнить анализ без --xlsx.') from exc
    options = {'in_memory': True, 'strings_to_urls': False, 'strings_to_formulas': False}
    with xlsxwriter.Workbook(target, options) as book:
        _render(book, report)


def _render(book, report):
    when = date.fromisoformat(report['as_of']).strftime('%d.%m.%Y')
    horizon, totals = report['horizon'], report['totals']
    book.set_properties({'title': 'Дебиторская задолженность на ' + when, 'author': 'Drandidis-AI'})

    def style(**opts):
        return book.add_format({'font_name': 'Calibri', 'font_size': 11, 'font_color': INK,
                                'valign': 'vcenter', **opts})

    banner = style(bg_color=NAVY, font_color='white', font_size=18, bold=True, indent=1)
    section = style(bg_color=BLUE, font_color='white', bold=True, indent=1)
    hint = style(bg_color=PAPER, font_color=MUTED, text_wrap=True, indent=1)
    head = style(bg_color=NAVY, font_color='white', font_size=10, text_wrap=True, align='center', bold=True)
    flag = style(bg_color='#FFE7DE', font_color='#84300F', bold=True, align='center', text_wrap=True)
    review = style(bg_color='#FFF0D3', font_color='#784706', bold=True, align='center', text_wrap=True)
    fmt = {}
    for band, color in enumerate(('white', PAPER)):
        for kind, pattern in [('amount', MONEY), ('count', '#,##0'), ('date', 'dd.mm.yyyy')]:
            fmt[band, kind] = style(bg_color=color, align='right', shrink=True, indent=1, num_format=pattern)
        fmt[band, 'text'] = style(bg_color=color, align='left', indent=1, text_wrap=True)
        fmt[band, 'bool'] = style(bg_color=color, align='center', font_color=MUTED)

    def sheet(name, title, width, color):
        ws = book.add_worksheet(name)
        ws.set_tab_color(color)
        ws.hide_gridlines(2)
        ws.set_zoom(85)
        ws.set_landscape()
        ws.set_paper(9 if width <= 12 else 8)
        ws.fit_to_pages(1, 1 if name == 'Обзор' else 0)
        ws.set_margins(.25, .25, .4, .45)
        ws.set_footer('&LDrandidis-AI   /   Дебиторская задолженность&R&P / &N')
        ws.set_default_row(24)
        ws.set_row(0, 40)
        ws.merge_range(0, 0, 0, width - 1, title + '     /     ' + when, banner)
        return ws

    def grid(name, title, note, columns, records, freeze, color):
        ws = sheet(name, title, len(columns), color)
        last = len(columns) - 1
        ws.set_row(1, 36)
        ws.merge_range(1, 0, 1, last, note, hint)
        ws.set_row(2, 44)
        ws.freeze_panes(3, freeze)
        ws.repeat_rows(0, 2)
        for j, (_, label, width, _) in enumerate(columns):
            ws.set_column(j, j, width)
            ws.write_string(2, j, label, head)
        if not records:
            ws.merge_range(3, 0, 3, last, 'Нет позиций за выбранный период.', hint)
            return
        ws.autofilter(2, 0, len(records) + 2, last)
        for i, row in enumerate(records, 3):
            height = 24
            for j, (key, _, width, kind) in enumerate(columns):
                value = row[key]
                form = fmt[i % 2, kind]
                if key == 'disputed' and kind == 'bool' and not row['dispute_known']:
                    ws.write_string(i, j, '—', form)
                elif value is None or value == '':
                    ws.write_blank(i, j, None, form)
                elif kind == 'date':
                    d = date.fromisoformat(value)
                    if d.year < 1900:
                        ws.write_string(i, j, value, fmt[i % 2, 'text'])
                    else:
                        ws.write_datetime(i, j, d, form)
                elif kind == 'bool':
                    ws.write_string(i, j, 'Да' if value else 'Нет', review if value else form)
                elif kind == 'text':
                    if key == 'bucket' and row['balance'] > 0:
                        if not row['due']:
                            form = review
                        elif row['days']:
                            form = flag
                    text = str(value)
                    if ws.write_string(i, j, text, form) < 0:
                        raise ValueError('Значение слишком длинное для ячейки Excel.')
                    if len(text) > width * .8 - 3:
                        height = max(height, 15 * len(wrap(text, int(width * .8) - 3)) + 7)
                else:
                    ws.write_number(i, j, _number(value), form)
            if height > 24:
                ws.set_row(i, min(400, height))

    cover = sheet('Обзор', 'Дебиторская задолженность', 12, CORAL)
    cover.set_column('A:L', 13)
    cover.freeze_panes(2, 0)
    cover.set_row(1, 28)
    cover.merge_range('A2:L2',
                      f"Клиентов — {len(report['customers'])}     •     Строк — {len(report['rows'])}"
                      f"     •     С нулевым остатком — {totals['closed']}     •     Все суммы в рублях", hint)
    for i in (2, 5, 13, 18):
        cover.set_row(i, 9)
    cover.set_row(4, 35)
    future_label = f'Следующие {horizon} дн., ₽'
    for j, key, label, bg, fg in [
        (0, 'gross', 'Долг покупателей, ₽', NAVY, 'white'),
        (3, 'overdue', 'Просрочено, ₽', CORAL, NAVY),
        (6, 'today', 'Срок сегодня, ₽', '#DCEBFF', BLUE),
        (9, 'upcoming', future_label, '#DDF4EE', TEAL),
    ]:
        opts = dict(bg_color=bg, font_color=fg, bold=True, align='center', shrink=True)
        cover.merge_range(3, j, 3, j + 2, label, style(**opts))
        cover.merge_range(4, j, 4, j + 2, _number(totals[key]), style(num_format=MONEY, font_size=18, **opts))

    cover.merge_range('A7:F7', 'Срок просрочки по договору', section)
    for start, label in [(0, 'Дней'), (2, 'Открытых позиций'), (4, 'Просрочено, ₽')]:
        cover.merge_range(7, start, 7, start + 1, label, head)
    for i, group in enumerate(report['aging'], 8):
        cover.merge_range(i, 0, i, 1, group['label'], fmt[i % 2, 'text'])
        cover.merge_range(i, 2, i, 3, _number(group['count']), fmt[i % 2, 'count'])
        cover.merge_range(i, 4, i, 5, _number(group['amount']), fmt[i % 2, 'amount'])

    chart = book.add_chart({'type': 'bar'})
    chart.add_series({
        'name': 'Просрочено, ₽', 'categories': ['Обзор', 8, 0, 12, 0], 'values': ['Обзор', 8, 4, 12, 4],
        'points': [{'fill': {'color': c}} for c in ('#87BDE4', '#468CC4', BLUE, CORAL, '#CF4E29')],
        'border': {'none': True}, 'gap': 70,
    })
    chart.set_legend({'none': True})
    chart.set_chartarea({'border': {'none': True}})
    chart.set_title({'name': 'Сумма по срокам просрочки, ₽', 'name_font': {'size': 12, 'color': NAVY}})
    chart.set_y_axis({'reverse': True, 'label_position': 'low', 'num_font': {'size': 10}})
    chart.set_x_axis({'min': 0, 'num_format': '#,##0.00', 'num_font': {'size': 9},
                      'major_gridlines': {'visible': True, 'line': {'color': '#DFE8F0'}}})
    chart.set_size({'width': 550, 'height': 220})
    cover.insert_chart('G7', chart)

    cover.merge_range('A15:F15', 'Остальные сроки и сверка', section)
    cover.merge_range('G15:L15', 'Особое внимание   /   Суммы могут пересекаться', section)
    for col, items in [(0, [('later', 'После выбранного периода'), ('unknown', 'Без срока оплаты'),
                            ('credit', 'Кредитовые остатки')]),
                       (6, [('disputed', 'Спорная часть долга'), ('overdue_disputed', 'Из неё просрочено'),
                            ('missed', 'Истекла обещанная дата')])]:
        for i, (key, label) in enumerate(items, 15):
            cover.merge_range(i, col, i, col + 3, label, fmt[i % 2, 'text'])
            cover.merge_range(i, col + 4, i, col + 5, _number(totals[key]), fmt[i % 2, 'amount'])

    cover.merge_range('A20:L20', 'До трёх покупателей с самой большой просрочкой', section)
    for j, end, label in [(0, 3, 'Покупатель'), (4, 5, 'Просрочено, ₽'), (6, 7, 'Из них спорных, ₽'),
                          (8, 9, 'Максимум дней'), (10, 11, 'Весь долг, ₽')]:
        cover.merge_range(20, j, 20, end, label, head)
    leaders = sorted((r for r in report['customers'] if r['overdue'] > 0),
                     key=lambda r: (-r['overdue'], r['customer']))[:3]
    if not leaders:
        cover.merge_range('A22:L22', 'Просроченных платежей с известным сроком нет.', hint)
    for i, row in enumerate(leaders, 21):
        cover.merge_range(i, 0, i, 3, '', fmt[i % 2, 'text'])
        cover.write_string(i, 0, row['customer'], fmt[i % 2, 'text'])
        cover.set_row(i, min(75, 15 * len(wrap(row['customer'], 39)) + 9))
        for j, key in zip((4, 6, 8, 10), ('overdue', 'overdue_disputed', 'max_days', 'gross')):
            form = fmt[i % 2, 'count' if key == 'max_days' else 'amount']
            cover.merge_range(i, j, i, j + 1, _number(row[key]), form)

    start = 21 + max(1, len(leaders))
    cover.set_row(start, 9)
    cover.merge_range(start + 1, 0, start + 1, 9,
                      'Сальдо для сверки  /  Долг покупателей за вычетом кредитовых остатков, ₽', section)
    cover.merge_range(start + 1, 10, start + 1, 11, _number(totals['net']), fmt[1, 'amount'])
    for i, note in enumerate([
        'В долг входят положительные остатки. Кредитовые остатки показаны отдельно. Документы без срока оплаты требуют сверки.',
        'Спорные суммы входят в долг. Обещание клиента не переносит договорный срок. Фактические поступления могут отличаться от календаря.',
        'Проверьте основания и действия на листе «Документы». Фильтры на других листах не меняют сводку.',
    ], start + 2):
        cover.set_row(i, 29)
        cover.merge_range(i, 0, i, 11, note, hint)
    cover.print_area(0, 0, start + 4, 11)

    client = ('customer', 'Покупатель', 30, 'text')
    disputed_amount = ('disputed', 'В том числе спорно, ₽', 22, 'amount')
    grid('Документы', 'Документы и этапы оплаты',
         'Дни просрочки считаются по договорному сроку. Кредитовые остатки показаны в скобках. Прочерк в графе «Спор» означает, что отметка отсутствует. Номер строки относится к исходному файлу.',
         [client, ('document', 'Документ', 20, 'text'), ('stage', 'Этап', 14, 'text'),
          ('balance', 'Остаток, ₽', 21, 'amount'), ('due', 'Срок оплаты', 17, 'date'),
          ('days', 'Дней просрочки', 16, 'count'), ('bucket', 'Категория', 24, 'text'),
          ('disputed', 'Спор', 12, 'bool'), ('promise', 'Обещанная дата', 17, 'date'),
          ('missed', 'Дата обещания прошла', 16, 'bool'), ('action', 'Что проверить', 46, 'text'),
          ('manager', 'Ответственный', 24, 'text'), ('contract', 'Договор', 20, 'text'),
          ('issued', 'Дата документа', 18, 'date'), ('line', 'Строка файла', 15, 'count'),
          ('initial', 'Сумма к оплате, ₽', 21, 'amount'), ('settled', 'Погашено, ₽', 21, 'amount')],
         report['rows'], 2, BLUE)
    grid('Клиенты', 'Долги по покупателям',
         'Сальдо приведено для сверки. Споры и истёкшие обещания могут относиться к одним и тем же документам. Не суммируйте их с долгом.',
         [client, ('gross', 'Весь долг, ₽', 21, 'amount'), ('overdue', 'Просрочено, ₽', 21, 'amount'),
          ('overdue_disputed', 'Из просрочки спорно, ₽', 21, 'amount'), ('max_days', 'Максимум дней просрочки', 17, 'count'),
          ('today', 'Срок сегодня, ₽', 21, 'amount'), ('upcoming', future_label, 21, 'amount'),
          ('later', 'Позднее, ₽', 21, 'amount'), ('unknown', 'Без срока, ₽', 21, 'amount'),
          ('credit', 'Кредитовые остатки, ₽', 21, 'amount'), ('net', 'Сальдо, ₽', 21, 'amount'),
          disputed_amount, ('missed', 'Обещанная дата прошла, ₽', 21, 'amount'),
          ('open_count', 'Открытых позиций', 16, 'count')], report['customers'], 1, NAVY)
    grid('Календарь', 'Сроки оплаты',
         f'Сегодня и следующие {horizon} дн. Суммы по договорным датам. Фактические поступления могут отличаться.',
         [('date', 'Срок оплаты', 22, 'date'), ('amount', 'К оплате, ₽', 23, 'amount'),
          disputed_amount, ('count', 'Позиций', 17, 'count')], report['calendar'], 1, TEAL)
