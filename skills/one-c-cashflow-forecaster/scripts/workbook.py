"""Static cash-flow dashboard. Its only input is a validated forecast."""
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
    """Write an in-memory workbook to an open binary stream owned by the caller."""
    try:
        import xlsxwriter
    except ImportError as exc:
        raise ValueError('Для записи XLSX нужен XlsxWriter. Можно выполнить анализ без --xlsx.') from exc
    options = {'in_memory': True, 'strings_to_urls': False, 'strings_to_formulas': False}
    with xlsxwriter.Workbook(target, options) as book:
        _render(book, report)


def _render(book, report):
    period = ' – '.join(date.fromisoformat(report[k]).strftime('%d.%m.%Y') for k in ('start', 'end'))
    scenarios = report['scenarios']
    base = scenarios[0]['totals']
    delay = report['delay']
    counts = report['counts']
    book.set_properties({'title': 'Платёжный календарь   /   ' + period, 'author': 'Drandidis-AI'})

    def style(**options):
        return book.add_format({'font_name': 'Calibri', 'font_size': 11, 'font_color': INK,
                                'valign': 'vcenter', **options})

    title = style(bg_color=NAVY, font_color='white', font_size=17, bold=True, indent=1)
    section = style(bg_color=BLUE, font_color='white', bold=True, indent=1)
    note = style(bg_color=PAPER, font_color=MUTED, indent=1, text_wrap=True)
    head = style(bg_color=NAVY, font_color='white', font_size=10, text_wrap=True, align='center', bold=True)
    alert = style(bg_color='#FFE7DE', font_color='#953614', num_format=MONEY, align='right',
                  indent=1, shrink=True, bold=True)
    formats = {}
    for band, bg in enumerate(('white', PAPER)):
        for key, pattern in [('amount', MONEY), ('balance', MONEY), ('risk', MONEY),
                             ('count', '#,##0'), ('date', 'dd.mm.yyyy')]:
            formats[band, key] = style(bg_color=bg, align='right', indent=1, shrink=True, num_format=pattern)
        formats[band, 'text'] = style(bg_color=bg, align='left', indent=1, text_wrap=True)

    def sheet(name, label, width, tab):
        ws = book.add_worksheet(name)
        ws.set_tab_color(tab)
        ws.hide_gridlines(2)
        ws.set_zoom(85)
        ws.set_landscape()
        ws.set_paper(9 if name in ('Обзор', 'Разрывы') else 8)
        ws.fit_to_pages(1, 1 if name == 'Обзор' else 0)
        ws.set_margins(.25, .25, .4, .45)
        ws.set_footer('&LDrandidis-AI   /   Платёжный календарь&R&P / &N')
        ws.set_default_row(24)
        ws.set_row(0, 38)
        ws.merge_range(0, 0, 0, width - 1, label + '     /     ' + period, title)
        return ws

    def put(ws, i, j, value, kind, width, span=1):
        form = formats[i % 2, kind]
        if value is None or value == '':
            kind, value = 'text', '—' if span > 1 else ''
            form = formats[i % 2, kind]
        if (kind == 'risk' and value > 0) or (kind == 'balance' and value < 0):
            form = alert
        if span > 1:
            ws.merge_range(i, j, i, j + span - 1, '', form)
        if value == '':
            ws.write_blank(i, j, None, form)
        elif kind == 'text':
            text = str(value)
            if ws.write_string(i, j, text, form) < 0:
                raise ValueError('Слишком длинный текст в ячейке отчёта.')
            if len(text) > width * .8 - 3:
                return min(400, 15 * len(wrap(text, int(width * .8) - 3)) + 7)
        elif kind == 'date':
            ws.write_datetime(i, j, date.fromisoformat(value), form)
        else:
            ws.write_number(i, j, _number(value), form)
        return 24

    def grid(name, label, hint, columns, records, freeze, tab, empty='Нет платежей в выгрузке.'):
        ws = sheet(name, label, len(columns), tab)
        last = len(columns) - 1
        ws.set_row(1, 36)
        ws.merge_range(1, 0, 1, last, hint, note)
        ws.set_row(2, 48)
        ws.freeze_panes(3, freeze)
        ws.repeat_rows(0, 2)
        for j, (_, caption, width, _) in enumerate(columns):
            ws.set_column(j, j, width)
            ws.write_string(2, j, caption, head)
        if not records:
            ws.merge_range(3, 0, 3, last, empty, note)
            return
        ws.autofilter(2, 0, len(records) + 2, last)
        for i, row in enumerate(records, 3):
            height = 24
            for j, (key, _, width, kind) in enumerate(columns):
                value = row[key]
                if key == 'confirmed':
                    value = ('Да' if value else 'Нет') if row['direction'] == 'Поступление' and row['status'] == 'План' else ''
                height = max(height, put(ws, i, j, value, kind, width))
            if height > 24:
                ws.set_row(i, height)

    cover = sheet('Обзор', 'Прогноз кассовых разрывов', 16, CORAL)
    cover.set_column('A:P', 10.5)
    cover.freeze_panes(2, 0)
    company = report['rows'][0]['company']
    cover.set_row(1, 26 if len(company) <= 38 else 68)
    cover.merge_range('A2:P2', (company + '     •     ' if company else '') + (' '.join(report['warnings']) or
                      f"Дней в прогнозе — {report['horizon']}     •     В плане — {counts['included']}"
                      f"     •     За горизонтом — {counts['beyond']}     •     Исключено — {counts['excluded']}"
                      "     •     Все суммы в рублях"), note)
    for i in (2, 5, 11, 21, 27):
        cover.set_row(i, 8)
    cover.set_row(4, 33)
    cards = [
        ('Доступно на начало, ₽', report['opening'], NAVY, 'white'),
        ('Пиковый разрыв по плану, ₽', base['peak_gap'], CORAL, NAVY),
        ('Остаток в конце плана, ₽', base['ending'], '#DCEBFF', BLUE),
        ('Целевой резерв, ₽', report['reserve'], '#DDF4EE', TEAL),
    ]
    for j, (caption, amount, bg, fg) in enumerate(cards):
        opts = dict(bg_color=bg, font_color=fg, bold=True, align='center', shrink=True)
        col = 4 * j
        cover.merge_range(3, col, 3, col + 3, caption, style(**opts))
        cover.merge_range(4, col, 4, col + 3, _number(amount), style(num_format=MONEY, font_size=17, **opts))

    def comparison(start, caption, columns):
        cover.merge_range(start, 0, start, 15, caption, section)
        cover.set_row(start + 1, 31)
        col = 0
        for key, label, kind, width in columns:
            cover.merge_range(start + 1, col, start + 1, col + width - 1, label, head)
            for i, scenario in enumerate(scenarios, start + 2):
                value = scenario['label'] if key == 'label' else scenario['totals'][key]
                height = put(cover, i, col, value, kind, width * 10, width)
                if height > 24:
                    cover.set_row(i, height)
            col += width

    scenario_name = ('label', 'Сценарий', 'text', 4)
    comparison(6, 'Остатки на конец дня   /   Первый разрыв и максимальная нехватка денег', [
        scenario_name, ('first_gap', 'Первый разрыв', 'date', 2), ('gap_days', 'Дней в минусе', 'count', 2),
        ('peak_gap', 'Пик разрыва, ₽', 'risk', 2), ('first_gap_amount', 'В первый день разрыва, ₽', 'risk', 2),
        ('min_date', 'Дата минимума', 'date', 2), ('ending', 'На конец, ₽', 'balance', 2)])
    comparison(22, 'Проверка устойчивости   /   Нехватка до резерва и риск выплат до поступлений', [
        scenario_name, ('inflow', 'Поступления, ₽', 'amount', 2), ('outflow', 'Выплаты, ₽', 'amount', 2),
        ('first_reserve', 'Впервые ниже резерва', 'date', 2), ('reserve_need', 'До резерва, макс., ₽', 'risk', 2),
        ('first_intraday', 'Первый риск внутри дня', 'date', 2),
        ('intraday_need', 'Пик внутри дня, ₽', 'risk', 2)])
    for i, text in enumerate([
        f'При задержке неподтверждённые поступления сдвинуты на {delay} дн. В третьем сценарии они исключены. Сроки выплат сохранены.',
        'Разрыв возникает при отрицательном остатке на конец дня. Все пики показывают разовую нехватку денег. Не складывайте их между собой.',
        'Риск внутри дня рассчитан на случай, если все выплаты пройдут раньше поступлений. Проверьте очерёдность платежей в банке.',
        'Сверьте сроки с листом «Платежи». Это снимок расчёта. Если меняете суммы или даты, исправьте исходный календарь и заново сформируйте отчёт.',
    ], 28):
        cover.set_row(i, 26)
        cover.merge_range(i, 0, i, 15, text, note)
    cover.print_area(0, 0, 31, 15)

    calendar = []
    for plan, late, firm in zip(*(s['days'] for s in scenarios), strict=True):
        calendar.append(dict(plan, delayed=late['closing'], confirmed_end=firm['closing'],
                             reserve=report['reserve'], late_in=late['inflow'], firm_in=firm['inflow'],
                             late_risk=late['intraday_need'], firm_risk=firm['intraday_need']))
    grid('Календарь', 'Платёжный календарь',
         'Выделены отрицательные остатки и возможная нехватка денег. Выплаты одинаковы для трёх сценариев. Остатки приведены на конец каждого дня.',
         [('date', 'Дата', 17, 'date'), ('opening', 'План на начало, ₽', 20, 'amount'),
          ('inflow', 'Поступления по плану, ₽', 20, 'amount'), ('outflow', 'Выплаты, ₽', 20, 'amount'),
          ('closing', 'План на конец, ₽', 20, 'balance'), ('delayed', 'С задержкой на конец, ₽', 20, 'balance'),
          ('confirmed_end', 'Подтверждённые на конец, ₽', 20, 'balance'), ('reserve', 'Резерв, ₽', 20, 'amount'),
          ('gap', 'Разрыв по плану, ₽', 20, 'risk'), ('reserve_need', 'До резерва по плану, ₽', 20, 'risk'),
          ('intraday_need', 'Внутри дня по плану, ₽', 20, 'risk'),
          ('late_risk', 'Внутри дня с задержкой, ₽', 20, 'risk'),
          ('firm_risk', 'Внутри дня, подтверждённые, ₽', 21, 'risk'),
          ('late_in', 'Поступления с задержкой, ₽', 20, 'amount'),
          ('firm_in', 'Подтверждённые поступления, ₽', 21, 'amount')], calendar, 1, BLUE)

    chart = book.add_chart({'type': 'line'})
    last = len(calendar) + 2
    for j, (label, color) in enumerate([('План', BLUE), (f'Задержка на {delay} дн.', '#D25529'),
                                        ('Только подтверждённые', TEAL), ('Резерв', '#788DA4')]):
        chart.add_series({
            'name': label, 'categories': ['Календарь', 3, 0, last, 0],
            'values': ['Календарь', 3, 4 + j, last, 4 + j],
            'line': {'color': color, 'width': 2 if j < 3 else 1.5,
                     'dash_type': ('solid', 'dash', 'long_dash', 'dot')[j]},
            'marker': {'type': 'circle', 'size': 5} if len(calendar) <= 21 else {'type': 'none'},
        })
    chart.show_hidden_data()
    chart.set_title({'name': 'Остаток на конец дня, ₽', 'name_font': {'size': 12, 'color': NAVY}})
    chart.set_chartarea({'border': {'none': True}})
    chart.set_legend({'position': 'bottom', 'font': {'size': 10}})
    chart.set_x_axis({'num_format': 'dd.mm', 'label_position': 'low',
                      'interval_unit': max(1, (len(calendar) + 15) // 16), 'num_font': {'size': 9}})
    chart.set_y_axis({'num_format': '#,##0.00', 'num_font': {'size': 9},
                      'major_gridlines': {'visible': True, 'line': {'color': '#DFE8F0'}}})
    for i in range(12, 21):
        cover.set_row(i, 24)
    chart.set_size({'width': 1190, 'height': 276})
    cover.insert_chart('A13', chart)

    gaps = [dict(gap, label=s['label']) for s in scenarios for gap in s['gaps']]
    grid('Разрывы', 'Периоды нехватки денег',
         'Каждая строка объединяет подряд идущие дни с отрицательным остатком. Пустая дата восстановления означает, что до конца прогноза остаток остался ниже нуля.',
         [('label', 'Сценарий', 36, 'text'), ('start', 'Первый день', 18, 'date'),
          ('end', 'Последний день в минусе', 20, 'date'), ('days', 'Дней', 13, 'count'),
          ('peak_date', 'Дата пика', 18, 'date'), ('peak_gap', 'Пик разрыва, ₽', 23, 'risk'),
          ('recovery', 'Восстановление до нуля или выше', 23, 'date')], gaps, 1, CORAL,
         ' '.join(report['warnings']) or 'По плановым операциям нет отрицательных остатков на конец дня. Отдельно проверьте резерв и риск внутри дня.')
    grid('Платежи', 'Платежи из выгрузки',
         'Столбцы J–L показывают даты платежа в трёх сценариях. Если дата пуста, платёж в этот сценарий не входит. Направление платежа указано в столбце D.',
         [('document', 'Документ', 22, 'text'), ('stage', 'Этап', 14, 'text'), ('date', 'Дата в файле', 17, 'date'),
          ('direction', 'Направление', 20, 'text'), ('amount', 'Сумма, ₽', 21, 'amount'),
          ('party', 'Контрагент', 26, 'text'), ('category', 'Статья', 25, 'text'),
          ('confirmed', 'Поступление подтверждено', 19, 'text'), ('status', 'Статус', 18, 'text'),
          ('plan', 'По плану', 17, 'date'), ('delayed', 'При задержке', 18, 'date'),
          ('confirmed_date', 'Только подтверждённые', 20, 'date'), ('note', 'Пояснение', 46, 'text'),
          ('line', 'Строка файла', 14, 'count')], report['rows'], 2, TEAL)
