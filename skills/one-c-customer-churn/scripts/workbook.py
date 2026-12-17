"""Static, printable customer retention report. Never evaluate input as Excel code."""
from datetime import date, timedelta
from decimal import Decimal
from textwrap import wrap


NAVY, BLUE, TEAL, RUST = '#102439', '#235F97', '#116F61', '#AF411E'
INK, MUTED, PAPER = '#142E43', '#415D75', '#EFF4F9'
PATTERNS = {'money': '#,##0.00', 'pct': '0.00%', 'count': '#,##0', 'days': '#,##0.0'}


def _number(value, kind):
    n = Decimal(value)
    if kind == 'pct' and n.is_finite() and 0 <= n <= 100:
        return float(n / 100)
    if not n.is_finite() or len(''.join(map(str, n.as_tuple().digits)).rstrip('0')) > 15:
        raise ValueError('Число превышает точность Excel. Выполните расчёт без --xlsx.')
    return float(n)


def _date(value, offset=0):
    return (date.fromisoformat(value) + timedelta(days=offset)).strftime('%d.%m.%Y')


def build(report, path):
    """Write a standalone XLSX to a file or binary stream."""
    try:
        import xlsxwriter
    except ImportError as exc:
        raise ValueError('Для отчёта Excel нужен XlsxWriter. Можно выполнить расчёт без --xlsx.') from exc
    options = {'in_memory': True, 'strings_to_urls': False, 'strings_to_formulas': False}
    with xlsxwriter.Workbook(path, options) as book:
        _render(book, report)


def _render(book, report):
    total = report['summary']
    check = report['validation']
    def rate(rows, enabled):
        if enabled is None:
            return None
        return 100 * sum(w['shortfall'] for w in rows) / sum(w['risk'] for w in rows)

    windows = [dict(w, loss_pct=rate([w], w['loss_pct'])) for w in report['windows']]
    as_of = _date(report['as_of'])
    dates = f"{_date(report['as_of'], 1)} — {_date(report['end'])}"
    start = _date(report['start'])
    book.set_properties({'title': 'Риск оттока клиентов   /   ' + as_of, 'author': 'Drandidis-AI'})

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
        fmt[i, 'short'] = style(bg_color=bg, align='left', shrink=True, indent=1)
        fmt[i, 'date'] = style(bg_color=bg, num_format='dd.mm.yyyy', align='center')
        for key, pattern in PATTERNS.items():
            fmt[i, key] = style(bg_color=bg, num_format=pattern, align='right', shrink=True, indent=1)
    highlight = style(bg_color='#FFE9DE', font_color=RUST, bold=True, num_format=PATTERNS['money'],
                      align='right', shrink=True, indent=1)
    status = {state: style(bg_color=bg, font_color=color, bold=True, align='center', shrink=True)
              for state, bg, color in [('Пауза', '#FFE9DE', RUST), ('Задержка', '#FFF3D9', '#875108'),
                                       ('В ритме', '#E0F4EF', TEAL)]}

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
            raise ValueError('Слишком длинный текст для ячейки Excel.')

    def cell(ws, i, j, value, kind, span=1, field=''):
        form = fmt[i % 2, kind]
        if field == 'status':
            form = status.get(value, form)
        if field in ('risk', 'shortfall') and value:
            form = highlight
        put(ws, i, j, value, form, kind, span)

    def sheet(name, caption, width, color):
        ws = book.add_worksheet(name)
        ws.hide_gridlines(2)
        ws.set_zoom(85)
        ws.set_tab_color(color)
        ws.set_landscape()
        ws.set_paper(8 if name in ('Клиенты', 'Менеджеры') else 9)
        ws.fit_to_pages(1, 1 if name == 'Обзор' else 0)
        ws.set_margins(.25, .25, .4, .45)
        ws.set_footer('&LDrandidis-AI   /   Риск оттока клиентов&R&P / &N')
        ws.set_default_row(25)
        ws.set_row(0, 38)
        put(ws, 0, 0, caption, title, span=width)
        return ws

    def grid(name, columns, records, hint, color=BLUE):
        ws = sheet(name, name + '       /       Оценка на ' + as_of, len(columns), color)
        put(ws, 1, 0, hint, note, span=len(columns))
        ws.set_row(1, 38)
        ws.set_row(2, 44)
        ws.freeze_panes(3, 2 if name == 'Клиенты' else 1)
        ws.repeat_rows(0, 2)
        for j, (key, label, width, _) in enumerate(columns):
            ws.set_column(j, j, width)
            shade = NAVY
            if key in ('risk', 'at_risk', 'shortfall'):
                shade = RUST
            elif key in ('forecast', 'actual', 'returned', 'action'):
                shade = TEAL
            elif key in ('days', 'last', 'idle', 'cycle', 'due', 'baseline', 'ticket'):
                shade = BLUE
            put(ws, 2, j, label, heads[shade])
        if records:
            ws.autofilter(2, 0, len(records) + 2, len(columns) - 1)
        for i, record in enumerate(records, 3):
            height = 26
            for j, (key, _, width, kind) in enumerate(columns):
                value = record[key]
                if kind == 'text' and value:
                    n = sum(max(1, len(wrap(s, int(width * .75) - 3))) for s in value.splitlines())
                    height = max(height, 16 * n + 8)
                cell(ws, i, j, value, kind, field=key)
            ws.set_row(i, min(height, 400))

    main = sheet('Обзор', 'Риск оттока клиентов     /     ' + report['org'], 16, NAVY)
    main.set_column(0, 15, 10)
    main.freeze_panes(2, 0)
    put(main, 1, 0, f"Срез на {as_of}       /       Прогноз на {dates}       /       "
        f"Дней в периоде — {report['horizon']}", note, span=16)
    for i in (2, 6, 15, 20):
        main.set_row(i, 8)

    def cards(row, data):
        main.set_row(row, 26)
        main.set_row(row + 1, 32)
        for j, (caption, value, kind, color) in enumerate(data):
            cap = style(bg_color=color, font_color='white', bold=True, align='center', shrink=True)
            val = style(bg_color=PAPER, font_color=color, font_size=15, bold=True, num_format=PATTERNS[kind],
                        align='center', shrink=True)
            put(main, row, j * 4, caption, cap, span=4)
            put(main, row + 1, j * 4, value, val, kind, span=4)

    cards(3, [('Клиентов под риском', total['at_risk'], 'count', NAVY),
              ('Выручка под риском, ₽', total['risk'], 'money', RUST),
              ('Доля недобора по истории', rate(windows, total['loss_pct']), 'pct', BLUE),
              ('Прогноз недобора, ₽', total['forecast'], 'money', TEAL)])
    if not total['at_risk']:
        intro = 'Среди оценённых клиентов никто не задержал покупку на полтора обычных интервала. Проверьте клиентов вне расчёта.'
    elif total['loss_pct'] is None:
        intro = 'Истории пока мало для прогноза. Сумма под риском показывает обычный объём покупок клиентов с задержкой или паузой.'
    else:
        intro = ('Под риском — обычный объём покупок клиентов с задержкой или паузой. '
                 'Прогноз показывает, сколько из этой суммы может недоставать по опыту прошлых периодов.')
    main.set_row(5, 33)
    put(main, 5, 0, intro, note, span=16)
    put(main, 7, 0, '01     /     С кем связаться в первую очередь', section, span=8)
    put(main, 7, 8, '02     /     Выручка под риском и недобор по периодам, ₽', section, span=8)

    for i in range(8, 15):
        main.set_row(i, 28 if i < 14 else 37)
    leads = [c for c in report['customers'] if c['status'] in ('Задержка', 'Пауза')][:5]
    if leads:
        for j, label, span in ((0, 'Клиент', 4), (4, 'Статус', 2), (6, 'Под риском, ₽', 2)):
            put(main, 8, j, label, heads[NAVY], span=span)
        for i, client in enumerate(leads, 9):
            label = client['name']
            if len(label) > 33:
                label = label[:24] + '…' + label[-7:]
            cell(main, i, 0, label, 'short', 4)
            cell(main, i, 4, client['status'], 'short', 2, 'status')
            cell(main, i, 6, client['risk'], 'money', 2, 'risk')
        guide = 'До пяти крупнейших сумм. На листе «Клиенты» есть коды, сроки, менеджеры и следующие действия.'
    else:
        put(main, 8, 0, 'Клиенты по статусам', heads[NAVY], span=8)
        for i, label in enumerate(('В ритме', 'Мало данных', 'Нерегулярно', 'Архив'), 9):
            cell(main, i, 0, label, 'text', 5)
            cell(main, i, 5, sum(c['status'] == label for c in report['customers']), 'count', 3)
        guide = 'Проверьте сезонность и полноту истории у клиентов вне расчёта. Детали по каждому коду есть на листе «Клиенты».'
    put(main, 14, 0, guide, note, span=8)

    if any(w['risk'] for w in windows):
        chart = book.add_chart({'type': 'column'})
        for col, caption, color in ((17, 'Под риском', BLUE), (18, 'Недобор', RUST)):
            for i, w in enumerate(windows, 8):
                if col == 17:
                    cell(main, i, 16, _date(w['end'])[:5], 'text')
                cell(main, i, col, w['risk' if col == 17 else 'shortfall'], 'money')
            chart.add_series({'name': caption, 'categories': ['Обзор', 8, 16, 13, 16],
                              'values': ['Обзор', 8, col, 13, col], 'fill': {'color': color},
                              'border': {'none': True}, 'gap': 70})
        main.set_column(16, 18, 22, None, {'hidden': True})
        chart.show_hidden_data()
        chart.set_x_axis({'major_tick_mark': 'none', 'num_font': {'size': 10, 'color': INK}})
        axis = '#,##0' if max(w['risk'] for w in windows) >= 10 else '0.00'
        chart.set_y_axis({'min': 0, 'num_format': axis, 'num_font': {'size': 9, 'color': MUTED},
                          'major_gridlines': {'visible': True, 'line': {'color': '#DFE8F0'}}})
        chart.set_legend({'position': 'bottom', 'font': {'size': 10, 'color': INK}})
        chart.set_chartarea({'border': {'none': True}})
        chart.set_size({'width': 575, 'height': 215})
        main.insert_chart('I9', chart, {'x_offset': 8, 'y_offset': 4})
        history = 'На оси указаны даты окончания периодов. Недобор считается по каждому клиенту отдельно. Точные суммы на листе «История».'
    else:
        put(main, 8, 8, 'Данные для прогноза', heads[NAVY], span=8)
        for i, label, value in ((9, 'Первая продажа', start), (10, 'Первый срез', _date(windows[0]['cut'])),
                                (11, 'Последний срез', _date(windows[-1]['cut']))):
            cell(main, i, 8, label, 'text', 5)
            cell(main, i, 13, value, 'text', 3)
        history = 'В шести прошлых периодах нет выручки под риском. Сверьте даты выгрузки и при необходимости добавьте более ранние продажи.'
    put(main, 14, 8, history, note, span=8)

    test_dates = f"{_date(windows[-1]['cut'], 1)} — {as_of}"
    put(main, 16, 0, '03     /     Проверка прогноза на последнем завершённом периоде     /     ' + test_dates,
        section, span=16)
    cards(17, [('Доля за пять периодов', rate(windows[:-1], check['loss_pct']), 'pct', NAVY),
               ('Прогноз недобора, ₽', check['forecast'], 'money', BLUE),
               ('Фактический недобор, ₽', check['actual'], 'money', TEAL),
               ('Абсолютная ошибка, ₽', check['error'], 'money', RUST)])
    note_check = ('Долю рассчитали за пять предшествующих периодов. Результат одного сравнения '
                  'не определяет точность будущих прогнозов.')
    if not windows[-1]['at_risk']:
        note_check = 'На начало проверочного периода не было клиентов под риском. По такому периоду нельзя оценить точность прогноза.'
    elif check['forecast'] is None:
        note_check = 'Для проверки не хватило наблюдений за первые пять периодов. Прочерк означает, что показатель рассчитать нельзя.'
    main.set_row(19, 32)
    put(main, 19, 0, note_check, note, span=16)
    put(main, 21, 0, '04     /     Охват и ограничения', section, span=16)
    impact = report.get('sensitivity')
    caution = 'Проверьте сезонность, договорённости и графики поставок. Подробности на листе «Методика».'
    if impact:
        fraction = str(impact['share_pct']).replace('.', ',')
        variant = impact['forecast_without']
        amount = f"{variant:,.2f}".replace(',', ' ').replace('.', ',') if variant is not None else None
        effect = f'прогноз составил бы {amount} ₽.' if amount else 'данных для прогноза не хватило бы.'
        caution = (f'На одного клиента приходится {fraction} % недобора за шесть периодов. '
                   f'Без его истории {effect} См. «Методика».')
    for i, line in enumerate([
        f"Всего клиентов — {total['total']}. В расчёте — {total['regular']}, вне расчёта — {total['excluded']}. "
        f"Задержка — {total['delayed']}, пауза — {total['paused']}.",
        f"За шесть периодов в группу риска попадало клиентов — {total['clients']}. "
        f"Наблюдений с учётом повторов — {total['exposures']}. Подробности на листе «История».",
        caution
    ], 22):
        main.set_row(i, 28)
        put(main, i, 0, line, note, span=16)
    main.print_area(0, 0, 24, 15)

    def money(key, label):
        return key, label + ', ₽', 22, 'money'

    manager = ('manager', 'Менеджер', 26, 'text')
    risk = money('risk', 'Под риском')
    forecast = money('forecast', 'Прогноз недобора')
    baseline = money('baseline', 'Обычная выручка за период')
    count = ('at_risk', 'Клиентов под риском', 15, 'count')
    grid('Клиенты', [
        ('code', 'Код клиента', 18, 'text'), ('name', 'Клиент', 31, 'text'), manager,
        ('status', 'Статус', 19, 'text'), risk, forecast, ('action', 'Что проверить', 41, 'text'),
        ('last', 'Последняя покупка', 16, 'date'), ('idle', 'Дней с покупки', 13, 'count'),
        ('due', 'Ожидаемая дата заказа', 16, 'date'), ('days', 'Дней с покупками', 13, 'count'),
        ('cycle', 'Обычный интервал, дней', 15, 'days'), money('ticket', 'Типичная сумма за день покупок'),
        baseline
    ], report['customers'], f'Прогноз на {dates}. Фильтруйте по статусу и менеджеру. '
       'Задержка и пауза требуют проверки. Прочерк означает отсутствие оценки.', RUST)
    grid('Менеджеры', [
        manager, count, risk, forecast, ('delayed', 'Задержка', 14, 'count'),
        ('paused', 'Пауза', 13, 'count'), ('total', 'Всего клиентов', 14, 'count'),
        ('regular', 'В расчёте', 14, 'count'), ('excluded', 'Вне расчёта', 14, 'count'), baseline
    ], report['managers'], 'Клиент отнесён к менеджеру последней продажи. При сравнении учитывайте '
       'размер портфеля, сроки договоров и сезонность.')
    grid('История', [
        ('cut', 'Срез на конец дня', 16, 'date'), ('end', 'Конец периода', 16, 'date'),
        count, ('returned', 'Снова купили', 15, 'count'), risk,
        money('actual', 'Продажи группы за период'), money('shortfall', 'Недобор'),
        ('loss_pct', 'Доля недобора', 16, 'pct')
    ], windows, 'В каждом периоде учитываем только клиентов под риском на дату среза. '
       'Продажи считаем со следующего дня по конец периода включительно. '
       'Дополнительные покупки одного клиента не уменьшают недобор у другого.', TEAL)

    steps = [
        ('Источник', f"Продажи и возвраты с {start} по {as_of}. Строк учтено — {report['rows']}. "
         f"Строк позже даты среза — {report['skipped']}. Все суммы в рублях."),
        ('День покупки', 'Вычитаем возвраты, известные к дате среза, из соответствующих продаж. '
         'Складываем оставшиеся суммы по коду клиента за день. Дни с нулевой суммой пропускаем.'),
        ('Ритм заказов', 'Берём до семи последних дней покупок. Обычный интервал — медиана промежутков между ними. '
         'Типичная сумма — медиана дневных сумм. Для даты заказа интервал округляем вверх до целого дня.'),
        ('Обычная выручка', f"Типичную сумму умножаем на число дней в периоде ({report['horizon']}) и делим "
         'на обычный интервал. Медиану для расчёта берём без округления. Результат округляем до копеек.'),
        ('Вне расчёта', 'Меньше четырёх дней покупок — мало данных. Если наибольший из последних промежутков '
         'длиннее трёх обычных интервалов, покупки нерегулярны. В архив попадают клиенты, у которых с последней '
         'покупки прошло больше 180 дней и больше шести интервалов.'),
        ('Под риском', 'Задержка начинается через полтора интервала после покупки, пауза — через три. '
         'В этих двух группах под риском весь обычный объём выручки за период. Остальные клиенты в риск не входят.'),
        ('История', 'Повторяем расчёт на начало каждого из шести периодов. Смотрим, сколько затем купили '
         'клиенты под риском. Учитываем только возвраты новых покупок, известные к концу соответствующего периода.'),
        ('Недобор', 'У каждого клиента вычитаем фактические покупки из суммы под риском. '
         'Если покупки выше, недобор равен нулю. Складываем недоборы и делим на общую сумму под риском.'),
        ('Прогноз', 'Нужно минимум три наблюдения по двум или более клиентам. Клиент под риском в двух периодах '
         'даёт два наблюдения. Выручку под риском каждого клиента умножаем на общую долю недобора без округления. '
         'Итог складываем из сумм, округлённых до копеек.'),
        ('Проверка', 'Применяем долю за первые пять периодов к клиентам под риском перед шестым периодом. '
         'Сравниваем прогноз с фактическим недобором. Абсолютная ошибка — величина разницы между ними.'),
        ('Ограничения', 'Прогноз зависит от полноты истории и повторяемости покупок. '
         'Проверьте график закупок и действующие договоры. Задержка сама по себе не подтверждает уход клиента.')
    ]
    if impact:
        steps.append(('Влияние клиента', f"Код {impact['code']}. Наблюдений — {impact['observations']}. "
                      f"Наибольшая сумма недобора за шесть периодов. {caution} "
                      "Исключаем клиента только из истории для расчёта доли. Текущий список сохраняем."))
    steps += [('К проверке', message) for message in report['warnings']]
    grid('Методика', [('label', 'Показатель', 25, 'text'), ('info', 'Как читать расчёт', 112, 'text')],
         [{'label': label, 'info': info} for label, info in steps],
         'Прочерк означает, что показатель неизвестен или неприменим. '
         'Ноль в суммах вне расчёта показывает, что вклад клиента в оценку принят равным нулю.', NAVY)
