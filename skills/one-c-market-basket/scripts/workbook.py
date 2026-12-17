"""Printable, formula-free Excel export of market basket recommendations."""
from datetime import date, timedelta
from decimal import Decimal
from textwrap import wrap


NAVY, BLUE, TEAL, RUST = '#102439', '#235F97', '#116F61', '#AF411E'
INK, MUTED, PAPER = '#142E43', '#415D75', '#EFF4F9'
PATTERNS = {'money': '#,##0.00', 'pct': '0.00%', 'count': '#,##0',
            'pp': '+0.00;-0.00;0.00', 'lift': '0.0000"×"'}


def _number(value, kind):
    n = Decimal(value)
    if not n.is_finite():
        raise ValueError('Значение нельзя записать в Excel.')
    if kind in ('money', 'count') and len(''.join(map(str, n.as_tuple().digits)).rstrip('0')) > 15:
        raise ValueError('Число превышает точность Excel. Выполните расчёт без --xlsx.')
    return float(n)


def _date(value, offset=0):
    return (date.fromisoformat(value) + timedelta(days=offset)).strftime('%d.%m.%Y')


def _short(value, length):
    return value if len(value) <= length else value[:length - 5] + '…' + value[-4:]


def _rates(row, size):
    """Preserve exact denominators for Excel. Round only for display."""
    conditional = Decimal(row['orders']) / row['source_count']
    base = Decimal(row['target_count']) / size
    return dict(row, support_pct=Decimal(row['orders']) / size,
                confidence_pct=conditional, base_pct=base,
                gain_pp=100 * (conditional - base), lift=conditional / base)


def build(report, path):
    """Write to a path or binary stream. Treat cell contents as untrusted data."""
    try:
        import xlsxwriter
    except ImportError as exc:
        raise ValueError('Для отчёта нужен XlsxWriter. Можно выполнить расчёт без --xlsx.') from exc
    options = {'in_memory': True, 'strings_to_urls': False, 'strings_to_formulas': False}
    with xlsxwriter.Workbook(path, options) as book:
        _render(book, report)


def _render(book, report):
    t, p, v = report['summary'], report['params'], report['validation']
    as_of = _date(report['as_of'])
    interval = f"{_date(v['cut'], 1)} — {as_of}"
    book.set_properties({'title': 'Анализ корзины и допродажи   /   ' + as_of, 'author': 'Drandidis-AI'})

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
        fmt[i, 'code'] = style(bg_color=bg, align='left', num_format='@', text_wrap=True, indent=1)
        fmt[i, 'date'] = style(bg_color=bg, num_format='dd.mm.yyyy', align='center')
        for key, pattern in PATTERNS.items():
            fmt[i, key] = style(bg_color=bg, num_format=pattern, align='right', shrink=True, indent=1)
    positive = style(bg_color='#E0F4EF', font_color=TEAL, bold=True, align='center')
    negative = style(bg_color=PAPER, font_color=MUTED, align='center')
    emphasis = style(bg_color='#E0F4EF', font_color=TEAL, bold=True, text_wrap=True, indent=1)

    def put(ws, i, j, value, form, kind='text', span=1):
        if span > 1:
            ws.merge_range(i, j, i, j + span - 1, '', form)
        if value is None or value == '':
            ws.write_string(i, j, '—', form)
        elif kind == 'date':
            d = date.fromisoformat(value)
            if d.year >= 1900:
                ws.write_datetime(i, j, d, form)
            else:
                ws.write_string(i, j, value, form)
        elif kind in PATTERNS:
            ws.write_number(i, j, _number(value, kind), form)
        elif ws.write_string(i, j, str(value), form) < 0:
            raise ValueError('Слишком длинный текст для ячейки Excel.')

    def cell(ws, i, j, value, kind, span=1, field=''):
        if field in ('outcome', 'baseline_outcome'):
            put(ws, i, j, value, positive if value == 'Куплен' else negative)
            return
        form = emphasis if field == 'target_name' else fmt[i % 2, kind]
        put(ws, i, j, value, form, kind, span)

    def sheet(name, caption, width, color):
        ws = book.add_worksheet(name)
        ws.hide_gridlines(2)
        ws.set_zoom(85)
        ws.set_tab_color(color)
        ws.set_landscape()
        ws.set_paper(9 if name in ('Обзор', 'Методика') else 8)
        ws.fit_to_pages(1, 1 if name == 'Обзор' else 0)
        ws.set_margins(.25, .25, .4, .45)
        ws.set_footer('&LDrandidis-AI   /   Анализ корзины и допродажи&R&P / &N')
        ws.set_default_row(25)
        ws.set_row(0, 38)
        put(ws, 0, 0, caption, title, span=width)
        return ws

    def grid(name, columns, records, hint, color=BLUE):
        when = interval if name == 'Проверка' else 'Срез на ' + as_of
        ws = sheet(name, name + '       /       ' + when, len(columns), color)
        put(ws, 1, 0, hint, note, span=len(columns))
        ws.set_row(1, 38)
        ws.set_row(2, 44)
        ws.freeze_panes(3, 1 if name == 'Методика' else 2)
        ws.repeat_rows(0, 2)
        for j, (key, label, width, _) in enumerate(columns):
            ws.set_column(j, j, width)
            shade = NAVY
            if key in ('typical', 'gain_pp', 'lift'):
                shade = RUST
            elif key in ('target', 'target_name', 'hit', 'confidence_pct'):
                shade = TEAL
            elif key in ('source', 'source_name', 'baseline', 'baseline_name', 'baseline_outcome', 'base_pct'):
                shade = BLUE
            put(ws, 2, j, label, heads[shade])
        if not records:
            ws.set_row(3, 34)
            put(ws, 3, 0, 'Нет строк для выбранного периода и порогов. См. «Методика».', note, span=len(columns))
            return
        ws.autofilter(2, 0, len(records) + 2, len(columns) - 1)
        for i, row in enumerate(records, 3):
            record = _rates(row, t['baskets']) if 'source_count' in row else row
            height = 26
            for j, (key, _, width, kind) in enumerate(columns):
                value = record[key]
                if kind in ('text', 'code') and value:
                    width_chars = int(width * .75) - 3
                    if len(value) > width_chars:
                        height = max(height, 16 * len(wrap(value, width_chars)) + 8)
                cell(ws, i, j, value, kind, field=key)
            ws.set_row(i, min(height, 400))

    main = sheet('Обзор', 'Анализ корзины и допродажи     /     ' + report['org'], 16, NAVY)
    main.set_column(0, 15, 10)
    main.freeze_panes(2, 0)
    put(main, 1, 0, f"Продажи с {_date(report['start'])} по {as_of}       /       "
        f"Дней для отбора активных клиентов — {p['lookback']}       /       "
        f"Предложений на клиента — до {p['limit']}", note, span=16)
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

    cards(3, [('Корзин после возвратов', t['baskets'], 'count', NAVY),
              ('Связок товаров', t['rules'], 'count', BLUE),
              ('Клиентов с предложением', t['clients'], 'count', TEAL),
              ('Всего предложений', t['offers'], 'count', TEAL)])
    if t['offers']:
        intro = ('Берём товары из последнего дня покупок клиента. К ним подбираем дополнения, которые другие '
                 'клиенты часто берут вместе с ними. Уже купленные позиции исключаем.')
    elif t['rules']:
        intro = ('Связки есть, но для активных клиентов нет новых подходящих товаров. '
                 'Проверьте дату последней покупки, ассортимент и глубину истории.')
    else:
        intro = ('Связки не прошли отбор. Проверьте период, полноту заказов и пороги на листе «Методика». '
                 'Возможно, в выборке мало совместных покупок.')
    main.set_row(5, 33)
    put(main, 5, 0, intro, note, span=16)
    for i in range(8, 15):
        main.set_row(i, 28 if i < 14 else 37)

    # Align examples and chart categories. The full list remains filterable by client.
    examples = {}
    for offer in report['offers']:
        examples.setdefault((offer['source'], offer['target']), offer)
    leads = []
    for rule in report['rules']:
        key = (rule['source'], rule['target'])
        if examples and key not in examples:
            continue
        leads.append(_rates(examples.get(key, rule), t['baskets']))
        if len(leads) == 5:
            break
    if leads:
        caption = 'Примеры предложений' if examples else 'Какие товары покупали вместе'
        put(main, 7, 0, '01     /     ' + caption, section, span=8)
        put(main, 7, 8, '02     /     Как часто покупают Б, по номерам слева', section, span=8)
        other = 'Клиент' if examples else 'Заказов вместе'
        for j, label, span in ((0, '№', 1), (1, other, 2), (3, 'Купили · А', 2), (5, 'Дополнение · Б', 3)):
            put(main, 8, j, label, heads[NAVY], span=span)
        for i, row in enumerate(leads, 9):
            put(main, i, 0, i - 8, positive, 'count')
            if examples:
                cell(main, i, 1, _short(row['name'], 22), 'short', 2)
            else:
                cell(main, i, 1, row['orders'], 'count', 2)
            cell(main, i, 3, _short(row['source_name'], 22), 'short', 2)
            cell(main, i, 5, _short(row['target_name'], 32), 'short', 3)
            cell(main, i, 16, '№ ' + str(i - 8), 'text')
            cell(main, i, 17, row['confidence_pct'], 'pct')
            cell(main, i, 18, row['base_pct'], 'pct')
        chart = book.add_chart({'type': 'column'})
        for col, caption, color in ((17, 'В корзинах с А', TEAL), (18, 'Во всех корзинах', BLUE)):
            chart.add_series({'name': caption, 'categories': ['Обзор', 9, 16, 8 + len(leads), 16],
                              'values': ['Обзор', 9, col, 8 + len(leads), col], 'fill': {'color': color},
                              'border': {'none': True}, 'gap': 85})
        main.set_column(16, 18, 22, None, {'hidden': True})
        chart.show_hidden_data()
        chart.set_x_axis({'major_tick_mark': 'none', 'num_font': {'size': 10, 'color': INK}})
        chart.set_y_axis({'min': 0, 'max': 1, 'major_unit': .25, 'num_format': '0%',
                          'num_font': {'size': 9, 'color': MUTED},
                          'major_gridlines': {'visible': True, 'line': {'color': '#DFE8F0'}}})
        chart.set_legend({'position': 'bottom', 'font': {'size': 10, 'color': INK}})
        chart.set_chartarea({'border': {'none': True}})
        chart.set_size({'width': 575, 'height': 215})
        main.insert_chart('I9', chart, {'x_offset': 8, 'y_offset': 4})
        guide = ('По одному примеру на связку. Коды клиентов, артикулы и заказы есть на листе «Предложения».'
                 if examples else 'Чтобы увидеть артикулы и число покупателей каждой пары, откройте лист «Связки».')
        put(main, 14, 0, guide, note, span=8)
        put(main, 14, 8, 'Доли посчитаны по корзинам. Разница показывает связь между товарами. '
            'Она не измеряет эффект предложения.', note, span=8)
    else:
        put(main, 7, 0, '01     /     Состав заказов', section, span=8)
        put(main, 7, 8, '02     /     Условия отбора связок', section, span=8)
        for i, (label, value, param, threshold, kind) in enumerate([
                ('Корзины с одним артикулом', t['singles'], 'Заказов с парой, от', p['min_orders'], 'count'),
                ('Корзины с несколькими артикулами', t['baskets'] - t['singles'],
                 'Покупателей пары, от', p['min_buyers'], 'count'),
                ('Полностью возвращённые заказы', t['empty'], 'Доля Б в корзинах с А, от',
                 Decimal(p['min_confidence']) / 100, 'pct'),
                ('Разных пар до отбора', t['pairs'], 'Коэффициент связи, от', p['min_lift'], 'lift')], 9):
            cell(main, i, 0, label, 'text', 6)
            cell(main, i, 6, value, 'count', 2)
            cell(main, i, 8, param, 'text', 6)
            cell(main, i, 14, threshold, kind, 2)
        put(main, 14, 0, 'Проверьте, что все позиции одного заказа имеют общий номер.', note, span=8)
        put(main, 14, 8, 'Товар Б должен встречаться с А чаще, чем во всех заказах в среднем.', note, span=8)

    put(main, 16, 0, '03     /     Что клиенты купили после расчёта     /     ' + interval,
        section, span=16)
    n = v['offers']
    rate = Decimal(v['hits']) / n if n else None
    base = Decimal(v['baseline_hits']) / n if n else None
    delta = Decimal(100) * (v['hits'] - v['baseline_hits']) / n if n else None
    cards(17, [('Предложений в проверке', n, 'count', NAVY),
               ('Совпало по связкам', rate, 'pct', TEAL),
               ('Совпало по популярности', base, 'pct', BLUE),
               ('Разница, п. п.', delta, 'pp', RUST if n and delta < 0 else NAVY)])
    if n:
        note_check = (f"Клиентов с подсказками на {_date(v['cut'])} — {v['clients']}. "
                      f"Совпадений по связкам — {v['hits']} из {n}, по популярности — {v['baseline_hits']} из {n}. "
                      "Одного периода мало для вывода об эффективности.")
    else:
        note_check = (f"На {_date(v['cut'])} не было подходящих предложений. "
                      "Сравнить методы за этот период нельзя. Проверьте глубину истории.")
    main.set_row(19, 32)
    put(main, 19, 0, note_check, note, span=16)
    put(main, 21, 0, '04     /     Что проверить перед предложением', section, span=16)
    amount = f"{t['typical_total']:,.2f}".replace(',', ' ').replace('.', ',')
    scenario = (f"Если каждое предложение принять один раз на типичную сумму, получится {amount} ₽. "
                "Это условный сценарий. Спрос и прибыль оценивайте отдельно." if t['offers']
                else 'Для оценки суммы нужны предложения, которые прошли отбор.')
    for i, line in enumerate([
        f"Клиентов с покупками — {t['customers']}, активных — {t['active']}. "
        f"Артикулов — {t['products']}. Пар до отбора — {t['pairs']}. Направления А → Б и Б → А оцениваем отдельно.",
        scenario,
        'Сверьте совместимость товаров, наличие, актуальную цену и маржу. '
        'Проверьте новые заказы после даты среза. Ограничения указаны на листе «Методика».'
    ], 22):
        main.set_row(i, 28)
        put(main, i, 0, line, note, span=16)
    main.print_area(0, 0, 24, 15)

    client = [('code', 'Код клиента', 17, 'code'), ('name', 'Клиент', 26, 'text')]
    rank = ('rank', 'Место', 11, 'count')
    source = [('source', 'Артикул А', 17, 'code'), ('source_name', 'Купили · А', 28, 'text')]
    target = [('target', 'Артикул Б', 17, 'code'), ('target_name', 'Дополнение · Б', 28, 'text')]
    counts = [('orders', 'Заказов с А и Б', 14, 'count'), ('buyers', 'Клиентов с парой', 14, 'count')]
    rates = [('confidence_pct', 'Доля Б среди заказов с А', 16, 'pct'),
             ('base_pct', 'Доля Б во всех заказах', 16, 'pct'),
             ('gain_pp', 'Разница, п. п.', 14, 'pp'), ('lift', 'Коэффициент связи', 17, 'lift')]
    price = ('typical', 'Медиана суммы за Б в паре, ₽', 22, 'money')
    grid('Предложения', [
        *client, ('manager', 'Менеджер', 22, 'text'), rank, *target, *source,
        ('last', 'Последняя покупка', 16, 'date'), ('order', 'Заказ с А', 18, 'code'), price,
        *counts, *rates
    ], report['offers'], 'Отфильтруйте строки по менеджеру. Место 1 — первое предложение для клиента. '
       'Учитываем товары из последнего дня покупок. Предыдущие покупки дополнения исключены, включая возвраты.', TEAL)
    grid('Связки', [
        *source, *target, *counts, ('source_count', 'Заказов с А', 14, 'count'),
        ('target_count', 'Заказов с Б', 14, 'count'), ('support_pct', 'Доля пары во всех заказах', 17, 'pct'),
        *rates, price
    ], report['rules'], 'Сравните, как часто товар Б попадает в корзину с товаром А и как часто его покупают вообще. '
       'Помимо разницы долей проверьте, сколько клиентов брали пару. В расчёте все непустые заказы.')
    grid('Проверка', [
        *client, rank, ('target', 'Артикул по связке', 18, 'code'),
        ('target_name', 'По связке', 32, 'text'), ('outcome', 'Итог по связке', 23, 'text'),
        ('baseline', 'Артикул по популярности', 20, 'code'), ('baseline_name', 'По популярности', 32, 'text'),
        ('baseline_outcome', 'Итог по популярности', 23, 'text')
    ], report['checks'], f"Рекомендации на {_date(v['cut'])}. «Куплен» означает, что клиент купил указанный товар "
       "в проверяемом периоде и не вернул его полностью к концу периода. Учитываем и клиентов без новых заказов.", RUST)

    net = f"{t['net']:,.2f}".replace(',', ' ').replace('.', ',')
    threshold = str(p['min_confidence']).replace('.', ',')
    minimum = str(p['min_lift']).replace('.', ',')
    steps = [
        ('Источник', f"Продажи с {_date(report['start'])} по {as_of}. Строк учтено — {report['rows']}, "
         f"позже среза — {report['skipped']}. Сумма за вычетом возвратов — {net} ₽."),
        ('Корзины', 'Один номер заказа образует одну корзину. Вычитаем известные к срезу возвраты из исходных '
         'продаж. Один артикул считаем один раз, даже если он встречается в нескольких строках.'),
        ('Охват', f"Непустых заказов — {t['baskets']}, в том числе с одним артикулом — {t['singles']}. "
         f"Полностью возвращённых заказов — {t['empty']}. Для расчёта частот берём все непустые заказы."),
        ('Пара', 'А — исходный товар, Б — дополнение. Считаем заказы с обоими товарами и разных клиентов, '
         'купивших такую пару. Доля пары равна числу заказов с А и Б, делённому на число всех непустых заказов.'),
        ('Частота', 'Заказы с парой делим на заказы с А. Получаем долю Б среди корзин с А. '
         'Для сравнения рассчитываем обычную долю Б по всем непустым заказам.'),
        ('Сила связи', 'Разность двух долей выражаем в процентных пунктах. Отношение первой доли ко второй '
         'показывает, во сколько раз чаще Б встречается в заказах с А. Учитываем только отношения выше единицы.'),
        ('Отбор', f"Совместных заказов — от {p['min_orders']}. Покупателей пары — от {p['min_buyers']}. "
         f"Доля Б в заказах с А — от {threshold} %. Коэффициент связи — от {minimum}. "
         "Пороги применяются до округления."),
        ('Приоритет', 'Сначала идут связки с большей разницей долей. При равенстве берём пару с большим числом '
         'совместных заказов, затем сортируем по артикулам А и Б.'),
        ('Клиенты', f"Берём покупателей за последние {p['lookback']} дн. с учётом даты среза. "
         "Ищем товары А во всех заказах последнего дня покупок. Если в этот день несколько заказов, "
         "берём менеджера последнего заказа по текстовой сортировке номеров."),
        ('Дополнения', f"Лимит дополнений на одного клиента — {p['limit']}. Если есть несколько оснований "
         "для одного Б, показываем первое. Исключаем товары, которые клиент уже покупал за всю доступную историю, "
         "в том числе полностью возвращённые."),
        ('Сумма', 'Типичная сумма — медиана стоимости товара Б за вычетом возвратов в заказах с парой. '
         'В сценарии складываем такие суммы по всем предложениям. Количество покупок и фактическая цена неизвестны.'),
        ('Проверка', f"Восстановили данные на {_date(v['cut'])}. Активных клиентов — {v['active']}, "
         f"с предложениями — {v['clients']}. Сравнили с покупками за следующие {p['horizon']} дн. "
         f"({interval}). Более поздние операции не участвовали в выборе рекомендаций."),
        ('Популярность', 'Для сравнения каждому клиенту подобрали столько же ранее не купленных товаров '
         'с наибольшим числом заказов. При равенстве частот выбирали по артикулу.'),
        ('Совпадения', 'Для каждого метода считаем, какую часть предложенных позиций клиент купил в периоде. '
         'Каждый артикул у клиента учитываем один раз. Если покупок не было, совпадений нет. '
         'Разница равна доле по связкам минус доля по популярности.'),
        ('Направление', 'Проверьте, уместно ли предложение. К дрели логично предложить набор свёрл. '
         'Если клиент взял свёрла, дрель у него уже может быть. Перед обратным предложением уточните потребность.'),
        ('Ограничения', 'Учитывайте сезонность, комплекты, акции и неполную историю. Совместные покупки '
         'не доказывают, что предложение даст дополнительную выручку. Сравните результат с контрольной группой.')
    ]
    steps.extend(('К проверке', warning) for warning in report['warnings'])
    grid('Методика', [('label', 'Показатель', 25, 'text'), ('info', 'Как читать расчёт', 112, 'text')],
         [{'label': label, 'info': info} for label, info in steps],
         'Доли показаны до двух знаков. Расчёт использует исходные количества. '
         'Прочерк означает, что для показателя нет данных.', NAVY)
