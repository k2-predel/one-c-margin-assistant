"""Static Excel report for a single customer profitability analysis."""
from datetime import date
from decimal import Decimal
from math import isfinite
from textwrap import wrap


NAVY, BLUE, TEAL, CORAL = '#102439', '#245F96', '#137566', '#FF8660'
INK, MUTED, PAPER = '#142E43', '#415D75', '#EFF4F9'
PATTERN = {
    'amount': '#,##0.00;[Red](#,##0.00);0.00',
    'ratio': '0.00%;[Red](0.00%);0.00%',
    'count': '#,##0',
    'date': 'dd.mm.yyyy',
}


def _number(value, kind):
    n = Decimal(value)
    if not n.is_finite() or (kind != 'ratio' and len(n.normalize().as_tuple().digits) > 15):
        raise ValueError('Число превышает точность Excel. Выполните расчёт без --xlsx.')
    if not isfinite(float(n)):
        raise ValueError('Слишком большое значение для Excel.')
    return float(n)


def write_workbook(target, report):
    """Write to an open binary stream. No file links, executable fields or temporary files."""
    try:
        import xlsxwriter
    except ImportError as exc:
        raise ValueError('Для отчёта Excel нужен XlsxWriter. Можно выполнить расчёт без --xlsx.') from exc
    options = {'in_memory': True, 'strings_to_urls': False, 'strings_to_formulas': False}
    with xlsxwriter.Workbook(target, options) as book:
        _render(book, report)


def _render(book, report):
    period = ' – '.join(date.fromisoformat(report[k]).strftime('%d.%m.%Y') for k in ('start', 'end'))
    totals = report['totals']
    company = report['company']
    customers = report['customers']
    comparable = sorted((c for c in customers if c['comparable'] and c['contribution'] is not None),
                        key=lambda c: (-c['contribution'], c['customer']))
    selected = comparable if len(comparable) <= 6 else comparable[:3] + comparable[-3:]
    book.set_properties({'title': 'Рентабельность клиентов   /   ' + period, 'author': 'Drandidis-AI'})

    def style(**options):
        return book.add_format({'font_name': 'Calibri', 'font_size': 11, 'font_color': INK,
                                'valign': 'vcenter', **options})

    banner = style(bg_color=NAVY, font_color='white', font_size=18, bold=True, indent=1)
    section = style(bg_color=BLUE, font_color='white', bold=True, indent=1)
    note = style(bg_color=PAPER, font_color=MUTED, text_wrap=True, indent=1)
    head = style(bg_color=NAVY, font_color='white', font_size=10, text_wrap=True, align='center', bold=True)
    review = style(bg_color='#FFF0D3', font_color='#784706', align='center', shrink=True, bold=True)
    fmt = {}
    for i, color in enumerate(('white', PAPER)):
        fmt[i, 'text'] = style(bg_color=color, align='left', indent=1, text_wrap=True)
        for kind, pattern in PATTERN.items():
            fmt[i, kind] = style(bg_color=color, align='right', shrink=True, indent=1, num_format=pattern)
    loss = style(bg_color='#FFE7DE', font_color='#953614', align='right', shrink=True,
                 indent=1, num_format=PATTERN['amount'], bold=True)

    def sheet(name, title, width, color):
        ws = book.add_worksheet(name)
        ws.hide_gridlines(2)
        ws.set_zoom(85)
        ws.set_tab_color(color)
        ws.set_landscape()
        ws.set_paper(9 if width <= 12 else 8)
        ws.fit_to_pages(1, 1 if name == 'Обзор' else 0)
        ws.set_margins(.25, .25, .4, .45)
        ws.set_footer('&LDrandidis-AI   /   Рентабельность клиентов&R&P / &N')
        ws.set_default_row(24)
        ws.set_row(0, 40)
        ws.merge_range(0, 0, 0, width - 1, title + '     /     ' + period, banner)
        return ws

    def put(ws, i, j, row, key, width, kind, span=1):
        value = row[key]
        form = fmt[i % 2, kind]
        if key == 'comparable':
            value = 'Да' if value else 'Нет'
        if value is None:
            kind = 'text'
            if key in ('margin', 'gap', 'breakeven') or (key == 'discount' and row.get('operation', 'Продажа') != 'Продажа'):
                value = '—'
                form = fmt[i % 2, 'text']
            else:
                value = 'Нет данных'
                form = review
        elif key == 'contribution' and value < 0:
            form = loss
        if span > 1:
            ws.merge_range(i, j, i, j + span - 1, '', form)
        if value == '':
            ws.write_blank(i, j, None, form)
        elif kind == 'date':
            ws.write_datetime(i, j, date.fromisoformat(value), form)
        elif kind == 'text':
            text = str(value)
            if ws.write_string(i, j, text, form) < 0:
                raise ValueError('Слишком длинное значение в ячейке Excel.')
            if len(text) > width * .8 - 3:
                return min(400, 15 * len(wrap(text, int(width * .8) - 3)) + 7)
        else:
            ws.write_number(i, j, _number(value, kind), form)
        return 24

    def grid(name, title, hint, columns, records, freeze, color):
        ws = sheet(name, title, len(columns), color)
        last = len(columns) - 1
        ws.merge_range(1, 0, 1, last, hint, note)
        ws.set_row(1, 38)
        ws.set_row(2, 44)
        ws.freeze_panes(3, freeze)
        ws.repeat_rows(0, 2)
        for j, (_, label, width, _) in enumerate(columns):
            ws.set_column(j, j, width)
            ws.write_string(2, j, label, head)
        if not records:
            ws.merge_range(3, 0, 3, last, 'Для сверки нет отмеченных строк.', note)
            return
        ws.autofilter(2, 0, len(records) + 2, last)
        for i, row in enumerate(records, 3):
            height = max(put(ws, i, j, row, key, width, kind)
                         for j, (key, _, width, kind) in enumerate(columns))
            if height > 24:
                ws.set_row(i, height)

    cover = sheet('Обзор', 'Рентабельность клиентов', 12, CORAL)
    cover.set_column('A:L', 15)
    cover.freeze_panes(2, 0)
    cover.set_row(1, 28 if len(company) <= 48 else 66)
    cover.merge_range('A2:L2', (company + '     •     ' if company else '') +
                      f"Клиентов — {len(customers)}     •     Сопоставимы — {len(comparable)}"
                      f"     •     Документов — {totals['documents']}     •     Суммы в рублях без НДС", note)
    for i in (2, 5, 17):
        cover.set_row(i, 9)
    cover.set_row(4, 35)
    for j, key, title, bg, fg in [
        (0, 'revenue', 'Выручка после возвратов, ₽', NAVY, 'white'),
        (3, 'gross', 'Валовая прибыль, ₽', '#DCEBFF', BLUE),
        (6, 'contribution', 'Вклад клиентов, ₽', CORAL, NAVY),
        (9, 'margin', 'Рентабельность продаж', '#DDF4EE', TEAL),
    ]:
        kind = 'ratio' if key == 'margin' else 'amount'
        opts = dict(bg_color=bg, font_color=fg, bold=True, align='center', shrink=True)
        cover.merge_range(3, j, 3, j + 2, title, style(**opts))
        value = totals[key]
        number = _number(value, kind) if value is not None else ('—' if kind == 'ratio' else 'Нет данных')
        cover.merge_range(4, j, 4, j + 2, number, style(num_format=PATTERN[kind], font_size=17, **opts))

    cover.merge_range('A7:F7', 'Как складывается результат за период', section)
    for i, (key, label) in enumerate([
        ('sales', 'Продажи с учётом скидок'), ('refunds', 'Возвраты покупателям'),
        ('revenue', 'Выручка после возвратов'), ('cost', 'Себестоимость с учётом возвратов'),
        ('gross', 'Валовая прибыль'), ('delivery', 'Доставка'), ('service', 'Обслуживание'),
        ('other', 'Прочие прямые расходы'), ('contribution', 'Вклад до общих расходов'),
        ('discount', 'Справочно • скидки уже учтены в продажах'),
    ], 7):
        cover.merge_range(i, 0, i, 3, label, fmt[i % 2, 'text'])
        put(cover, i, 4, totals, key, 30, 'amount', 2)

    caption = 'Сопоставимые клиенты' if len(comparable) <= 6 else 'Три наибольших и три наименьших вклада'
    cover.merge_range('A19:L19', caption, section)
    summary = [('customer', 'Покупатель', 3, 'text'), ('revenue', 'Выручка, ₽', 2, 'amount'),
               ('contribution', 'Вклад, ₽', 2, 'amount'), ('margin', 'Рентабельность', 2, 'ratio'),
               ('status', 'Результат', 3, 'text')]
    col = 0
    for _, label, span, _ in summary:
        cover.merge_range(19, col, 19, col + span - 1, label, head)
        col += span
    for i, row in enumerate(selected, 20):
        col, height = 0, 24
        for key, _, span, kind in summary:
            height = max(height, put(cover, i, col, row, key, span * 15, kind, span))
            col += span
        cover.set_row(i, height)
    if selected:
        chart = book.add_chart({'type': 'bar'})
        chart.add_series({
            'name': 'Вклад, ₽', 'categories': ['Обзор', 20, 0, 19 + len(selected), 0],
            'values': ['Обзор', 20, 5, 19 + len(selected), 5],
            'points': [{'fill': {'color': TEAL if c['contribution'] >= 0 else '#CF4E29'}} for c in selected],
            'gap': 65, 'border': {'none': True},
        })
        chart.set_title({'name': 'Вклад сопоставимых клиентов, ₽', 'name_font': {'size': 12, 'color': NAVY}})
        chart.set_legend({'none': True})
        chart.set_chartarea({'border': {'none': True}})
        chart.set_y_axis({'reverse': True, 'label_position': 'low', 'num_font': {'size': 10}})
        chart.set_x_axis({'num_format': '#,##0.00', 'num_font': {'size': 9},
                          'major_gridlines': {'visible': True, 'line': {'color': '#DFE8F0'}}})
        chart.set_size({'width': 630, 'height': 338})
        cover.insert_chart('G7', chart)
    else:
        cover.merge_range('G7:L17', 'Для диаграммы нет сопоставимых клиентов. Проверьте первичные документы и полноту затрат.', note)
        cover.merge_range('A21:L21', 'Пояснения по каждому покупателю приведены на листе «Клиенты».', note)

    i = 20 + max(1, len(selected))
    cover.set_row(i, 9)
    cover.merge_range(i + 1, 0, i + 1, 3, 'Цель по рентабельности', section)
    put(cover, i + 1, 4, report, 'target', 30, 'ratio', 2)
    cover.merge_range(i + 1, 6, i + 1, 11, 'Проверка данных по документам', section)
    for j, hint in enumerate([
        f"Строк с неполными затратами — {totals['missing']}. Возвратов без сопоставленной продажи — {totals['unmatched']}. "
        f"Возвратов по продажам прошлых периодов — {totals['prior']}.",
        'Вклад равен валовой прибыли за вычетом доставки, обслуживания и прочих прямых расходов. Общие расходы компании не распределены.',
        'Рентабельность равна вкладу, делённому на выручку после возвратов. При неполных затратах или неположительной выручке процент не рассчитывается.',
        'Итоги охватывают весь период. На диаграмме только сопоставимые клиенты. Чтобы изменить расчёт, обновите исходные данные и создайте отчёт заново.',
    ], i + 2):
        cover.set_row(j, 29)
        cover.merge_range(j, 0, j, 11, hint, note)
    cover.print_area(0, 0, i + 5, 11)

    client = ('customer', 'Покупатель', 29, 'text')
    doc = ('document', 'Документ', 21, 'text')
    line = ('line', 'Строка файла', 14, 'count')
    revenue = ('revenue', 'Выручка, ₽', 21, 'amount')
    contribution = ('contribution', 'Вклад, ₽', 21, 'amount')
    gross = ('gross', 'Валовая прибыль, ₽', 21, 'amount')
    cost = ('cost', 'Себестоимость, ₽', 21, 'amount')
    discount = ('discount', 'Учтённая скидка, ₽', 21, 'amount')
    direct = [('delivery', 'Доставка, ₽', 20, 'amount'), ('service', 'Обслуживание, ₽', 20, 'amount'),
              ('other', 'Прочие прямые расходы, ₽', 20, 'amount')]
    grid('Клиенты', 'Результаты по клиентам',
         f"«До нуля» и «До цели» показывают, на сколько нужно уменьшить затраты при той же выручке для выхода в ноль или на уровень {report['target']:.2%}. Не складывайте эти суммы. Процент в таблице округлён.",
         [client, revenue, contribution, ('margin', 'Рентабельность', 18, 'ratio'), ('status', 'Статус', 26, 'text'),
          ('gap', 'До цели, ₽', 21, 'amount'), ('action', 'Что проверить', 48, 'text'),
          ('comparable', 'Для сравнения', 16, 'text'), ('breakeven', 'До нуля, ₽', 21, 'amount'),
          ('sales', 'Продажи после скидок, ₽', 21, 'amount'),
          ('refunds', 'Возвраты, ₽', 21, 'amount'), discount, cost, gross, *direct,
          ('documents', 'Документов', 15, 'count'), ('missing', 'Строк без полных затрат', 17, 'count'),
          ('unmatched', 'Возвратов без продажи', 17, 'count'), ('prior', 'Возвраты по прошлым продажам', 19, 'count')],
         customers, 1, TEAL)
    grid('Документы', 'Документы за период',
         'Выручка и себестоимость возвратов показаны со знаком минус. Скидки уже учтены в продажах. Номер строки относится к исходной выгрузке.',
         [client, doc, ('date', 'Дата', 18, 'date'), ('operation', 'Операция', 18, 'text'), revenue, cost, gross,
          *direct, contribution, discount, ('source', 'Документ продажи', 21, 'text'), ('note', 'Пояснение', 48, 'text'), line],
         report['rows'], 2, BLUE)
    grid('Проверка', 'Что уточнить по документам',
         'Сверьте строки с исходными документами. Несколько замечаний могут относиться к одному документу.',
         [client, doc, ('issue', 'Причина проверки', 44, 'text'), ('action', 'Что уточнить', 52, 'text'), line],
         report['checks'], 1, CORAL)
