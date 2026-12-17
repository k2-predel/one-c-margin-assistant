"""Static procurement workbook. All calculations come from the local analysis."""
from datetime import date
from decimal import Decimal
from io import BytesIO
from pathlib import Path
from textwrap import wrap

NAVY, BLUE, CORAL = '#102439', '#245F96', '#FF8660'
INK, MUTED, PAPER = '#142E43', '#415D75', '#EFF4F9'
MONEY = '#,##0.00'
BADGES = {
    'Сверх договора': ('#FFE8DF', '#913515'),
    'В рамках договора': ('#DDF4EE', '#116456'),
    'Дороже аналогов': ('#DCEBFF', '#214D83'),
    'В пределах порога': ('#E9F3F5', '#235861'),
    'Проверить договор': ('#FFF0D3', '#794805'),
    'Мало данных': ('#F0EDF9', '#574684'),
}


def export_xlsx(path, report):
    """No writes to the original file, including if the output appears during render."""
    path = Path(path)
    if path.suffix.lower() != '.xlsx':
        raise ValueError('Для отчёта укажите расширение .xlsx.')
    if path.exists():
        raise ValueError('Отчёт уже существует. Выберите новое имя.')
    try:
        import xlsxwriter
    except ImportError as exc:
        raise ValueError('Для записи XLSX нужен XlsxWriter. Можно выполнить анализ без --xlsx.') from exc
    options = {'in_memory': True, 'strings_to_urls': False, 'strings_to_formulas': False}
    with BytesIO() as data:
        with xlsxwriter.Workbook(data, options) as book:
            _render(book, report)
        with path.open('xb') as stream:
            stream.write(data.getbuffer())


def _num(value, percent=False):
    if value is None:
        return None
    n = Decimal(value)
    if not n.is_finite() or len(n.normalize().as_tuple().digits) > 15:
        raise ValueError('Значение превышает точность Excel. Выполните анализ без --xlsx.')
    return float(n / 100 if percent else n)


def _height(value, width):
    return 15 * max(1, len(wrap(str(value), int(width * .82) - 3))) + 7


def _render(book, report):
    total = report['totals']
    period = ' — '.join(date.fromisoformat(report[k]).strftime('%d.%m.%Y') for k in ('start', 'end'))
    book.set_properties({'title': 'Сверка закупок за ' + period, 'author': 'Drandidis-AI'})

    def style(**attrs):
        return book.add_format({'font_name': 'Calibri', 'font_size': 11, 'valign': 'vcenter',
                                'font_color': INK, **attrs})

    banner = style(bg_color=NAVY, font_color='white', font_size=18, bold=True, indent=1)
    info = style(bg_color=PAPER, font_color=MUTED, text_wrap=True, indent=1)
    section = style(bg_color=BLUE, font_color='white', bold=True, indent=1)
    contract = style(bg_color=CORAL, font_color=NAVY, bold=True, indent=1)
    header = style(bg_color=NAVY, font_color='white', font_size=10, bold=True, align='center', text_wrap=True)
    badges = {k: style(bg_color=bg, font_color=fg, bold=True, align='center', text_wrap=True)
              for k, (bg, fg) in BADGES.items()}
    formats = {}
    for band, bg in enumerate(('white', PAPER)):
        for kind, mask in [('money', MONEY), ('count', '#,##0'), ('date', 'dd.mm.yyyy'),
                           ('qty', '#,##0.000###'), ('price', '#,##0.00####'),
                           ('pct', '+0.00####%;-0.00####%;0.00%'), ('text', None)]:
            opts = dict(align='right', shrink=True, num_format=mask) if mask else dict(align='left', text_wrap=True)
            formats[band, kind] = style(bg_color=bg, indent=1, **opts)

    def sheet(name, title, width, color):
        ws = book.add_worksheet(name)
        ws.set_tab_color(color)
        ws.hide_gridlines(2)
        ws.set_zoom(85)
        ws.set_landscape()
        ws.set_paper(9)
        ws.set_margins(.25, .25, .4, .45)
        ws.fit_to_pages(1, 1 if name == 'Обзор' else 0)
        ws.set_footer('&LDrandidis-AI   /   Закупки&R&P / &N')
        ws.set_default_row(24)
        ws.set_row(0, 40)
        ws.merge_range(0, 0, 0, width - 1, title + '     /     ' + period, banner)
        return ws

    def grid(name, title, hint, columns, records, freeze, color):
        if len(records) > 1048573:
            raise ValueError(f'Лист «{name}» превышает лимит строк Excel. Сократите период анализа.')
        ws = sheet(name, title, len(columns), color)
        end = len(columns) - 1
        ws.merge_range(1, 0, 1, end, hint, info)
        ws.set_row(1, 34)
        ws.set_row(2, 43)
        ws.freeze_panes(3, freeze)
        ws.repeat_rows(0, 2)
        for j, (_, label, width, _) in enumerate(columns):
            ws.set_column(j, j, width)
            ws.write_string(2, j, label, header)
        if not records:
            ws.merge_range(3, 0, 3, end, 'Для этого периода нет строк сравнения.', info)
            return ws
        ws.autofilter(2, 0, len(records) + 2, end)
        for i, record in enumerate(records, 3):
            height = 24
            for j, (key, _, width, kind) in enumerate(columns):
                value = record.get(key)
                fmt = formats[i % 2, kind]
                if value is None or value == '':
                    ws.write_blank(i, j, None, fmt)
                elif kind == 'text':
                    text = str(value)
                    if key == 'status':
                        fmt = badges.get(text, fmt)
                    if len(text) > width * .82 - 3:
                        height = max(height, _height(text, width))
                    if ws.write_string(i, j, text, fmt) < 0:
                        raise ValueError('Текст превышает допустимую длину ячейки Excel.')
                elif kind == 'date':
                    ws.write_datetime(i, j, date.fromisoformat(value), fmt)
                else:
                    if kind == 'qty' and Decimal(value) % 1 == 0:
                        fmt = formats[i % 2, 'count']
                    ws.write_number(i, j, _num(value, kind == 'pct'), fmt)
            if height > 24:
                ws.set_row(i, min(400, height))
        return ws

    cover = sheet('Обзор', 'Анализ закупок', 12, CORAL)
    cover.set_column('A:L', 13)
    cover.set_row(1, 28)
    pct = str(report['threshold_pct']).replace('.', ',')
    cover.merge_range('A2:L2',
        f"Без НДС     •     Позиций — {total['positions']}     •     Поставщиков — {len(report['suppliers'])}"
        f"     •     Для сравнения — {report['lookback_days']} дн., от {report['min_suppliers']} поставщиков"
        f"     •     Порог для аналогов — {pct} %", info)
    cover.set_row(2, 9)
    cover.set_row(4, 35)
    cover.set_row(5, 9)
    for col, key, label, bg, fg in [
        (0, 'spend', 'Закупки с учтённой доставкой, ₽', NAVY, 'white'),
        (3, 'contract_gap', 'Сверх договора, ₽', CORAL, NAVY),
        (6, 'peer_gap', 'Для переговоров, ₽', '#DCEBFF', '#214D83'),
        (9, 'unchecked', 'Без сравнения, поз.', PAPER, NAVY),
    ]:
        opts = dict(bg_color=bg, font_color=fg, bold=True, align='center', shrink=True)
        cover.merge_range(3, col, 3, col + 2, label, style(**opts))
        cover.merge_range(4, col, 4, col + 2, _num(total[key]),
                          style(font_size=18, num_format='#,##0' if key == 'unchecked' else MONEY, **opts))

    cover.merge_range('A7:F7', 'Два основания для проверки цены', section)
    cover.merge_range('A8:B8', 'Сравнение', header)
    cover.write_string('C8', 'Проверено', header)
    cover.write_string('D8', 'Выделено', header)
    cover.merge_range('E8:F8', 'Отклонение, ₽', header)
    for i, (label, base) in enumerate([('Договор', 'contract'), ('Аналоги', 'peer')], 8):
        cover.merge_range(i, 0, i, 1, label, formats[i % 2, 'text'])
        cover.write_number(i, 2, _num(total[base + '_count']), formats[i % 2, 'count'])
        cover.write_number(i, 3, _num(total[base + '_flags']), formats[i % 2, 'count'])
        cover.merge_range(i, 4, i, 5, _num(total[base + '_gap']), formats[i % 2, 'money'])

    cover.set_row(10, 10)
    cover.set_row(11, 38)
    cover.set_row(12, 38)
    cover.merge_range('A12:F12', 'Сверьте цену товара без отдельной доставки с договором на дату документа.', info)
    cover.merge_range('A13:F13', 'Разницу с медианой цен с доставкой используйте для переговоров. Суммы двух проверок не складывайте.', info)
    cover.set_row(13, 10)
    chart = book.add_chart({'type': 'bar'})
    chart.add_series({
        'name': 'Отклонение, ₽', 'categories': ['Обзор', 8, 0, 9, 0], 'values': ['Обзор', 8, 4, 9, 4],
        'points': [{'fill': {'color': c}} for c in (CORAL, BLUE)], 'border': {'none': True}, 'gap': 90,
    })
    chart.set_title({'name': 'Отклонение по каждому основанию, ₽', 'name_font': {'size': 12, 'color': NAVY}})
    chart.set_legend({'none': True})
    chart.set_chartarea({'border': {'none': True}})
    chart.set_y_axis({'reverse': True, 'label_position': 'low', 'num_font': {'size': 10}})
    chart.set_x_axis({'min': 0, 'num_format': '#,##0.00', 'num_font': {'size': 9},
                      'major_gridlines': {'visible': True, 'line': {'color': '#DFE8F0'}}})
    chart.set_size({'width': 550, 'height': 230})
    cover.insert_chart('G7', chart)

    def highlights(start, key, title, fmt):
        cover.merge_range(start, 0, start, 11, title, fmt)
        for left, right, label in [(0, 1, 'Документ'), (2, 4, 'Поставщик'), (5, 8, 'Товар'),
                                   (9, 9, 'Строка'), (10, 11, 'Разница, ₽')]:
            if left == right:
                cover.write_string(start + 1, left, label, header)
            else:
                cover.merge_range(start + 1, left, start + 1, right, label, header)
        rows = sorted((r for r in report['rows'] if Decimal(r[key] or 0) > 0),
                      key=lambda r: Decimal(r[key]), reverse=True)[:3]
        if not rows:
            cover.merge_range(start + 2, 0, start + 2, 11, 'Нет выделенных позиций по этому основанию.', info)
        for i, row in enumerate(rows, start + 2):
            height = 26
            for left, right, field in [(0, 1, 'doc'), (2, 4, 'supplier'), (5, 8, 'item')]:
                text = str(row[field])
                text_fmt = formats[i % 2, 'text']
                cover.merge_range(i, left, i, right, '', text_fmt)
                cover.write_string(i, left, text, text_fmt)
                height = max(height, _height(text, (right - left + 1) * 13))
            cover.set_row(i, min(height, 75))
            cover.write_number(i, 9, _num(row['line']), formats[i % 2, 'count'])
            cover.merge_range(i, 10, i, 11, _num(row[key]), formats[i % 2, 'money'])
        end = start + 2 + max(1, len(rows))
        cover.set_row(end, 9)
        return end + 1

    pos = highlights(14, 'contract_gap', 'Сверить с договором   /   До трёх крупнейших расхождений', contract)
    pos = highlights(pos, 'peer_gap', 'Обсудить с поставщиками   /   До трёх крупнейших отклонений от аналогов', section)
    missing = sum(r['freight'] is None for r in report['rows'])
    incomplete = sum(r['status'] == 'Проверить договор' for r in report['rows'])
    earliest = date.fromisoformat(report['history_start']).strftime('%d.%m.%Y')
    for i, note in enumerate([
        f'Первая закупка в файле — {earliest}. Проверьте полноту истории до начала периода. Цены сравниваются только с предыдущими днями.',
        f'Требуют сверки договора — {incomplete} поз. Без данных о доставке — {missing} поз. Для них в закупках учтён только товар.',
        'Сверьте исходные строки на листе «Закупки». Цены других поставщиков показаны на листе «Сравнения». Фильтры не меняют сводку.',
        'Отклонения требуют проверки документов. Они не подтверждают оплату, долг поставщика или будущую экономию.',
    ], pos):
        cover.set_row(i, 29)
        cover.merge_range(i, 0, i, 11, note, info)
    cover.freeze_panes(2, 0)
    cover.print_area(0, 0, pos + 3, 11)

    doc = ('doc', 'Документ', 19, 'text')
    vendor = ('supplier', 'Поставщик', 28, 'text')
    sku = ('sku', 'Артикул', 17, 'text')
    line = ('line', 'Строка файла', 13, 'count')
    spend = ('spend', 'С доставкой по данным файла, ₽', 23, 'money')
    gap = ('contract_gap', 'Сверх договора, ₽', 20, 'money')
    peer = ('peer_gap', 'Для переговоров, ₽', 21, 'money')
    purchases = grid('Закупки', 'Проверка закупочных цен',
        'Цены без НДС. Договор проверяется по цене товара, аналоги учитывают доставку. Порог проверяется до округления процента.',
        [doc, vendor, sku, ('item', 'Номенклатура', 31, 'text'), ('status', 'Результат', 24, 'text'),
         gap, peer, ('delta_pct', 'Разница, %', 15, 'pct'), ('unit_price', 'Цена за ед., ₽', 20, 'price'),
         ('benchmark', 'Ориентир за ед., ₽', 20, 'price'), ('reason', 'Основание', 47, 'text'),
         line, ('date', 'Дата', 17, 'date'), ('qty', 'Количество', 16, 'qty'), ('unit', 'Ед.', 10, 'text'),
         ('amount', 'Товар, ₽', 20, 'money'), ('freight', 'Доставка, ₽', 19, 'money'), spend,
         ('contract', 'Договор', 20, 'text'), ('contract_price', 'По договору за ед., ₽', 20, 'price'),
         ('valid_from', 'Действует с', 17, 'date'), ('valid_to', 'Действует по', 17, 'date'),
         ('location', 'Место поставки', 26, 'text'), ('terms', 'Условия', 32, 'text'),
         ('peer_suppliers', 'Других поставщиков', 17, 'count'),
         ('benchmark_amount', 'Ориентир за партию, ₽', 22, 'money')], report['rows'], 3, BLUE)
    purchases.set_paper(8)
    purchases.fit_to_pages(2, 0)
    purchases.repeat_columns(0, 2)
    grid('Поставщики', 'Результаты по поставщикам',
         'Суммы приведены без НДС. Договорные расхождения и оценка для переговоров показаны раздельно.',
         [vendor, ('positions', 'Позиций', 13, 'count'), spend,
          ('contract_count', 'Сверено по договору', 16, 'count'),
          ('contract_flags', 'Выше договора', 16, 'count'), gap,
          ('peer_count', 'Сверено по аналогам', 16, 'count'),
          ('peer_flags', 'Достигли порога', 16, 'count'), peer, ('unchecked', 'Без сравнения', 16, 'count')],
         report['suppliers'], 1, NAVY)
    grid('Сравнения', 'Источники цен других поставщиков',
         'Найдите строку файла с листа «Закупки» в первом столбце. У каждого поставщика цены последних поставок за один день усредняются до расчёта медианы.',
         [line, doc, sku, vendor, ('ref_supplier', 'Другой поставщик', 28, 'text'),
          ('ref_price', 'Цена за ед. с доставкой, ₽', 20, 'price'),
          ('ref_qty', 'Количество', 16, 'qty'), ('ref_date', 'Дата аналога', 17, 'date'),
          ('ref_doc', 'Документ аналога', 22, 'text'), ('ref_line', 'Строка аналога', 16, 'count'),
          ('ref_spend', 'Партия с доставкой, ₽', 21, 'money')],
         report['references'], 2, '#239D8E')
