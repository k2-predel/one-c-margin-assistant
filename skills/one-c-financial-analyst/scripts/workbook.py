"""Optional, offline Excel adapter. Input workbooks are never executed or modified."""
from __future__ import annotations

import shutil
import tempfile
import zipfile
from datetime import date, datetime
from decimal import Decimal


def read_sheet(path, sheet):
    try:
        import openpyxl
    except ImportError as exc:
        raise ValueError('Для чтения XLSX нужен openpyxl. Можно сохранить лист в CSV.') from exc
    if path.stat().st_size > 10 * 1024**2:
        raise ValueError('Размер книги превышает 10 МиБ.')
    try:
        with zipfile.ZipFile(path) as z:
            if sum(f.file_size for f in z.infolist()) > 64 * 1024**2 or len(z.infolist()) > 2000:
                raise ValueError('Слишком большая распакованная книга. Сохраните лист в CSV.')
            if any(n.lower().endswith('vbaproject.bin') for n in z.namelist()):
                raise ValueError('Используйте книгу без макросов.')
        book = openpyxl.load_workbook(path, read_only=True, data_only=False, keep_links=False)
        try:
            if not sheet and len(book.worksheets) != 1:
                raise ValueError('В книге несколько листов. Укажите --sheet с названием листа.')
            tabs = [s for s in book.worksheets if not sheet or s.title == sheet]
            if len(tabs) != 1:
                raise ValueError('Проверьте название листа.')
            ws = tabs[0]
            if (ws.max_column or 0) > 128 or (ws.max_row or 0) > 50000:
                raise ValueError('Оставьте до 128 столбцов и 50 000 строк с учётом пустых.')
            width = None
            for i, cells in enumerate(ws.iter_rows(), 1):
                if len(cells) > 128 or i > 50000:
                    raise ValueError('Сократите размер листа.')
                values = []
                for c in cells:
                    if c.data_type in ('f', 'e'):
                        raise ValueError(f'Ячейка {c.coordinate}. Сохраните проверенные значения без формул и ошибок.')
                    v = c.value
                    if isinstance(v, datetime):
                        v = v.date()
                    if isinstance(v, date):
                        v = v.isoformat()
                    if isinstance(v, float):
                        v = format(Decimal(str(v)), 'f')
                    values.append(str(v).strip() if v is not None else '')
                if not any(values):
                    continue
                if width is None:
                    width = len(values)
                    while width and not values[width - 1]:
                        width -= 1
                if any(values[width:]):
                    raise ValueError(f'Строка {i}. Есть значения за пределами заголовка.')
                yield i, (values + [''] * width)[:width]
        finally:
            book.close()
    except ValueError:
        raise
    except (OSError, zipfile.BadZipFile, KeyError, TypeError, IndexError, RuntimeError, SyntaxError) as e:
        raise ValueError('Не удалось прочитать XLSX. Проверьте книгу или сохраните плоский лист в CSV.') from e


def write_report(path, report, entries, rows, prior):
    if path.suffix.lower() != '.xlsx':
        raise ValueError('Для отчёта укажите расширение .xlsx.')
    if path.exists():
        raise ValueError('Отчёт уже существует. Выберите новое имя.')
    if sum(abs(r.net)+abs(r.cost) for r in rows + prior) > 999_999_999_999_999:
        raise ValueError('Суммы превышают точность Excel. Запросите отчёт без --xlsx.')
    try:
        import xlsxwriter
    except ImportError as exc:
        raise ValueError('Для отчёта XLSX нужен XlsxWriter. Анализ доступен без --xlsx.') from exc
    # No external links or formulas from input. Assemble before creating the final file.
    with tempfile.SpooledTemporaryFile(max_size=8 * 1024**2) as tmp:
        with xlsxwriter.Workbook(tmp, {'strings_to_urls': False, 'strings_to_formulas': False}) as book:
            render(book, report, entries, rows, prior)
        tmp.seek(0)
        with path.open('xb') as out:
            shutil.copyfileobj(tmp, out)


def render(book, data, entries, rows, prior):
    navy, blue, orange, ink, muted = '#102439', '#225E93', '#FA805B', '#142E43', '#536C81'
    title = {'item':'Товар', 'order':'Заказ', 'doc':'Документ', 'month':'Месяц'}[data['dimension']]
    overview, groups, detail = [book.add_worksheet(n) for n in ('Обзор','Группы','Операции')]
    def fmt(**kw):
        return book.add_format(dict({'font_name':'Calibri','font_size':11,'font_color':ink,
                                     'valign':'vcenter'}, **kw))
    banner = fmt(bg_color=navy, font_color='white', font_size=18, bold=True, indent=1)
    sub = fmt(font_color=muted, bg_color='#EFF4F9', indent=1, text_wrap=True)
    section = fmt(font_color='white', bg_color=blue, bold=True, indent=1)
    hdr = fmt(font_color='white', bg_color=navy, bold=True, text_wrap=True, align='center')
    tag = fmt(font_color=navy, bg_color=orange, bold=True, align='center', text_wrap=True)
    currency = '#,##0.00;[Red](#,##0.00);"-"'
    rate = '0.00%;[Red](0.00%);0.00%'
    points = '+0.00" п. п.";[Red]-0.00" п. п.";0.00" п. п."'
    f = {}
    for j, bg in enumerate(('#FFFFFF','#EFF4F9')):
        for k, pattern in [('s',None), ('m',currency), ('p',rate), ('d',points), ('n','0')]:
            opts = {'bg_color':bg, 'align':'right' if pattern else 'left','indent':1}
            if pattern:
                opts['num_format'] = pattern
            f[j, k] = fmt(**opts)
    for ws, color in zip((overview,groups,detail), (orange,blue,navy)):
        ws.hide_gridlines(2)
        ws.set_tab_color(color)
        ws.set_default_row(21)
        ws.set_landscape()
        ws.fit_to_pages(1, 1 if ws == overview else 0)
        ws.set_margins(.3,.3,.4,.45)
        ws.set_footer('&LDrandidis-AI   /   Анализ 1С&R&P / &N')
        ws.set_zoom(85)
        ws.set_row(0, 39)
    def setup(ws, caption, titles, widths):
        ws.merge_range(0,0,0,len(titles)-1,caption,banner)
        for j, w in enumerate(widths):
            ws.set_column(j,j,w)
            ws.write_string(1,j,titles[j],hdr)
        ws.set_row(1, 34)
        ws.freeze_panes(2,1)
        ws.repeat_rows(0,1)
    setup(detail,'Операции   /   Выручка без НДС и себестоимость, ₽',
          ['Период','Строка файла','Дата','Документ','Заказ','Товар','Операция','Выручка','Себестоимость','Валовая прибыль'],
          [15,11,15,21,21,32,15,20,20,20])
    segments = [('current','Текущий',rows)]
    if prior:
        segments.append(('previous','База',prior))
    line = 2
    for _, label, subset in segments:
        for r in subset:
            for j, value in enumerate([label,r.line,r.day.isoformat(),r.doc,r.order,r.item,
                                       'Продажа' if r.sale else 'Возврат',r.net/100,r.cost/100]):
                detail.write(line,j,value,f[line%2,'n' if j==1 else 'm' if j>6 else 's'])
            detail.write_formula(line,9,f'=ROUND(H{line+1}-I{line+1},2)',f[line%2,'m'],(r.net-r.cost)/100)
            line += 1
    detail.autofilter(1,0,line-1,9)
    heads = [title,'Операций','Выручка, ₽','Себестоимость, ₽','Валовая прибыль, ₽','Маржа']
    widths = [34,12,21,21,22,15]
    if prior:
        heads += ['Прибыль базы, ₽','Изменение прибыли, ₽','Маржа базы','Изменение маржи']
        widths += [22,22,15,18]
    setup(groups, 'Валовая прибыль   /   ' + title + '   ·   срез по выбранным операциям', heads,widths)
    def importance(e):
        return abs(Decimal(e['delta_profit'] if prior else e['current']['gross_profit']))
    ordered = sorted(entries,key=importance,reverse=True)
    def val(stat, k):
        return None if not stat or stat[k] is None else float(stat[k])/(100 if k=='margin_pct' else 1)
    for i,e in enumerate(ordered,2):
        a,b=e['current'],e.get('previous')
        n=i+1
        groups.write_string(i,0,e['key'] or 'Без номера заказа',f[i%2,'s'])
        groups.write(i,1,a['rows'] if a else None,f[i%2,'n'])
        groups.write(i,2,val(a,'revenue'),f[i%2,'m'])
        groups.write(i,3,val(a,'cost'),f[i%2,'m'])
        if a:
            groups.write_formula(i,4,f'=ROUND(C{n}-D{n},2)',f[i%2,'m'],val(a,'gross_profit'))
            if val(a,'margin_pct') is not None:
                groups.write_formula(i,5,f'=E{n}/C{n}',f[i%2,'p'],val(a,'gross_profit')/val(a,'revenue'))
        if prior:
            groups.write(i,6,val(b,'gross_profit'),f[i%2,'m'])
            groups.write_formula(i,7,f'=ROUND(E{n}-G{n},2)',f[i%2,'m'],float(e['delta_profit']))
            if val(b,'margin_pct') is not None:
                groups.write(i,8,val(b,'gross_profit')/val(b,'revenue'),f[i%2,'p'])
            if e['delta_margin_pp'] is not None:
                groups.write_formula(i,9,f'=(F{n}-I{n})*100',f[i%2,'d'],float(e['delta_margin_pp']))
    groups.autofilter(1,0,len(ordered)+1,len(heads)-1)
    groups.conditional_format(2,4,len(ordered)+1,4,{'type':'cell','criteria':'<','value':0,
                                                   'format':fmt(bg_color='#FEE6DE',font_color='#9A3020')})
    o = overview
    o.set_column('A:C',16)
    o.set_column('D:F',22)
    o.merge_range('A1:F1','Продажи и возвраты   /   Валовая прибыль',banner)
    dates=lambda x:' — '.join('.'.join(s.split('-')[::-1]) for s in x['period'])
    info = 'Текущий период   ' + dates(data['current'])
    if prior:
        info += '     •     База   ' + dates(data['previous'])
    o.merge_range('A2:F2', info,sub)
    o.set_row(1,26)
    labels = {'item':'Товар','order':'Заказ','doc':'Документ'}
    flt = '   ·   '.join(labels[k]+' '+v for k,v in data['filters'].items()) or 'Все операции выбранного периода'
    o.merge_range('A3:F3',flt,sub)
    o.set_row(2,28 if len(flt)<100 else 98)
    o.merge_range('A5:C5','Показатель',hdr)
    o.write('D5','База' if prior else 'Без возвратов',hdr)
    o.write('E5','Текущий период',tag)
    o.write('F5','Изменение',hdr)
    o.set_row(4,26)
    a=data['current']
    b=data.get('previous',a['sales_only'])
    for j,(key,label) in enumerate([('revenue','Выручка без НДС, ₽'),('cost','Себестоимость, ₽'),
                                     ('gross_profit','Валовая прибыль, ₽'),('margin_pct','Валовая маржа')]):
        i=5+j
        o.merge_range(i,0,i,2,label,f[i%2,'s'])
        for col,letter,stat,scope in [(3,'D',b,'previous'),(4,'E',a,'current')]:
            amount=val(stat,key)
            cell=f[i%2,'p' if j==3 else 'm']
            if amount is None:
                o.write_string(i,col,'н/д',cell)
                continue
            if j<2:
                c='HI'[j]
                match_column, criterion = ('A','Текущий') if scope == 'current' else (
                    ('A','База') if prior else ('G','Продажа'))
                region = lambda col: f"'Операции'!${col}$3:${col}${line}"
                formula = f'=ROUND(SUMIF({region(match_column)},"{criterion}",{region(c)}),2)'
            elif j==2:
                formula=f'=ROUND({letter}6-{letter}7,2)'
            elif j==3:
                formula=f'={letter}8/{letter}6'
                amount=val(stat,'gross_profit')/val(stat,'revenue')
            o.write_formula(i,col,formula,cell,amount)
        if j<3:
            delta = Decimal(a[key]) - Decimal(b[key])
            o.write_formula(i,5,f'=ROUND(E{i+1}-D{i+1},2)',f[i%2,'m'],float(delta))
        else:
            change=data['change']['margin_pp'] if prior else a['returns_margin_pp']
            if change is not None:
                o.write_formula(i,5,'=(E9-D9)*100',f[i%2,'d'],float(change))
            else:
                o.write_string(i,5,'н/д',f[i%2,'s'])
    o.merge_range('A11:F11','Возвраты в текущем периоде',section)
    for i,(label,k) in enumerate([('Сумма возвратов, ₽','refund_amount'),('Влияние на валовую прибыль, ₽','returns_profit_effect'),
                                   ('Влияние на маржу, п. п.','returns_margin_pp')],11):
        o.merge_range(i,0,i,2,label,f[i%2,'s'])
        o.write(i,3,float(a[k]) if a[k] is not None else 'н/д',f[i%2,'d' if i==13 else 'm'])
    o.merge_range('E12:F14','Сравнение с продажами без возвратов за тот же период. Дата возврата может отличаться от даты продажи.',sub)
    chart = book.add_chart({'type':'bar'})
    end=min(6,len(ordered))+1
    # Keep the ranked selection stable even when readers sort or filter the detail sheets.
    o.set_column(7,9,18,None,{'hidden':True})
    for n,e in enumerate(ordered[:6],2):
        name = e['key'] or 'Без номера заказа'
        o.write_string(n,7,name if len(name)<=25 else name[:22]+'…')
        o.write(n,8,val(e['current'],'gross_profit'))
        if prior:
            o.write(n,9,val(e['previous'],'gross_profit'))
    chart.show_hidden_data()
    for col,name,color in ([(9,'База','#B5CADB')] if prior else []) + [(8,'Текущий период',blue)]:
        chart.add_series({'name':name, 'categories':['Обзор',2,7,end,7], 'values':['Обзор',2,col,end,col],
                          'fill':{'color':color}, 'border':{'none':True}})
    chart.set_title({'name':'Валовая прибыль, ₽   /   '+('Крупнейшие изменения' if prior else 'Крупнейшие суммы по модулю'),
                     'name_font':{'size':12,'color':navy}})
    chart.set_legend({'position':'bottom'} if prior else {'none':True})
    chart.set_x_axis({'num_format':'#,##0.##','major_gridlines':{'visible':True,'line':{'color':'#E5EBF1'}}})
    chart.set_y_axis({'reverse':True,'label_position':'low','num_font':{'size':10}})
    chart.set_chartarea({'border':{'none':True}})
    chart.set_size({'width':768,'height':280})
    o.insert_chart('A16',chart)
    o.merge_range('A27:F27','Как читать отчёт',section)
    notes = ['Рубли без НДС. Маржа равна валовой прибыли, делённой на выручку. При нулевой или отрицательной выручке процент не определён.',
             'На листе «Группы» приведён срез на момент расчёта. На листе «Операции» возвраты показаны со знаком минус. Для нового расчёта заново сформируйте отчёт.']
    if prior:
        notes.append('Пустая группа означает отсутствие операций в выгрузке. При расчёте вклада в разницу прибыли её сумма принята равной нулю.')
    notes += list(dict.fromkeys(note for part in (a,b) for note in part.get('warnings',[]) if not note.startswith('Возвраты учтены')))
    for i,note in enumerate(notes,27):
        o.merge_range(i,0,i,5,note,sub)
        o.set_row(i,34)
    o.freeze_panes(3,0)
