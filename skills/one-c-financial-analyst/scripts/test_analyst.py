"""Run with python scripts/test_analyst.py. Synthetic inputs only."""
from __future__ import annotations

from decimal import Decimal
from importlib.util import find_spec
from pathlib import Path
import sys
import tempfile
import unittest

sys.dont_write_bytecode = True
from analyze import run, read, total

SAMPLE = Path(__file__).resolve().parents[1] / 'sample.csv'
HEADER = SAMPLE.read_text(encoding='utf-8-sig').splitlines()[0]
A = '01.01.2026;А-1;001;Продажа;Деталь;2;120;80'
B = '02.01.2026;Б-2;002;Продажа;Муфта;1;50;55'
R = '03.01.2026;В-3;001;Возврат;Деталь;1;60;40'


class Analysis(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.addCleanup(self.tmp.cleanup)
        self.root = Path(self.tmp.name)
        self.file = self.root / 'Продажи 1С.csv'
        self.book = self.root / 'Отчёт.xlsx'

    def write(self, *rows, header=HEADER, enc='utf-8'):
        self.file.write_text('\n'.join((header,*rows)), encoding=enc)
        return self.file

    def test_reference_scenarios(self):
        for month,profit,rate in [('10','28000.00','28.00'),('11','20000.00','25.00'),('12','24000.00','30.00')]:
            values=run([str(SAMPLE),'--period','2026-'+month])['current']
            self.assertEqual((values['gross_profit'],values['margin_pct']),(profit,rate))

    def test_margin_and_profit_move_oppositely(self):
        r=run([str(SAMPLE),'--period','2026-12','--compare','2026-10'])
        self.assertEqual(r['change']['gross_profit'],'-4000.00')
        self.assertEqual(r['change']['margin_pp'],'2.00')
        self.assertEqual(sum(Decimal(e['delta_profit']) for e in r['all_groups']),-4000)

    def test_order_and_trace(self):
        r=run([str(SAMPLE),'--period','2026-11','--order','З-401','--by','order','--trace'])
        self.assertEqual(r['current']['gross_profit'],'8000.00')
        self.assertEqual([row['line'] for row in r['trace']],[4,6])
        self.assertEqual(r['trace'][-1]['cost'],'-12000.00')

    def test_loss_and_weighted_rate(self):
        r=run([str(self.write(A,B,R)),'--by','order','--top','1'])
        self.assertEqual(r['losses'][0]['key'],'002')
        self.assertEqual(r['losses'][0]['current']['gross_profit'],'-5.00')
        self.assertEqual(r['current']['margin_pct'],'13.64')

    def test_round_once(self):
        row=A.replace(';120;80',';32;31.99')
        self.assertEqual(total(read(self.write(row))).show()['margin_pct'],'0.03')
        self.assertEqual(total(read(self.write(A.replace(';120;80',';8;7.99')))).show()['margin_pct'],'0.13')

    def test_quantity_not_multiplier(self):
        self.assertEqual(total(read(self.write(A))).profit,4000)

    def test_ruble_aliases_preserve_entire_report(self):
        baseline = run([str(self.write(A, B, R)), '--trace'])
        for labels in (('RUB', ' РУБ. ', '₽'), ('руб', 'рубль', 'рубля'), ('рублей', 'российский рубль', '643')):
            rows = [row + ';' + label for row, label in zip((A, B, R), labels)]
            with self.subTest(labels=labels):
                path = self.write(*rows, header=HEADER + ';Валюта')
                self.assertEqual(run([str(path), '--trace']), baseline)

    def test_foreign_currency_column_aliases(self):
        for column in ('Валюта', 'Валюта документа', 'Валюта операции', 'Код валюты', 'Currency', 'Currency code'):
            with self.subTest(column=column), self.assertRaisesRegex(ValueError, 'Строка 2.*USD.*Строка 3.*USD.*рубли'):
                read(self.write(A + ';USD', B + ';USD', header=HEADER + ';' + column))

    def test_mixed_currency_aborts_before_filter_or_export(self):
        path = self.write(A + ';RUB', '', B + ';USD', R + ';руб.', header=HEADER + ';Валюта')
        with self.assertRaisesRegex(ValueError, 'Строка 4.*USD.*Смешивать валюты нельзя'):
            run([str(path), '--order', '001', '--xlsx', str(self.book)])
        self.assertFalse(self.book.exists())

    def test_missing_or_unclear_currency(self):
        with self.assertRaisesRegex(ValueError, 'Строка 2.*не указана.*Строка 3.*RUB/USD'):
            read(self.write(A + '; ', B + ';RUB/USD', header=HEADER + ';Валюта'))
        with self.assertRaisesRegex(ValueError, 'Строка 1.*Неоднозначный.*валюта'):
            read(self.write(A + ';руб.;USD', header=HEADER + ';Валюта;Код валюты'))

    def test_foreign_currency_in_comparison_file(self):
        prior = self.write(A + ';EUR', header=HEADER + ';Валюта')
        with self.assertRaisesRegex(ValueError, 'Строка 2.*EUR'):
            run([str(SAMPLE), '--period', '2026-12', '--compare', '2026-01', '--prior-file', str(prior)])

    @unittest.skipUnless(find_spec('openpyxl'), 'requires openpyxl')
    def test_excel_currency_check(self):
        import openpyxl
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.append(HEADER.split(';') + ['Валюта'])
        ws.append(A.split(';') + [643])
        wb.save(self.book)
        self.assertEqual(total(read(self.book)).profit, 4000)
        ws.append(B.split(';') + ['USD'])
        wb.save(self.book)
        wb.close()
        with self.assertRaisesRegex(ValueError, 'Строка 3.*USD'):
            read(self.book)

    def test_full_and_cross_period_returns(self):
        full=R.replace(';60;40',';120;80')
        self.assertIsNone(total(read(self.write(A,full))).margin)
        r=run([str(self.file),'--period','2026-01-03..2026-01-03'])
        self.assertIsNone(r['current']['margin_pct'])
        self.assertEqual(r['current']['gross_profit'],'-40.00')
        self.assertIsNone(r['current']['returns_margin_pp'])

    def test_localized_tsv(self):
        a=A.replace(';','\t').replace('120','1\u00a0200,01')
        self.assertEqual(total(read(self.write(a,header=HEADER.replace(';','\t'),enc='cp1251'))).net,120001)

    def test_quotes_and_header_aliases(self):
        h=HEADER.replace('Номенклатура','Товар').replace('Документ','Регистратор')
        a=A.replace('Деталь','"Деталь; ""X"""')
        row=read(self.write(a, header=h,enc='utf-8-sig'))[0]
        self.assertEqual(row.item,'Деталь; "X"')

    def test_duplicate_with_different_format(self):
        with self.assertRaisesRegex(ValueError,'Строка 3.*повтор строки 2'):
            read(self.write(A,A.replace('120','120,00')))

    def test_invalid_data_stops_report(self):
        for bad in (A.replace('120','-120'), A.replace('120','1.001'), A.replace('01.01','31.02'),
                    A.replace('Продажа','Списание'), A+';', A[:-2], A.replace('Деталь','Итого')):
            with self.subTest(row=bad), self.assertRaisesRegex(ValueError,'Строка 2'):
                run([str(self.write(bad)), '--xlsx',str(self.book)])
            self.assertFalse(self.book.exists())

    def test_ambiguous_or_missing_columns(self):
        for h in (HEADER+';Товар',HEADER.replace('Выручка без НДС','Выручка с НДС')):
            with self.assertRaises(ValueError):
                read(self.write(A, header=h))

    def test_empty_period(self):
        with self.assertRaisesRegex(ValueError,'Нет операций'):
            run([str(SAMPLE),'--period','2025-10'])

    def test_bad_or_overlapping_periods(self):
        for other in ('2026-11','2026-12','2026-10-01..2026-11-01','2026-15'):
            with self.assertRaises(ValueError):
                run([str(SAMPLE),'--period','2026-11','--compare',other])

    def test_separate_files_and_disappearing_group(self):
        r=run([str(SAMPLE),'--period','2026-11','--compare','2026-01','--prior-file',str(self.write(A))])
        lost=next(g for g in r['all_groups'] if g['key']=='Деталь')
        self.assertIsNone(lost['current'])
        self.assertIsNone(lost['delta_margin_pp'])
        self.assertEqual(lost['delta_profit'],'-40.00')

    def test_minimal_output(self):
        r=run([str(self.write(A,B)),'--by','order','--top','0'])
        self.assertEqual(r['loss_groups'],1)
        self.assertNotIn('А-1',str(r))
        self.assertNotIn('Муфта',str(r))
        self.assertNotIn('all_groups',r)

    def test_optional_order(self):
        path=self.write(A.replace(';001;',';;'))
        self.assertTrue(run([str(path)])['current']['warnings'])
        with self.assertRaisesRegex(ValueError,'Нет номеров'):
            run([str(path),'--by','order'])

    def test_monthly_breakdown(self):
        r=run([str(SAMPLE),'--by','month'])
        self.assertEqual([x['current']['gross_profit'] for x in r['all_groups']],['28000.00','20000.00','24000.00'])

    def test_never_overwrite(self):
        self.book.write_bytes(b'keep')
        with self.assertRaises(ValueError):
            run([str(SAMPLE),'--xlsx',str(self.book)])
        self.assertEqual(self.book.read_bytes(),b'keep')

    @unittest.skipUnless(find_spec('openpyxl'),'requires openpyxl')
    def test_select_excel_sheet_and_reject_formulas(self):
        import openpyxl
        wb=openpyxl.Workbook()
        ws=wb.active
        ws.title='Данные'
        wb.create_sheet('Другой')
        ws.append(HEADER.split(';'))
        ws.append(A.split(';'))
        wb.save(self.book)
        with self.assertRaisesRegex(ValueError,'--sheet'):
            read(self.book)
        self.assertEqual(total(read(self.book,'Данные')).profit,4000)
        ws['H2']='=4*20'
        wb.save(self.book)
        with self.assertRaisesRegex(ValueError,'H2'):
            read(self.book,'Данные')

    @unittest.skipUnless(find_spec('openpyxl') and find_spec('xlsxwriter'),'requires Excel packages')
    def test_cached_values_and_charts(self):
        import openpyxl
        run([str(SAMPLE),'--period','2026-12','--compare','2026-10','--xlsx',str(self.book)])
        book=openpyxl.load_workbook(self.book,data_only=True)
        self.assertEqual(book.sheetnames,['Обзор','Группы','Операции'])
        self.assertEqual(len(book['Обзор']._charts),1)
        self.assertEqual([book['Обзор'][c].value for c in ('D8','E8','F8','E9','F9')],[28000,24000,-4000,0.3,2])
        self.assertEqual(sum(c.value for c in book['Группы']['H'][2:]),-4000)
        self.assertEqual(sum(c.value for c in book['Операции']['J'][2:5]),24000)
        book.close()

    @unittest.skipUnless(find_spec('openpyxl') and find_spec('xlsxwriter'),'requires Excel packages')
    def test_period_totals_after_sort_by_date(self):
        import openpyxl
        import re
        run([str(SAMPLE),'--period','2026-12','--compare','2026-10','--xlsx',str(self.book)])
        wb=openpyxl.load_workbook(self.book)
        ops = sorted(list(wb['Операции'].values)[2:],key=lambda row: row[2])
        for cell,expected in [('E6',80000),('D6',100000),('E7',56000),('D7',72000)]:
            formula=wb['Обзор'][cell].value
            pat=r"""SUMIF\('Операции'!\$A\$3:\$A\$7,"(.*?)",'Операции'!\$([HI])\$3:\$[HI]\$7\)"""
            match=re.search(pat,formula)
            self.assertIsNotNone(match)
            label, column=match.groups()
            self.assertEqual(sum(r[ord(column)-65] for r in ops if r[0]==label),expected)
        self.assertTrue(all('Обзор' in s.val.numRef.f for s in wb['Обзор']._charts[0].series))
        wb.close()

    @unittest.skipUnless(find_spec('openpyxl') and find_spec('xlsxwriter'),'requires Excel packages')
    def test_text_in_workbook_is_literal(self):
        import openpyxl
        path=self.write(A.replace('Деталь','=2+2').replace('А-1','https://example.invalid/'))
        run([str(path),'--xlsx',str(self.book)])
        wb=openpyxl.load_workbook(self.book)
        self.assertEqual(wb['Группы']['A3'].data_type,'s')
        self.assertEqual(wb['Операции']['F3'].data_type,'s')
        self.assertIsNone(wb['Операции']['D3'].hyperlink)
        wb.close()


if __name__=='__main__':
    unittest.main(verbosity=2)
