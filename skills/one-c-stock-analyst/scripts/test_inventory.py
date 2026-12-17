"""Synthetic checks for the standalone skill. Run python scripts/test_inventory.py."""
from __future__ import annotations

import csv
import json
import random
import subprocess
import sys
import tempfile
import unittest
from collections import defaultdict
from datetime import date
from decimal import Decimal as D
from pathlib import Path

from inventory import analyze
from workbook import export_xlsx

try:
    import openpyxl
    import xlsxwriter
except ImportError:
    openpyxl = None

HERE = Path(__file__).resolve().parent
SAMPLE = HERE.parent / "sample.csv"
HEADER = "Дата среза;Склад;Артикул;Номенклатура;Единица;Остаток;Резерв;Себестоимость единицы;Период продаж, дней;Продано;Последняя продажа;Дней истории;Особый запас".split(";")


def entry(store="А", sku="001", item="Узел", unit="шт", qty=15, reserve=3, cost="100,25",
          sold=0, last="", history=90, exception="нет", window=90, snapshot="31.03.2026"):
    return [snapshot, store, sku, item, unit, qty, reserve, cost, window, sold, last, history, exception]


class Stock(unittest.TestCase):
    def setUp(self):
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.root = Path(tmp.name)

    def file(self, *rows, header=HEADER, sep=";", encoding="utf-8"):
        path = self.root / ("snapshot.tsv" if sep == "\t" else "snapshot.csv")
        with path.open("w", encoding=encoding, newline="") as f:
            writer = csv.writer(f, delimiter=sep)
            writer.writerow(header)
            writer.writerows(rows)
        return path

    def row(self, **values):
        return analyze(self.file(entry(**values)))["rows"][0]

    def test_bundled_decision(self):
        r = analyze(SAMPLE)
        self.assertEqual(r["window_start"], "2026-09-17")
        self.assertEqual(r["totals"], dict(value="1055200.00", reserved_value="145200.00",
                         review_value="280000.00", excess_value="180000.00",
                         attention_value="460000.00", positions=10, unknown_count=2))
        self.assertEqual({t["sku"]: t["qty"] for t in r["transfers"]}, {"Н-40": "7", "Р-120": "10"})
        self.assertEqual(r["rows"][0]["line"], 2)

    def test_longer_target(self):
        r = analyze(SAMPLE, target_days=60)
        self.assertEqual(r["totals"]["excess_value"], "138000.00")
        self.assertEqual({t["sku"]: t["qty"] for t in r["transfers"]}, {"Н-40": "12", "Р-120": "14"})

    def test_extended_idle_needs_evidence(self):
        r = analyze(SAMPLE, idle_days=120)
        self.assertEqual(r["totals"]["review_value"], "250000.00")
        self.assertEqual(r["totals"]["unknown_count"], 3)
        self.assertEqual(analyze(self.file(entry(history=120,last="01.01.2025")), idle_days=121)["rows"][0]["status"], "Проверить")

    def test_90_days_exact_boundary(self):
        self.assertEqual(self.row(last="31.12.2025")["days_idle"], 90)
        self.assertEqual(self.row(last="31.12.2025")["status"], "Без продаж")
        self.assertEqual(self.row(sold=24,last="01.01.2026")["status"], "В норме")

    def test_short_idle(self):
        r = analyze(self.file(entry(last="01.02.2026", sold=3)), idle_days=30)["rows"][0]
        self.assertEqual((r["status"], r["excess_value"]), ("Без продаж", "0.00"))
        self.assertEqual(analyze(self.file(entry(sold=3)),idle_days=30)["rows"][0]["status"], "Проверить")

    def test_zero_sales_vs_missing(self):
        self.assertEqual(self.row()["review_value"], "1203.00")
        for args in [dict(sold=""), dict(history=""), dict(history=89), dict(history=0, sold=1)]:
            r = self.row(**args)
            self.assertEqual((r["status"],r["review_value"],r["excess_value"]), ("Проверить","0.00","0.00"))

    def test_require_recent_demand_even_at_zero_free_stock(self):
        f = self.file(entry(),entry(store="Б",qty=0,reserve=0,sold=8,last="01.02.2026"),
                      entry(store="В",qty=4,reserve=4,sold=4,last="01.02.2026"),
                      entry(store="Г",qty=0,reserve=0,sold=6,last=""),
                      entry(store="Д",qty=2,reserve=0,sold=8,last="31.03.2026"))
        r = analyze(f,idle_days=30)
        self.assertEqual([(t["destination"],t["qty"]) for t in r["transfers"]],[("Д","2")])
        self.assertTrue(all(x["need_qty"] is None for x in r["rows"] if x["warehouse"] in ("Б","В","Г")))

    def test_transfer_before_rounding_coverage(self):
        f = self.file(entry(unit="кг",qty="4,2",reserve=0),
                      entry(store="Б",unit="кг",sold=90,qty="1,029",reserve=0),
                      entry(store="В",unit="кг",sold=90,qty="1,000",reserve=0))
        r = analyze(f)
        self.assertEqual([(t["destination"],D(t["qty"])) for t in r["transfers"]],[("В",D("4.2"))])

    def test_exception_and_reserved(self):
        self.assertEqual(self.row(exception="Да")["status"], "Особый запас")
        self.assertEqual(self.row(reserve=15)["status"], "В резерве")
        self.assertEqual(self.row(qty=0,reserve=0,cost=0)["status"], "Нет остатка")
        self.assertEqual(self.row(reserve=14)["review_value"], "100.25")

    def test_weight_and_rounding(self):
        r = self.row(unit="кг",qty="10,505",reserve="0,5",sold="3,001",cost=1)
        self.assertEqual((r["target_qty"],r["excess_qty"],r["value"]),("1.501","8.504","10.51"))
        r = self.row(sold=15)
        self.assertEqual((r["target_qty"],r["excess_value"],r["coverage_days"]),("8","401.00","72.0"))

    def test_zero_demand_undefined_cover(self):
        self.assertIsNone(self.row()["coverage_days"])

    def test_below_target_and_exact_cover(self):
        self.assertEqual(self.row(sold=25)["status"], "Ниже цели")
        self.assertEqual(self.row(sold=25)["need_qty"], "1")
        self.assertEqual(self.row(sold=24)["status"], "В норме")

    def test_price_locale_tsv(self):
        path = self.file(entry(cost="1\u00a0000,205"), sep="\t", encoding="cp1251")
        self.assertEqual(analyze(path)["totals"]["value"],"15003.08")

    def test_quoted_csv(self):
        r = analyze(self.file(entry(item='Привод, тип "X"'),sep=",", encoding="utf-8-sig"))
        self.assertEqual(r["rows"][0]["item"],'Привод, тип "X"')

    def test_snapshot_with_no_history_fields(self):
        f = self.file(entry()[1:8],header=HEADER[1:8])
        with self.assertRaisesRegex(ValueError, "дата среза"):
            analyze(f)
        r = analyze(f, "2026-03-31")
        self.assertEqual(r["totals"]["unknown_count"],1)
        self.assertEqual(r["totals"]["value"],"1503.75")

    def test_invalid_rows(self):
        for bad in (dict(cost=""), dict(qty=-1), dict(reserve=16), dict(cost=0), dict(reserve=""),
                    dict(last="31.02.2026"),dict(last="01.04.2026"),dict(sold=1,last="31.12.2025"),
                    dict(sold=0,last="31.03.2026"),dict(sold="-5"),dict(exception="иногда"),
                    dict(sku=""),dict(window=30),dict(history="0,4"),dict(qty="5,2"),dict(snapshot="")):
            with self.subTest(bad=bad), self.assertRaisesRegex(ValueError,"Строка 2"):
                analyze(self.file(entry(**bad)))

    def test_mixed_dates(self):
        with self.assertRaisesRegex(ValueError, "Строка 3"):
            analyze(self.file(entry(),entry(store="Б",snapshot="30.03.2026")))

    def test_no_double_counting(self):
        with self.assertRaisesRegex(ValueError,"строке 2"):
            analyze(self.file(entry(),entry(store=" а ",item="Другое")))

    def test_header_validation(self):
        for headers in [HEADER[:7]+HEADER[8:], HEADER+["Артикул"], ["a"]*129]:
            with self.assertRaises(ValueError):
                analyze(self.file(entry(),header=headers))
        with self.assertRaisesRegex(ValueError,"Число полей"):
            analyze(self.file(entry()[:-2]))

    def test_bad_thresholds(self):
        for kw in [dict(window_days=0),dict(target_days=-1),dict(idle_days=0),dict(target_days=1.5)]:
            with self.assertRaises(ValueError):
                analyze(SAMPLE,**kw)

    def test_filter(self):
        r = analyze(SAMPLE, warehouse="Таганрог",sku="р-120")
        self.assertEqual((r["totals"]["value"], r["transfers"]),("300000.00",[]))
        with self.assertRaises(ValueError):
            analyze(SAMPLE,sku="no such item")

    def test_exact_matching(self):
        for kw in [dict(sku="01"),dict(unit="кг"),dict(item="Другой узел"),dict(exception="да"),dict(history=4)]:
            f = self.file(entry(),entry(store="Б", sold=100, **kw))
            self.assertEqual(analyze(f)["transfers"],[])

    def test_no_allocating_twice(self):
        f = self.file(entry(),entry(store="Б",qty=200,reserve=0,exception="да"),
                      entry(store="В",sold=20,qty=0,reserve=0),entry(store="Г",sold=20,qty=4))
        r = analyze(f)
        self.assertEqual([x["qty"] for x in r["transfers"]],["10","2"])
        self.assertEqual(r["totals"]["attention_value"],"1203.00")

    def test_balances_across_100_scenarios(self):
        rng = random.Random(17012)
        for _ in range(100):
            data = []
            for site in range(10):
                q = rng.randint(0, 60)
                data.append(entry(store=str(site),qty=q,reserve=rng.randint(0,q),cost=15,sold=rng.choice([0,1,55,100])))
            r = analyze(self.file(*data))
            self.assertEqual(D(r["totals"]["value"]),sum(x[5]*15 for x in data))
            self.assertEqual(D(r["totals"]["reserved_value"]),sum(x[6]*15 for x in data))
            attention = sum(max(0,x[5]-x[6]-(x[9]+1)//2)*15 for x in data)
            self.assertEqual(D(r["totals"]["attention_value"]),attention)
            sent, received = defaultdict(int), defaultdict(int)
            for move in r["transfers"]:
                sent[move["source_line"]] += int(move["qty"])
                received[move["destination_line"]] += int(move["qty"])
            total_supply, total_need = 0, 0
            for i, x in enumerate(data, 2):
                diff = x[5]-x[6]-(x[9]+1)//2
                self.assertLessEqual(sent[i],max(0,diff))
                self.assertLessEqual(received[i],max(0,-diff))
                total_supply += max(0,diff)
                total_need += max(0,-diff)
            self.assertEqual(sum(sent.values()),min(total_supply,total_need))

    def test_summary_hides_names(self):
        raw = subprocess.check_output([sys.executable,"-X","utf8","-B",str(HERE/"inventory.py"),str(SAMPLE),"--top","0"])
        r = json.loads(raw)
        self.assertEqual((r["rows_count"], r["transfers_count"], r["warehouses_count"]),(10,2,2))
        self.assertEqual(r["rows"]+r["transfers"]+r["warehouses"],[])

    @unittest.skipUnless(openpyxl, "Requires Excel extras")
    def test_report_reconciles(self):
        p = self.root / "report.xlsx"
        export_xlsx(p, analyze(SAMPLE))
        wb = openpyxl.load_workbook(p)
        try:
            self.assertEqual(wb.sheetnames, ["Обзор","Остатки","Склады","Перемещения"])
            self.assertEqual([wb["Обзор"][k].value for k in ("A5","D5","G5","J5")], [1055200,280000,180000,460000])
            self.assertEqual(len(wb["Обзор"]._charts),1)
            self.assertEqual(wb["Остатки"].max_row, 13)
            self.assertEqual(sum(row[5] for row in wb["Перемещения"].iter_rows(min_row=4,values_only=True)),17)
            self.assertEqual(sum(row[6] for row in wb["Склады"].iter_rows(min_row=4,values_only=True)),460000)
        finally:
            wb.close()

    @unittest.skipUnless(openpyxl, "Requires Excel extras")
    def test_never_overwrite_or_execute_cells(self):
        p = self.root / "test.xlsx"
        r = analyze(self.file(entry(item="=1+2",store="https://example.org")))
        export_xlsx(p,r)
        before = p.read_bytes()
        with self.assertRaises(ValueError):
            export_xlsx(p,r)
        self.assertEqual(before,p.read_bytes())
        wb = openpyxl.load_workbook(p)
        try:
            self.assertEqual(wb["Остатки"]["B4"].value, "001")
            self.assertEqual(wb["Остатки"]["C4"].value, "=1+2")
            self.assertFalse(any(c.data_type=="f" or c.hyperlink for sheet in wb for row in sheet for c in row))
        finally:
            wb.close()

    @unittest.skipUnless(openpyxl, "Requires Excel extras")
    def test_select_sheet_and_read_datetime(self):
        p = self.root / "input.xlsx"
        wb = openpyxl.Workbook()
        ws = wb.create_sheet("Данные")
        ws.append(HEADER)
        ws.append(entry(snapshot=date(2026,3,31)))
        wb.save(p)
        with self.assertRaisesRegex(ValueError,"--sheet"):
            analyze(p)
        self.assertEqual(analyze(p,sheet="Данные")["totals"]["value"],"1503.75")
        ws["F2"] = "=15"
        wb.save(p)
        wb.close()
        with self.assertRaisesRegex(ValueError, "F2"):
            analyze(p,sheet="Данные")


if __name__ == "__main__":
    unittest.main(verbosity=2)
