"""Synthetic purchase checks. Run python scripts/test_procurement.py."""
from __future__ import annotations

import csv
import json
import random
import subprocess
import sys
import tempfile
import unittest
from datetime import date
from decimal import Decimal as D
from pathlib import Path

from procurement import analyze
from workbook import export_xlsx

SAMPLE = Path(__file__).resolve().parent.parent / "sample.csv"

try:
    import openpyxl
    import xlsxwriter
except ImportError:
    openpyxl = None


HEADER = (
    "Дата;Документ;Поставщик;Артикул;Номенклатура;Единица;Количество;Сумма без НДС;"
    "Доставка без НДС;Место поставки;Условия;Договор;Цена по договору;Действует с;"
    "Действует по;Валюта"
).split(";")
AGREEMENT = dict(contract="Д-11", price=100, first="01.03.2026", last="31.03.2026")


def purchase(supplier="Север", amount=1200, *, day="31.03.2026", doc="П-01", sku="0007",
             item="Ролик", unit="шт", qty=10, freight=0, location="Тула", terms="14 дней",
             contract="", price="", first="", last="", currency="RUB"):
    return [day, doc, supplier, sku, item, unit, qty, amount, freight, location, terms,
            contract, price, first, last, currency]


def source(supplier, amount=1000, *, day="15.03.2026", **kw):
    return purchase(supplier, amount, day=day, **kw)


class Procurement(unittest.TestCase):
    def setUp(self):
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.root = Path(tmp.name)

    def file(self, *rows, header=HEADER, sep=";", encoding="utf-8"):
        path = self.root / ("orders.tsv" if sep == "\t" else "orders.csv")
        with path.open("w", encoding=encoding, newline="") as f:
            writer = csv.writer(f, delimiter=sep)
            writer.writerow(header)
            writer.writerows(rows)
        return path

    def target(self, *rows, **options):
        """Only purchases on 31 March are in scope. Earlier receipts remain evidence."""
        return analyze(self.file(*rows), start="2026-03-31", end="2026-03-31", **options)

    def test_contract_inclusive_and_separate_freight(self):
        for day in (AGREEMENT["first"], AGREEMENT["last"]):
            with self.subTest(day=day):
                r = analyze(self.file(purchase(day=day, freight=350, **AGREEMENT)))
                row = r["rows"][0]
                self.assertEqual(row["status"], "Сверх договора")
                self.assertEqual(row["contract_gap"], "200.00")
                self.assertEqual(D(row["unit_price"]), 120)
                self.assertEqual(D(row["benchmark"]), 100)
                self.assertEqual(D(row["delta_pct"]), 20)
                self.assertEqual(r["totals"]["spend"], "1550.00")

    def test_contract_under_or_equal_does_not_offset_other_gaps(self):
        f = self.file(*(purchase(amount=amount, doc=str(i), **AGREEMENT)
                        for i, amount in enumerate([700, 1000, 1001])))
        r = analyze(f)
        self.assertEqual(r["totals"]["contract_count"], 3)
        self.assertEqual(r["totals"]["contract_flags"], 1)
        self.assertEqual(r["totals"]["contract_gap"], "1.00")
        self.assertEqual(sum(x["status"] == "В рамках договора" for x in r["rows"]), 2)

    def test_round_contract_once_at_line_level(self):
        # 0.125 kg × 100.0400 = 12.505, rounded half up to 12.51.
        terms = dict(AGREEMENT, price="100,0400")
        f = self.file(purchase(unit="кг", qty="0,125", amount="12,52", **terms))
        self.assertEqual(analyze(f)["totals"]["contract_gap"], "0.01")

    def test_contract_takes_priority_over_cheaper_peers(self):
        for amount in (900, 1500):
            r = self.target(source("А", 500), source("Б", 500), purchase(amount=amount, **AGREEMENT))
            self.assertEqual(r["totals"]["contract_count"], 1)
            self.assertEqual(r["totals"]["peer_count"], 0)
            self.assertEqual(r["rows"][0]["peer_gap"], "0.00")

    def test_partial_or_expired_contract_does_not_fall_back_to_peers(self):
        variants = [dict(AGREEMENT, **{key: ""}) for key in AGREEMENT]
        variants += [dict(AGREEMENT, last="30.03.2026"),
                     dict(AGREEMENT, first="01.04.2026", last="30.04.2026")]
        for contract in variants:
            with self.subTest(contract=contract):
                r = self.target(source("А"), source("Б"), purchase(**contract))
                self.assertEqual(r["rows"][0]["status"], "Проверить договор")
                self.assertEqual(r["totals"]["unchecked"], 1)
                self.assertEqual((r["totals"]["contract_gap"], r["totals"]["peer_gap"]),
                                 ("0.00", "0.00"))

    def test_median_resists_an_extreme_price(self):
        r = self.target(source("А", 100), source("Б", 900), source("В", 3000), purchase())
        row = r["rows"][0]
        self.assertEqual(row["status"], "Дороже аналогов")
        self.assertEqual(D(row["benchmark"]), 90)
        self.assertEqual(row["peer_gap"], "300.00")

    def test_latest_day_averaged_once_per_supplier(self):
        # Last day for A averages 900. B contributes 1100. Median = 1000.
        r = self.target(purchase(), source("А", 800, doc="А-1"), source("Б", 1100),
                        source("А", 1000, doc="А-2"), source("А", 300, day="12.03.2026"))
        row = r["rows"][0]
        self.assertEqual(row["peer_suppliers"], 2)
        self.assertEqual(D(row["benchmark"]), 100)
        self.assertEqual(row["peer_gap"], "200.00")
        self.assertEqual({x["ref_line"] for x in r["references"]}, {3, 4, 5})
        self.assertTrue(all(x["line"] == 2 for x in r["references"]))

    def test_freight_on_both_sides_of_comparison(self):
        r = self.target(source("А", 850, freight=100), source("Б", 750, freight=300),
                        purchase(amount=950, freight=250))
        row = r["rows"][0]
        self.assertEqual((D(row["benchmark"]), D(row["unit_price"])), (100, 120))
        self.assertEqual(row["peer_gap"], "200.00")
        self.assertEqual({D(x["ref_price"]) for x in r["references"]}, {95, 105})

    def test_threshold_is_inclusive_and_uses_unrounded_gap(self):
        for amount, expected in [("1049.99", "0.00"), ("1050.00", "50.00"), ("920", "0.00")]:
            with self.subTest(amount=amount):
                r = self.target(source("А"), source("Б"), purchase(amount=amount))
                self.assertEqual(r["rows"][0]["peer_gap"], expected)
                self.assertEqual(r["totals"]["peer_flags"], int(expected != "0.00"))
                self.assertEqual(r["totals"]["peer_count"], 1)

    def test_custom_threshold(self):
        r = self.target(source("А"), source("Б"), purchase(amount=1070), threshold_pct="7.01")
        self.assertEqual(r["rows"][0]["status"], "В пределах порога")
        self.assertEqual(r["totals"]["peer_gap"], "0.00")

    def test_history_window_excludes_today_and_future(self):
        f = self.file(source("А", day="31.12.2025"), source("Б", day="30.03.2026"),
                      source("В", 500, day="30.12.2025"), purchase("Г", 500),
                      purchase("Д", 500, day="01.04.2026"), purchase())
        r = analyze(f, supplier="Север", lookback_days=90)
        self.assertEqual({x["ref_supplier"] for x in r["references"]}, {"А", "Б"})
        self.assertEqual(r["totals"]["peer_gap"], "200.00")
        self.assertEqual(analyze(f, supplier="Север", lookback_days=89)["totals"]["unchecked"], 1)

    def test_own_history_and_repeat_orders_do_not_create_extra_suppliers(self):
        r = self.target(source("Север"), source("А"), source("А", doc="П-02"), purchase())
        self.assertEqual(r["rows"][0]["status"], "Мало данных")
        self.assertEqual(r["totals"]["peer_count"], 0)

    def test_minimum_independent_suppliers(self):
        r = self.target(source("А"), source("Б"), purchase(), min_suppliers=3)
        self.assertEqual(r["totals"]["unchecked"], 1)
        self.assertEqual(r["totals"]["peer_gap"], "0.00")

    def test_exact_comparability(self):
        for changes in (dict(sku="007"), dict(item="Ролик усиленный"), dict(unit="упаковка"),
                        dict(qty=11), dict(location="Орёл"), dict(terms="Предоплата")):
            with self.subTest(changes=changes):
                r = self.target(source("А"), source("Б", **changes), purchase())
                self.assertEqual(r["rows"][0]["status"], "Мало данных")

    def test_missing_data_never_implies_free_delivery_or_same_terms(self):
        for changes in (dict(freight=""), dict(location=""), dict(terms="")):
            with self.subTest(changes=changes):
                r = self.target(source("А"), source("Б", **changes), purchase())
                self.assertEqual(r["totals"]["unchecked"], 1)
                r = self.target(source("А", **changes), source("Б", **changes), purchase(**changes))
                self.assertEqual(r["totals"]["unchecked"], 1)

    def test_flagged_or_unverified_contracts_cannot_be_reference_prices(self):
        r = self.target(source("А", 1000, **AGREEMENT), source("Б", 1001, **AGREEMENT),
                        source("В", 1000, contract="Д-12"), purchase())
        self.assertEqual(r["rows"][0]["status"], "Мало данных")
        self.assertEqual(r["totals"]["peer_gap"], "0.00")

    def test_filters_preserve_evidence_but_not_spend(self):
        f = self.file(source("А"), source("Б"), purchase(freight=50),
                      purchase(sku="0099", doc="П-02"), purchase("В", 800))
        r = analyze(f, start="31.03.2026", end="31.03.2026", supplier="Север", sku="0007")
        self.assertEqual(r["totals"]["positions"], 1)
        self.assertEqual(r["totals"]["spend"], "1250.00")
        self.assertEqual(r["totals"]["peer_gap"], "250.00")
        self.assertEqual({ref["ref_line"] for ref in r["references"]}, {2, 3})

    def test_partition_and_supplier_totals(self):
        r = self.target(source("А"), source("Б"), purchase(),
                        purchase("В", amount=1500, **AGREEMENT), purchase("Г", contract="Д-0"))
        totals = r["totals"]
        self.assertEqual((totals["contract_count"], totals["peer_count"], totals["unchecked"]), (1, 1, 1))
        self.assertEqual((totals["contract_gap"], totals["peer_gap"]), ("500.00", "200.00"))
        for key in ("positions", "spend", "contract_gap", "peer_gap", "unchecked"):
            self.assertEqual(sum(D(x[key]) for x in r["suppliers"]), D(totals[key]))

    def test_minimal_export_without_evidence(self):
        r = analyze(self.file(purchase()[:8], header=HEADER[:8]))
        self.assertEqual(r["totals"]["spend"], "1200.00")
        self.assertEqual(r["totals"]["unchecked"], 1)
        self.assertIsNone(r["rows"][0]["freight"])

    def test_windows_tsv_russian_numbers(self):
        f = self.file(purchase(amount="1\u00a0234,56", freight="12,34", **AGREEMENT),
                      sep="\t", encoding="cp1251")
        r = analyze(f)
        self.assertEqual(r["totals"]["spend"], "1246.90")
        self.assertEqual(r["rows"][0]["contract_gap"], "234.56")

    def test_bom_csv_quoted_fields(self):
        f = self.file(purchase(supplier='Завод, "Север"', currency="руб."), sep=",", encoding="utf-8-sig")
        r = analyze(f)
        self.assertEqual(r["rows"][0]["supplier"], 'Завод, "Север"')
        self.assertEqual(r["rows"][0]["sku"], "0007")

    def test_forbidden_number_formats_and_missing_fields(self):
        for changes in (dict(amount=0), dict(amount=-5), dict(amount="1.999"), dict(freight=-1),
                        dict(qty=0), dict(qty=-1), dict(qty="2,5"), dict(unit="кг", qty="1,0001"),
                        dict(supplier=""), dict(doc=""), dict(sku=""), dict(item=""), dict(unit=""),
                        dict(currency="USD"), dict(currency=""), dict(day="31.02.2026"),
                        dict(AGREEMENT, price="1.00001"), dict(AGREEMENT, price=0),
                        dict(AGREEMENT, first="01.04.2026")):
            with self.subTest(changes=changes), self.assertRaises(ValueError):
                analyze(self.file(purchase(**changes)))

    def test_duplicate_key_even_if_amount_differs(self):
        with self.assertRaises(ValueError):
            analyze(self.file(purchase(), purchase(amount=555)))
        f = self.file(purchase(), purchase(sku="0008"), purchase("В"))
        self.assertEqual(analyze(f)["totals"]["positions"], 3)

    def test_missing_or_ambiguous_header_and_malformed_shape(self):
        for header, row in [(HEADER[1:], purchase()[1:]), (HEADER+["Артикул"], purchase()+["01"]),
                            (HEADER, purchase()[:-1])]:
            with self.subTest(header=header), self.assertRaises(ValueError):
                analyze(self.file(row, header=header))
        with self.assertRaises(ValueError):
            analyze(self.file())

    def test_bad_period_filters_and_parameters(self):
        f = self.file(purchase())
        for changes in (dict(start="2026-04-12", end="2026-03-20"), dict(start="2026-04-01"),
                        dict(lookback_days=0), dict(min_suppliers=0), dict(threshold_pct="-1"),
                        dict(sku="9999"), dict(supplier="Нет такого поставщика")):
            with self.subTest(changes=changes), self.assertRaises(ValueError):
                analyze(f, **changes)

    @unittest.skipUnless(openpyxl, "Requires openpyxl")
    def test_xlsx_select_sheet_preserve_codes_and_reject_formulas(self):
        path = self.root / "orders.xlsx"
        wb = openpyxl.Workbook()
        ws = wb.create_sheet("Сверка")
        ws.append(HEADER)
        ws.append(purchase(day=date(2026, 3, 31), **AGREEMENT))
        wb.save(path)
        with self.assertRaises(ValueError):
            analyze(path)
        r = analyze(path, sheet="Сверка")
        self.assertEqual(r["rows"][0]["sku"], "0007")
        self.assertEqual(r["totals"]["contract_gap"], "200.00")
        ws["H2"] = "=120*10"
        wb.save(path)
        wb.close()
        with self.assertRaises(ValueError):
            analyze(path, sheet="Сверка")


    def test_missing_date_marker_is_not_a_contract_start(self):
        for marker in ("01.01.0001", "0001-01-01"):
            r = self.target(source("А"), source("Б"), purchase(**dict(AGREEMENT,first=marker)))
            self.assertEqual(r["rows"][0]["status"],"Проверить договор")
            self.assertIsNone(r["rows"][0]["valid_from"])
            self.assertEqual(r["totals"]["contract_gap"], "0.00")
            self.assertEqual(self.target(source("А"), source("Б"),purchase(first=marker))["totals"]["unchecked"],1)
            with self.assertRaises(ValueError):
                analyze(self.file(purchase(day=marker)))

    def test_one_kopeck_below_percentage_cutoff(self):
        r = self.target(source("А", 980000), source("Б", 1020000),
                        purchase(amount="1149999.99"), threshold_pct=15)
        self.assertEqual(r["rows"][0]["delta_pct"],"14.999999")
        self.assertEqual(r["totals"]["peer_gap"],"0.00")

    def test_bundled_example(self):
        r = analyze(SAMPLE, start="2026-12-01", end="2026-12-15")
        t = r["totals"]
        self.assertEqual((t["positions"], t["contract_count"], t["peer_count"], t["unchecked"]), (6, 2, 2, 2))
        self.assertEqual((t["spend"], t["contract_gap"], t["peer_gap"]), ("754500.00", "18000.00", "14000.00"))
        self.assertEqual({row["ref_doc"] for row in r["references"] if row["doc"] == "ПТ-202"}, {"ПТ-110","ПТ-111"})
        self.assertEqual(next(row["status"] for row in r["rows"] if row["doc"] == "ПТ-203"), "В пределах порога")
        self.assertEqual((t["incomplete_contracts"],t["missing_freight"]), (1,1))
        high = analyze(SAMPLE, start="2026-12-01", threshold_pct=15)["totals"]
        self.assertEqual((high["contract_gap"], high["peer_gap"]), ("18000.00","0.00"))

    def test_summary_without_identifiers(self):
        args = [sys.executable, "-X", "utf8", "-B", str(SAMPLE.parent/"scripts"/"procurement.py"),
                str(SAMPLE), "--start", "2026-12-01", "--top", "0", "--trace"]
        payload = subprocess.check_output(args).decode("utf-8")
        r = json.loads(payload)
        self.assertEqual(r["rows"] + r["suppliers"] + r["references"], [])
        self.assertNotIn("ПТ-201", payload)
        self.assertNotIn("Мехснаб", payload)
        self.assertEqual((r["rows_count"],r["suppliers_count"],r["references_count"]), (6,4,4))

    def test_returns_are_not_purchases(self):
        with self.assertRaises(ValueError):
            analyze(self.file(purchase()+["Возврат"],header=HEADER+["Операция"]))

    def test_randomized_benchmarks_and_row_order(self):
        rng = random.Random(171226)
        for trial in range(100):
            values = [rng.randrange(100, 25000) for _ in range(rng.randrange(2,9))]
            rows = []
            for i, v in enumerate(values):
                rows.append(source(str(i), v-40, freight=40))
                rows.append(source(str(i), 3*v, day="10.03.2026"))
            actual = rng.randrange(100,30000)
            rows.extend([purchase("Цель",actual-50,freight=50),source("Цель",1000)])
            rng.shuffle(rows)
            r = self.target(*rows)
            v = sorted(values)
            ref = D(v[(len(v)-1)//2] + v[len(v)//2])/2
            self.assertEqual(D(r["rows"][0]["benchmark_amount"]), ref)
            expected = actual-ref if 100*actual >= 105*ref else 0
            self.assertEqual(D(r["totals"]["peer_gap"]), expected)
            self.assertEqual(len(r["references"]),len(values))

    def test_no_half_kopeck_error(self):
        r = self.target(source("А","1000.01"),source("Б","1000.00"),purchase(amount="1000.02"),threshold_pct=0)
        self.assertEqual(r["rows"][0]["benchmark_amount"], "1000.01")
        self.assertEqual(r["totals"]["peer_gap"], "0.01")

    @unittest.skipUnless(openpyxl, "Requires Excel extras")
    def test_four_sheets_agree(self):
        result = analyze(SAMPLE, start="01.12.2026",end="15.12.2026")
        path = self.root / "Отчёт.xlsx"
        export_xlsx(path,result)
        book = openpyxl.load_workbook(path)
        try:
            self.assertEqual(book.sheetnames, ["Обзор","Закупки","Поставщики","Сравнения"])
            self.assertEqual(len(book["Обзор"]._charts),1)
            self.assertEqual([book["Обзор"][k].value for k in ("A5","D5","G5","J5")],[754500,18000,14000,2])
            for name, cols in [("Закупки",(5,6)), ("Поставщики",(5,8))]:
                rows = list(book[name].iter_rows(min_row=4, values_only=True))
                self.assertEqual([sum(x[k] for x in rows) for k in cols],[18000,14000])
            self.assertEqual({x[9] for x in book["Сравнения"].iter_rows(min_row=4,values_only=True)}, {3,4,6,7})
        finally:
            book.close()

    @unittest.skipUnless(openpyxl, "Requires Excel extras")
    def test_export_literals_and_no_overwrite(self):
        path = self.root / "Отчёт.xlsx"
        data = analyze(self.file(purchase(supplier="https://example.org",doc="=2+2",**AGREEMENT)))
        export_xlsx(path,data)
        original = path.read_bytes()
        with self.assertRaises(ValueError):
            export_xlsx(path,data)
        self.assertEqual(path.read_bytes(),original)
        book = openpyxl.load_workbook(path)
        try:
            self.assertEqual(book["Закупки"]["A4"].value,"=2+2")
            self.assertEqual(book["Закупки"]["C4"].value,"0007")
            self.assertFalse(any(c.data_type == "f" or c.hyperlink for s in book for row in s for c in row))
        finally:
            book.close()


if __name__ == "__main__":
    unittest.main(verbosity=2)
