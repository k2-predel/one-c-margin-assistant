"""Synthetic checks. Run python -B scripts/test_demand.py."""
from __future__ import annotations

import csv
import json
import random
import subprocess
import sys
import tempfile
import unittest
from datetime import date, timedelta
from decimal import Decimal as D
from fractions import Fraction as F
from math import ceil
from pathlib import Path

SCRIPTS = Path(__file__).resolve().parent
sys.path.insert(0, str(SCRIPTS))
import demand as dp

try:
    import openpyxl
    import xlsxwriter
except ImportError:
    openpyxl = None


START = date(2026, 12, 14)
AS_OF = START.isoformat()
HEADER = ("Тип;Дата;Артикул;Номенклатура;Единица;Количество;Дефицит;Резерв;Срок поставки;"
          "Страховой запас;Кратность;Минимальная партия;Цена закупки;Поставщик;Документ;"
          "Организация;Валюта").split(";")


def day(offset):
    return (START + timedelta(days=offset)).isoformat()


def row(kind, when, quantity, *, sku="0001", name="Фильтр", unit="шт", flag="", reserved="",
        lead="", safety="", pack="", minimum="", price="", supplier="", doc="", org="Завод", currency="RUB"):
    return [kind, when, sku, name, unit, quantity, flag, reserved, lead, safety, pack, minimum,
            price, supplier, doc, org, currency]


def stock(qty=0, lead=0, reserved=0, safety=0, pack=1, minimum=0, price=10, supplier="Поставка Юг",
          when=AS_OF, **opts):
    return row("Остаток", when, qty, lead=lead, reserved=reserved, safety=safety, pack=pack,
               minimum=minimum, price=price, supplier=supplier, **opts)


def sales(quantities=(70,) * 4, **opts):
    return [row("Продажа", day(-7 * (len(quantities) - i)), q, flag="Нет", **opts)
            for i, q in enumerate(quantities)]


def receipt(offset, qty=10, doc="П-001", **opts):
    return row("Поставка", day(offset), qty, doc=doc, **opts)


class Demand(unittest.TestCase):
    def setUp(self):
        temp = tempfile.TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        self.root = Path(temp.name)

    def source(self, *rows, header=HEADER, sep=";", encoding="utf-8"):
        path = self.root / ("sales.tsv" if sep == "\t" else "sales.csv")
        with path.open("w", encoding=encoding, newline="") as f:
            writer = csv.writer(f, delimiter=sep)
            writer.writerow(header)
            writer.writerows(rows)
        return path

    def report(self, *rows, review=7, **opts):
        return dp.analyze(self.source(*rows, **opts), AS_OF, review=review)

    def one(self, *rows, **opts):
        return self.report(*rows, **opts)["items"][0]

    def command(self, src, *opts):
        return subprocess.run([sys.executable, "-X", "utf8", "-B", str(SCRIPTS / "demand.py"),
                               str(src), "--as-of", AS_OF, *opts], capture_output=True,
                              encoding="utf-8", timeout=30)

    def test_published_example(self):
        r = dp.analyze(SCRIPTS.parent / "sample.csv", AS_OF)
        t = r["totals"]
        self.assertEqual((t["items"], t["planned"], t["orders"], t["urgent"], t["validated"]), (8, 6, 4, 1, 5))
        self.assertEqual(t["budget"], D("474498"))
        skus = {s["sku"]: s for s in r["items"]}
        self.assertEqual([skus["001"][k] for k in ("need", "order", "gap", "shortage_date")],
                         [105, 108, 20, "2026-12-17"])
        self.assertEqual((skus["003"]["order"], skus["003"]["closing"]), (10, 40))

    def test_no_budget_if_nothing_can_be_planned(self):
        self.assertIsNone(self.report(stock())["totals"]["budget"])
        self.assertEqual(self.report(stock(1000), *sales())["totals"]["budget"], 0)

    def test_first_forecast_with_four_complete_weeks(self):
        p = self.one(stock(), *sales([56, 63, 77, 84]))
        self.assertEqual((p["weeks"], p["weekly"], p["daily"], p["demand"]), (4, 70, 10, 70))
        self.assertEqual((p["order"], p["amount"], p["closing"]), (70, 700, 0))
        self.assertIsNone(p["wape"])

    def test_eleven_weeks_no_backtest(self):
        r = self.report(stock(), *sales([200] * 7 + [14] * 4))
        p = r["items"][0]
        self.assertEqual((p["weekly"], r["totals"]["validated"]), (14, 0))
        self.assertIsNone(p["mae4"])
        self.assertIsNone(p["mae8"])

    def test_rolling_validation_prefers_eight(self):
        # Last four actuals = 4. Predictions MA4 = 8,7,6,5 and MA8 = 4,4.5,5,5.5.
        r = self.report(stock(), *sales([0] * 4 + [8] * 4 + [4] * 4))
        p = r["items"][0]
        self.assertEqual(r["totals"]["validated"], 1)
        self.assertEqual((p["mae4"], p["mae8"], p["weekly"], p["wape"]),
                         (D("2.5"), D("0.75"), 6, D("0.1875")))

    def test_rolling_validation_prefers_four(self):
        p = self.one(stock(), *sales([1] * 4 + [10] * 8))
        self.assertEqual(p["mae4"], 0)
        self.assertGreater(p["mae8"], 0)
        self.assertEqual((p["weekly"], p["wape"]), (10, 0))

    def test_tied_validation_prefers_four_no_lookahead(self):
        p = self.one(stock(), *sales([10] * 11 + [2]))
        self.assertEqual((p["mae4"], p["mae8"], p["weekly"]), (2, 2, 8))
        self.assertEqual(p["wape"], D(".25"))

    def test_zero_validation_denominator(self):
        p = self.one(stock(), *sales([8] * 8 + [0] * 4))
        self.assertIsNone(p["wape"])
        self.assertTrue(p["mae4"] > 0)

    def test_explicit_zero_is_an_observation(self):
        p = self.one(stock(), *sales([28, 0, 0, 0]))
        self.assertEqual((p["weekly"], p["daily"], p["order"]), (7, 1, 7))

    def test_three_weeks_cannot_produce_an_order(self):
        r = self.report(stock(), *sales([70] * 3))
        p = r["items"][0]
        self.assertIsNone(p["weekly"])
        self.assertIsNone(p["order"])
        self.assertEqual((r["totals"]["planned"], r["totals"]["orders"]), (0, 0))
        self.assertTrue(r["checks"])

    def test_missing_recent_week_cannot_be_padded(self):
        rows = sales([100] * 12)
        del rows[-3]
        p = self.one(stock(), *rows)
        self.assertEqual(p["weeks"], 2)
        self.assertIsNone(p["weekly"])

    def test_stockout_breaks_the_series(self):
        rows = sales([100] * 12)
        rows[-2][6] = "Да"
        p = self.one(stock(), *rows)
        self.assertEqual(p["weeks"], 1)
        self.assertIsNone(p["order"])

    def test_old_stockout_still_allows_four_recent_clean_weeks(self):
        rows = sales([400] * 8 + [14] * 4)
        rows[-5][6] = "да"
        p = self.one(stock(), *rows)
        self.assertEqual((p["weeks"], p["weekly"]), (4, 14))
        self.assertIsNone(p["mae8"])

    def test_reserve_safety_and_pack_multiple(self):
        p = self.one(stock(95, lead=3, reserved=12, safety=10, pack=8), *sales())
        self.assertEqual((p["available"], p["demand"], p["need"], p["order"], p["closing"]),
                         (83, 100, 27, 32, 15))
        self.assertEqual((p["arrival"], p["end"]), (day(3), day(9)))

    def test_overreserved_inventory_carried_as_backlog(self):
        p = self.one(stock(5, lead=1, reserved=15), *sales())
        self.assertEqual((p["available"], p["gap"], p["order"], p["closing"]), (-10, 20, 90, 0))

    def test_pack_rounded_after_minimum_applied(self):
        p = self.one(stock(69, pack=12, minimum=13), *sales())
        self.assertEqual((p["need"], p["order"], p["closing"]), (1, 24, 23))

    def test_zero_need_no_forced_minimum(self):
        p = self.one(stock(75, safety=5, pack=12, minimum=24, price=""), *sales())
        self.assertEqual((p["order"], p["amount"], p["closing"]), (0, 0, 5))

    def test_exact_multiple_no_phantom_pack(self):
        p = self.one(stock(pack=5, lead=7), *sales([5] * 4))
        self.assertEqual((p["gap"], p["need"], p["order"]), (5, 10, 10))

    def test_same_day_supply_before_demand(self):
        r = self.report(stock(0, lead=2), *sales(), receipt(0, 20))
        p = r["items"][0]
        self.assertEqual((p["gap"], p["incoming"], p["order"]), (0, 20, 70))
        self.assertEqual(r["totals"]["urgent"], 0)

    def test_late_receipt_cannot_hide_an_earlier_gap(self):
        r = self.report(stock(10, lead=4), *sales(), receipt(3, 200))
        p = r["items"][0]
        self.assertEqual((p["gap"], p["order"], r["totals"]["urgent"]), (20, 0, 1))
        self.assertEqual(p["shortage_date"], day(1))

    def test_order_covers_peak_after_lead_not_just_final_balance(self):
        p = self.one(stock(20, lead=2, safety=5), *sales(), receipt(6, 100))
        self.assertEqual((p["gap"], p["need"], p["order"], p["closing"]), (0, 45, 45, 75))

    def test_only_in_horizon_deliveries_count(self):
        r = self.report(stock(80, lead=2), *sales(), receipt(8, 6, "П1"), receipt(9, 500, "П2"))
        p = r["items"][0]
        self.assertEqual((p["incoming"], p["need"], p["order"]), (6, 4, 4))
        self.assertEqual({d["doc"]: d["used"] for d in r["deliveries"]}, {"П1": True, "П2": False})

    def test_multiple_deliveries_on_same_date(self):
        p = self.one(stock(), *sales(), receipt(0, 12), receipt(0, 9, "П2"))
        self.assertEqual((p["incoming"], p["order"]), (21, 49))

    def test_minimum_review_and_zero_lead(self):
        p = self.one(stock(), *sales(), review=1)
        self.assertEqual((p["gap"], p["order"], p["arrival"], p["end"]), (0, 10, AS_OF, AS_OF))

    def test_maximum_review_and_lead_cross_year(self):
        p = self.one(stock(100, lead=365), *sales(), review=90)
        self.assertEqual((p["arrival"], p["end"], p["demand"], p["order"]),
                         (day(365), day(454), 4550, 4450))

    def test_fractional_pack_and_half_kopeck(self):
        p = self.one(stock(pack="0,125", unit="кг", price="2,01"), *sales(["0,499"] * 4, unit="кг"))
        self.assertEqual((p["order"], p["amount"]), (D("0.5"), D("1.01")))

    def test_total_budget_unknown_for_unpriced_order(self):
        r = self.report(stock(), *sales(), stock(sku="2", price=""), *sales(sku="2"))
        t = r["totals"]
        self.assertIsNone(t["budget"])
        self.assertEqual((t["orders"], t["items"], t["known_budget"]), (2, 2, 700))

    def test_mixed_units_shared_delivery_document(self):
        r = self.report(stock(), *sales(), receipt(0), stock(unit="м", sku="2", price=5),
                        *sales(unit="м", sku="2"), receipt(0, unit="м", sku="2"))
        self.assertEqual(r["totals"]["budget"], 900)
        self.assertEqual({p["sku"]: p["unit"] for p in r["items"]}, {"0001": "шт", "2": "м"})

    def test_monday_required_and_review_bounds(self):
        path = self.source(stock(), *sales())
        for when, review in ((day(1), 7), ("2026-02-31", 7), (AS_OF, 0), (AS_OF, 91), (AS_OF, 1.5)):
            with self.subTest(when=when, review=review), self.assertRaises(ValueError):
                dp.analyze(path, when, review=review)

    def test_missing_and_duplicate_snapshots(self):
        for data in ([], sales(), [stock(), stock(), *sales()], [stock(when=day(-1)), *sales()]):
            with self.subTest(data=data), self.assertRaises(ValueError):
                self.report(*data)

    def test_bad_sales_dates_and_duplicate_week(self):
        for when in (day(-8), day(0), day(7), day(-7), "07.12.2026"):
            with self.subTest(when=when), self.assertRaises(ValueError):
                self.report(stock(), *sales(), row("Продажа", when, 10, flag="Нет"))

    def test_invalid_deliveries(self):
        for incoming in (receipt(-1), receipt(0, 0), receipt(2, doc=""), receipt(4, doc="П1")):
            with self.subTest(incoming=incoming), self.assertRaises(ValueError):
                self.report(stock(), *sales(), receipt(0, doc="П1"), incoming)

    def test_wrong_unit_or_name(self):
        for change in ({"name": "Клапан"}, {"unit": "кг"}):
            with self.subTest(change=change), self.assertRaises(ValueError):
                self.report(stock(), *sales(**change))

    def test_mandatory_fields_and_type(self):
        for i in (0, 1, 2, 3, 4, 5, 7, 8, 9, 10, 11, 13):
            bad = stock()
            bad[i] = ""
            with self.subTest(field=HEADER[i]), self.assertRaises(ValueError):
                self.report(bad, *sales())
        bad = stock()
        bad[0] = "Возврат"
        with self.assertRaises(ValueError):
            self.report(bad, *sales())

    def test_missing_or_invalid_stockout(self):
        for flag in ("", "неизвестно"):
            rows = sales()
            rows[0][6] = flag
            with self.subTest(flag=flag), self.assertRaises(ValueError):
                self.report(stock(), *rows)

    def test_invalid_stock_policy(self):
        for change in ({"pack": 0}, {"pack": "0.1"}, {"minimum": -1}, {"lead": -1}, {"lead": 366},
                       {"lead": "1.5"}, {"safety": -1}, {"reserved": -1}, {"qty": -1},
                       {"price": -10}, {"price": "1,001"}, {"price": "NaN"}):
            with self.subTest(change=change), self.assertRaises(ValueError):
                self.report(stock(**change), *sales())

    def test_invalid_sales_quantities(self):
        for qty, unit in (("-1", "шт"), ("1.0001", "кг"), ("0,1", "шт"), ("1e3", "шт"), ("", "шт")):
            with self.subTest(qty=qty, unit=unit), self.assertRaises(ValueError):
                self.report(stock(unit=unit), *sales([qty] * 4, unit=unit))

    def test_one_currency_and_company(self):
        for change in ({"org": "Другая"}, {"currency": "USD"}):
            with self.subTest(change=change), self.assertRaises(ValueError):
                self.report(stock(**change), *sales())

    def test_header_and_width_checks(self):
        for header, data in ((HEADER[1:], stock()[1:]), (HEADER + ["Дата"], stock() + [""]),
                             (HEADER, stock()[:-1])):
            with self.subTest(header=header), self.assertRaises(ValueError):
                self.report(data, *sales(), header=header)

    def test_tsv_cp1251_local_date_grouped_number(self):
        p = self.one(stock(price="1\u00a0000,25", when="14.12.2026"), *sales(),
                     sep="\t", encoding="cp1251")
        self.assertEqual(p["amount"], D("70017.50"))

    def test_quoted_csv_and_optional_org_currency(self):
        title = 'Труба "М, 25"'
        rows = [stock(name=title), *sales(name=title), stock(sku="1"), *sales(sku="1")]
        r = self.report(*(x[:15] for x in rows), sep=",", encoding="utf-8-sig", header=HEADER[:15])
        self.assertEqual({p["sku"]: p["name"] for p in r["items"]}, {"0001": title, "1": "Фильтр"})

    def test_cli_summary_hides_identifiers_preserves_source(self):
        private = dict(name="PRIVATE_NAME", sku="PRIVATE_SKU", org="PRIVATE_ORG")
        path = self.source(stock(supplier="PRIVATE_SUPPLIER", **private), *sales(**private),
                           receipt(1, doc="PRIVATE_DOC", **private))
        before = path.read_bytes()
        cmd = self.command(path, "--top", "0", "--review", "10")
        self.assertEqual(cmd.returncode, 0, cmd.stderr)
        self.assertNotIn("PRIVATE", cmd.stdout + cmd.stderr)
        data = json.loads(cmd.stdout)
        self.assertEqual(D(str(data["totals"]["budget"])), 900)
        self.assertEqual(before, path.read_bytes())

    def test_cli_bad_input_does_not_create_output(self):
        target = self.root / "bad.xlsx"
        cmd = self.command(self.source(stock(), stock(), *sales()), "--xlsx", str(target))
        self.assertNotEqual(cmd.returncode, 0)
        self.assertFalse(target.exists())

    def test_randomized_reference_100_datasets(self):
        # Independent rational reference. Examine balance at each time from scratch.
        rng = random.Random(20261217)
        for trial in range(100):
            review, lead = rng.randint(1, 20), rng.randint(0, 20)
            qty, reserved, safety = rng.randint(0, 200), rng.randint(0, 75), rng.randint(0, 40)
            pack, minimum, cents = rng.randint(1, 24), rng.randint(0, 90), rng.randint(1, 100000)
            history = [rng.randint(0, 160) for _ in range(rng.randint(12, 23))]
            incoming = [(rng.randint(0, lead + review + 2), rng.randint(1, 150))
                        for _ in range(rng.randint(0, 7))]
            data = [stock(qty, lead, reserved, safety, pack, minimum, D(cents) / 100),
                    *sales(history), *(receipt(d, n, str(i)) for i, (d, n) in enumerate(incoming))]
            errors = {}
            for w in (4, 8):
                forecasts = [F(sum(history[t-w:t]), w) for t in range(-4, 0)]
                errors[w] = sum(abs(a - b) for a, b in zip(forecasts, history[-4:])) / 4
            best = min(errors, key=errors.get)
            weekly = F(sum(history[-best:]), best)
            balances = [qty - reserved + sum(n for when, n in incoming if when <= t) - weekly * (t + 1) / 7
                        for t in range(lead + review)]
            gap = -min([0] + balances[:lead])
            need = max(0, safety - min(balances[lead:]))
            order = ceil(F(max(minimum, need)) / pack) * pack if need > 0 else 0
            breach = next((day(i) for i, x in enumerate(balances[lead:]) if x < safety), "")
            low = next((day(i) for i, x in enumerate(balances[:lead]) if x < 0), "")
            with self.subTest(trial=trial):
                p = self.one(*data, review=review)
                self.assertEqual((p["deadline"], p["shortage_date"]), (breach, low))
                self.assertEqual((p["order"], p["amount"] * 100), (order, order * cents))
                expected = dict(weekly=weekly, mae4=errors[4], mae8=errors[8], gap=gap, need=need,
                                demand=weekly * (lead + review) / 7, closing=balances[-1] + order)
                for k, v in expected.items():
                    self.assertLess(abs(F(p[k]) - v), F(1, 10**16), k)
                rng.shuffle(data)
                q = self.one(*data, review=review)
                for k in (*expected, "order", "amount", "deadline", "shortage_date"):
                    self.assertEqual(p[k], q[k], k)

    @unittest.skipUnless(openpyxl, "Requires Excel extras")
    def test_xlsx_sheet_dates_and_formula_rejection(self):
        path = self.root / "input.xlsx"
        wb = openpyxl.Workbook()
        self.addCleanup(wb.close)
        ws = wb.create_sheet("Спрос")
        ws.append(HEADER)
        for record in [stock(price=12.50), *sales(), receipt(0)]:
            record[1] = date.fromisoformat(record[1])
            ws.append(record)
        wb.save(path)
        with self.assertRaises(ValueError):
            dp.analyze(path, AS_OF)
        r = dp.analyze(path, AS_OF, sheet="Спрос")
        self.assertEqual(r["totals"]["budget"], 750)
        ws["F3"] = "=1+1"
        wb.save(path)
        with self.assertRaises(ValueError):
            dp.analyze(path, AS_OF, sheet="Спрос")

    @unittest.skipUnless(openpyxl, "Requires Excel extras")
    def test_xlsx_six_sheets_and_literal_values(self):
        path = self.root / "report.xlsx"
        opts = {"name": "https://example.org"}
        r = self.report(stock(supplier="=2+2", **opts), *sales(**opts), receipt(0, **opts))
        dp.export(path, r)
        book = openpyxl.load_workbook(path)
        self.addCleanup(book.close)
        self.assertEqual(book.sheetnames, ["Обзор", "План закупок", "Прогноз", "История", "В пути", "Проверка"])
        cells = [c for ws in book for line in ws for c in line]
        self.assertFalse(any(c.data_type == "f" or c.hyperlink for c in cells))
        for text in ("=2+2", "https://example.org", "0001"):
            self.assertIn(text, [c.value for c in cells])

    @unittest.skipUnless(openpyxl, "Requires Excel extras")
    def test_xlsx_no_plannable_items(self):
        path = self.root / "review.xlsx"
        dp.export(path, self.report(stock(), *sales([10, 20])))
        book = openpyxl.load_workbook(path)
        self.addCleanup(book.close)
        self.assertFalse(any(c.data_type == "e" for ws in book for line in ws for c in line))

    @unittest.skipUnless(openpyxl, "Requires Excel extras")
    def test_output_extension_and_existing_file_protected(self):
        path = self.root / "existing.xlsx"
        path.write_bytes(b"original")
        r = self.report(stock(), *sales())
        with self.assertRaises((ValueError, FileExistsError)):
            dp.export(path, r)
        self.assertEqual(path.read_bytes(), b"original")
        with self.assertRaises(ValueError):
            dp.export(self.root / "bad.txt", r)


if __name__ == "__main__":
    unittest.main(verbosity=2)
