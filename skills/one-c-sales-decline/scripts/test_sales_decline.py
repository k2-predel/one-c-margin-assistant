"""Synthetic checks. Run python -B scripts/test_sales_decline.py."""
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

SCRIPTS = Path(__file__).resolve().parent
sys.path.insert(0, str(SCRIPTS))
import sales_decline as sd

try:
    import openpyxl
    import xlsxwriter
except ImportError:
    openpyxl = None


B0, B1, C0, C1 = DATES = ("2026-10-01", "2026-10-30", "2026-11-01", "2026-11-30")
HEADER = ("Дата;Код строки;Документ;Клиент;Артикул;Номенклатура;Единица;Операция;"
          "Количество;Выручка без НДС;Скидка;Дефицит;Валюта;Организация").split(";")
EFFECTS = ("volume", "price", "discount", "lost_customer", "new_customer",
           "lost_pair", "new_pair", "refund")
RETURN = "Возврат"


def row(code, day=B0, qty=10, amount=1000, discount=0, *, customer="Север", sku="0001",
        name="Фильтр", unit="шт", doc=None, operation="Продажа", stockout="нет",
        currency="RUB", company="Завод"):
    return [day, str(code), "Д-" + str(code) if doc is None else doc, customer, sku, name,
            unit, operation, qty, amount, discount, stockout, currency, company]


def pairs(report):
    return {(p["customer"], p["sku"]): p for p in report["pairs"]}


class SalesDecline(unittest.TestCase):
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

    def report(self, *rows, **opts):
        return sd.analyze(self.source(*rows, **opts), *DATES)

    def command(self, src, *opts):
        return subprocess.run([sys.executable, "-X", "utf8", "-B", str(SCRIPTS / "sales_decline.py"),
                               str(src), "--base-start", B0, "--base-end", B1,
                               "--start", C0, "--end", C1, *opts],
                              capture_output=True, encoding="utf-8", timeout=30)

    def reconcile(self, report):
        t = report["totals"]
        self.assertEqual({f["key"]: f["value"] for f in report["factors"]},
                         {k: t[k] for k in EFFECTS})
        for key in ("products", "customers", "pairs"):
            for entry in report[key]:
                self.assertEqual(entry["base"], entry["base_sales"] - entry["base_returns"])
                self.assertEqual(entry["current"], entry["sales"] - entry["returns"])
                self.assertEqual(entry["delta"], entry["current"] - entry["base"])
                self.assertEqual(entry["delta"], sum(entry[k] or 0 for k in EFFECTS))
            for k in EFFECTS + ("base", "current", "delta", "base_sales", "sales", "base_returns", "returns"):
                self.assertEqual(t[k] or 0, sum(item[k] or 0 for item in report[key]), (key, k))
        self.assertEqual(t["delta"], sum(t[k] or 0 for k in EFFECTS))
        self.assertEqual(t["delta"], t["current"] - t["base"])

    def test_published_example_and_reconciliation(self):
        r = sd.analyze(SCRIPTS.parent / "sample.csv", '2026-10-05', '2026-11-01', '2026-11-02', '2026-11-29')
        t = r["totals"]
        self.assertEqual((t["base"], t["current"], t["delta"], t["rate"]),
                         (1000000, 750000, -250000, D("-.25")))
        self.assertEqual([t[k] for k in EFFECTS],
                         [-80000, 5000, -20000, -200000, 90000, -50000, 30000, -25000])
        for view in ("customers", "products", "pairs"):
            self.assertEqual(sum(row["delta"] for row in r[view]), t["delta"])
        self.assertEqual({row["doc"] for row in r["rows"] if row["stockout"]}, {"РТ-204"})

    def test_period_endpoints_included_gap_and_outside_ignored(self):
        r = self.report(row(1), row(2, B1), row(3, C0), row(4, C1, amount=500),
                        row(5, "2026-09-30"), row(6, "2026-10-31"), row(7, "2026-12-01"))
        self.assertEqual({x["id"] for x in r["rows"]}, {"1", "2", "3", "4"})
        self.assertEqual((r["totals"]["base"], r["totals"]["current"]), (2000, 1500))
        self.assertEqual(r["totals"]["rate"], D("-.25"))

    def test_all_eight_signed_factors_and_three_views(self):
        r = self.report(row(1, B0, 10, 950, 50), row(2, C1, 6, 570, 90),
                        row(3, B1, 1, 150, customer="Восток"),
                        row(4, C0, 1, 220, customer="Запад"),
                        row(5, B1, 1, 110, sku="2"), row(6, C0, 1, 80, sku="3"),
                        row(7, B1, 1, 20, operation=RETURN), row(8, C1, 1, 35, operation=RETURN))
        t = r["totals"]
        self.assertTrue(r["discounts"])
        self.assertEqual([t[k] for k in EFFECTS], [-400, 60, -40, -150, 220, -110, 80, -15])
        self.assertEqual((t["base"], t["current"], t["delta"]), (1190, 835, -355))
        self.assertEqual((len(r["customers"]), len(r["products"]), len(r["pairs"])), (3, 3, 5))
        self.reconcile(r)

    def test_no_discount_column_means_realized_price(self):
        r = self.report(row(1)[:10], row(2, C0, 5, 350)[:10], header=HEADER[:10])
        t = r["totals"]
        self.assertFalse(r["discounts"])
        self.assertIsNone(t["discount"])
        self.assertIsNone(r["pairs"][0]["discount"])
        self.assertEqual((t["volume"], t["price"], t["delta"]), (-500, -150, -650))
        self.reconcile(r)

    def test_unchanged_sales(self):
        t = self.report(row(1), row(2, C0))["totals"]
        self.assertEqual([t[k] for k in EFFECTS], [0] * 8)
        self.assertEqual((t["delta"], t["rate"]), (0, 0))

    def test_growth_can_mask_a_price_decline(self):
        t = self.report(row(1), row(2, C0, 15, 1200))["totals"]
        self.assertEqual((t["volume"], t["price"], t["delta"], t["rate"]), (500, -300, 200, D(".2")))

    def test_discount_only_not_deducted_twice(self):
        t = self.report(row(1, amount=900, discount=100), row(2, C0, 10, 700, 300))["totals"]
        self.assertEqual((t["price"], t["volume"], t["discount"], t["delta"]), (0, 0, -200, -200))

    def test_weighted_price_and_multiple_lines_per_document(self):
        p = self.report(row(1, B0, 1, 80, 20, doc="Д"), row(2, B0, 3, 600, doc="Д"),
                        row(3, C0, 2, 300))["pairs"][0]
        self.assertEqual((p["base_price"], p["unit_price"]), (175, 150))
        self.assertEqual((p["volume"], p["price"], p["discount"]), (-350, -50, 20))

    def test_volume_uses_unrounded_base_price(self):
        t = self.report(row(1, B0, 3, 1), row(2, C0, 3003, 1001))["totals"]
        self.assertEqual((t["volume"], t["price"]), (1000, 0))

    def test_positive_and_negative_half_kopeck_ties(self):
        for qty, expected in ((3, D("0.51")), (1, D("-0.51"))):
            with self.subTest(qty=qty):
                t = self.report(row(1, B0, 2, "1,01"), row(2, C0, qty, "1.01"))["totals"]
                self.assertEqual((t["volume"], t["price"]), (expected, -expected))

    def test_fractional_quantity(self):
        p = self.report(row(1, B0, "1,250", 250, unit="кг"),
                        row(2, C1, "0.625", 120, unit="кг"))["pairs"][0]
        self.assertEqual((p["volume"], p["price"], p["qty"]), (-125, -5, D(".625")))

    def test_pair_level_changes_not_average_price_mix(self):
        r = self.report(row(1, B0, 5, 500), row(2, C1, 1, 100),
                        row(3, B0, 1, 10, customer="Юг"), row(4, C1, 5, 50, customer="Юг"))
        p = r["products"][0]
        self.assertEqual((p["base_qty"], p["qty"], p["price"], p["volume"]), (6, 6, 0, -360))
        self.reconcile(r)

    def test_one_sided_sales_use_actual_revenue_with_discount(self):
        t = self.report(row(1, B0, 3, 250, 50), row(2, C1, 3, 260, 40, customer="Юг"))["totals"]
        self.assertEqual((t["lost_customer"], t["new_customer"], t["discount"]), (-250, 260, 0))
        self.assertEqual((t["lost_pair"], t["new_pair"]), (0, 0))

    def test_same_customer_entirely_different_basket(self):
        t = self.report(row(1), row(2, C0, 8, 950, sku="2"))["totals"]
        self.assertEqual((t["lost_pair"], t["new_pair"]), (-1000, 950))
        self.assertEqual((t["lost_customer"], t["new_customer"]), (0, 0))

    def test_returns_do_not_change_sold_qty_or_price(self):
        r = self.report(row(1), row(2, C0), row(3, C1, 3, 300, operation=RETURN))
        p = r["pairs"][0]
        self.assertEqual((p["base_qty"], p["qty"], p["price"], p["refund"]), (10, 10, 0, -300))
        self.assertEqual(next(x["net"] for x in r["rows"] if x["id"] == "3"), -300)
        self.reconcile(r)

    def test_return_is_not_a_repeat_order(self):
        t = self.report(row(1), row(2, C0, 1, 100, operation=RETURN, sku="2"))["totals"]
        self.assertEqual((t["lost_customer"], t["lost_pair"], t["refund"]), (-1000, 0, -100))
        self.assertEqual((t["delta"], t["rate"]), (-1100, D("-1.1")))

    def test_return_only_in_base_period(self):
        t = self.report(row(1, B0, 1, 200, operation=RETURN), row(2, C1))["totals"]
        self.assertEqual((t["refund"], t["new_customer"], t["delta"]), (200, 1000, 1200))
        self.assertIsNone(t["rate"])

    def test_return_only_both_periods(self):
        r = self.report(row(1, B0, 2, 200, operation=RETURN), row(2, C0, 1, 75, operation=RETURN))
        self.assertEqual((r["totals"]["refund"], r["totals"]["delta"]), (125, 125))
        self.assertIsNone(r["pairs"][0]["base_price"])
        self.assertIsNone(r["pairs"][0]["unit_price"])
        self.reconcile(r)

    def test_net_zero_base_has_no_percentage(self):
        t = self.report(row(1), row(2, B1, operation=RETURN), row(3, C1))["totals"]
        self.assertEqual(t["base"], 0)
        self.assertIsNone(t["rate"])

    def test_free_unit_is_a_sale(self):
        t = self.report(row(1, B0, 1, 0, 100), row(2, C0, 1, 100))["totals"]
        self.assertEqual((t["price"], t["discount"], t["new_customer"]), (0, 100, 0))

    def test_stockout_unknown_distinct_from_no(self):
        r = self.report(row(1, stockout=""), row(2, C0, stockout="нет"), row(3, C1, stockout="да"))
        self.assertEqual({v["id"]: v["stockout"] for v in r["rows"]}, {"1": None, "2": False, "3": True})

    def test_unequal_periods_flagged(self):
        r = sd.analyze(self.source(row(1), row(2, C0)), B0, B1, C0, "2026-11-06")
        self.assertTrue(r["checks"])

    def test_missing_period(self):
        for data in ([], [row(1)], [row(2, C0)]):
            with self.subTest(data=data), self.assertRaises(ValueError):
                self.report(*data)

    def test_overlapping_or_reversed_dates(self):
        f = self.source(row(1), row(2, C0))
        for periods in ((B0, B1, B1, C1), (C0, C1, B0, B1), (B1, B0, C0, C1),
                        (B0, B1, C1, C0), ("2026-09-31", B1, C0, C1)):
            with self.subTest(periods=periods), self.assertRaises(ValueError):
                sd.analyze(f, *periods)

    def test_invalid_date(self):
        with self.assertRaises(ValueError):
            self.report(row(1), row(2, C0), row(3, "31.11.2026"))

    def test_duplicate_line_id(self):
        with self.assertRaises(ValueError):
            self.report(row(1), row(1, C0, customer="Юг"))

    def test_fixed_name_and_unit(self):
        for update in ({"name": "Труба"}, {"unit": "кг"}):
            with self.subTest(update=update), self.assertRaises(ValueError):
                self.report(row(1), row(2, C0, **update))

    def test_empty_required_fields_and_discount_column(self):
        for i in range(11):
            bad = row(3)
            bad[i] = " "
            with self.subTest(field=HEADER[i]), self.assertRaises(ValueError):
                self.report(row(1), row(2, C0), bad)

    def test_currency_and_company(self):
        for update in ({"currency": "EUR"}, {"company": "Юг"}):
            with self.subTest(update=update), self.assertRaises(ValueError):
                self.report(row(1), row(2, C0, **update))

    def test_invalid_operation_or_flag(self):
        for update in ({"operation": "Списание"}, {"stockout": "вероятно"}):
            with self.subTest(update=update), self.assertRaises(ValueError):
                self.report(row(1), row(2, C1, **update))

    def test_return_amounts_are_positive_and_have_no_discount(self):
        for update in ({"amount": -100}, {"discount": 10}, {"qty": -1}):
            with self.subTest(update=update), self.assertRaises(ValueError):
                self.report(row(1), row(2, C1, operation=RETURN, **update))

    def test_invalid_quantities(self):
        for qty, unit in ((0, "шт"), (-1, "шт"), ("1.5", "шт"), ("1.0001", "кг"), ("NaN", "л")):
            with self.subTest(qty=qty), self.assertRaises(ValueError):
                self.report(row(1, unit=unit), row(2, C0, qty, unit=unit))

    def test_invalid_money(self):
        for field in ("amount", "discount"):
            for v in ("1,001", "-1", "1 2 3", "1e3", "NaN"):
                with self.subTest(field=field, value=v), self.assertRaises(ValueError):
                    self.report(row(1), row(2, C0, **{field: v}))

    def test_header_and_width_checks(self):
        for header, data in ((HEADER[1:], row(1)[1:]), (HEADER + ["Документ"], row(1) + ["1"]),
                             (HEADER, row(1)[:-1])):
            with self.subTest(header=header), self.assertRaises(ValueError):
                self.report(data, row(2, C0), header=header)

    def test_tsv_cp1251_local_date_grouping_spaces(self):
        r = self.report(row(1, "01.10.2026", amount="1\u00a0000,25"),
                        row(2, "30.11.2026", amount="1 010,50"), sep="\t", encoding="cp1251")
        self.assertEqual(r["totals"]["delta"], D("10.25"))

    def test_csv_quotes_and_text_identifiers(self):
        name = 'Гайка "М, Б"'
        r = self.report(row("0001", name=name), row("1", C1, name=name, sku="1"), sep=",", encoding="utf-8-sig")
        self.assertEqual({x["sku"] for x in r["products"]}, {"1", "0001"})
        self.assertEqual({x["name"] for x in r["rows"]}, {name})

    def test_cli_summary_hides_private_fields_preserves_input(self):
        data = [row("PRIVATE" + d, d, customer="PRIVATE_C", company="PRIVATE_ORG",
                    name="PRIVATE_NAME", sku="PRIVATE_SKU") for d in (B0, C1)]
        src = self.source(*data)
        before = src.read_bytes()
        p = self.command(src, "--top", "0")
        self.assertEqual(p.returncode, 0, p.stderr)
        self.assertNotIn("PRIVATE", p.stdout + p.stderr)
        result = json.loads(p.stdout)
        self.assertFalse(result.get("rows"))
        self.assertEqual(D(str(result["totals"]["delta"])), 0)
        self.assertEqual(src.read_bytes(), before)

    def test_cli_rejects_bad_input_before_export(self):
        path = self.root / "bad.xlsx"
        result = self.command(self.source(row(1), row(1, C0)), "--xlsx", str(path))
        self.assertNotEqual(result.returncode, 0)
        self.assertFalse(path.exists())

    def test_random_reference_100_datasets_and_shuffled_input(self):
        # Independent reference in integer kopecks. Round half away from zero by division.
        rng = random.Random(17122026)
        for trial in range(100):
            rows, ledger = [], {}
            buyers = [set(), set()]
            for customer in ("Север", "Юг", "Запад", "Восток"):
                for sku in ("1", "2", "3"):
                    entries = []
                    for i, day in enumerate((B0, C1)):
                        sold = revenue = rebate = refund = 0
                        # Guarantee nonempty periods while allowing churn and returns only.
                        orders = rng.randrange(3) if sku != "1" or customer != "Юг" else 1
                        for _ in range(orders):
                            buyers[i].add(customer)
                            q, amt, disc = rng.randint(1, 50), rng.randint(1, 80000), rng.randrange(1500)
                            rows.append(row(len(rows), day, q, D(amt) / 100, D(disc) / 100,
                                            customer=customer, sku=sku))
                            sold, revenue, rebate = sold + q, revenue + amt, rebate + disc
                        if rng.randrange(4) == 0:
                            refund = rng.randint(1, 10000)
                            rows.append(row(len(rows), day, 1, D(refund) / 100, customer=customer,
                                            sku=sku, operation=RETURN))
                        entries.append((sold, revenue, rebate, refund))
                    if any(any(e) for e in entries):
                        ledger[customer, sku] = entries
            with self.subTest(trial=trial):
                r = self.report(*rows)
                self.reconcile(r)
                detail = pairs(r)
                self.assertEqual(set(detail), set(ledger))
                for key, ((q0, s0, d0, r0), (q1, s1, d1, r1)) in ledger.items():
                    expected = dict.fromkeys(EFFECTS, 0)
                    expected["refund"] = r0 - r1
                    if q0 and q1:
                        num = (q1 - q0) * (s0 + d0)
                        v = (2 * abs(num) + q0) // (2 * q0) * (-1 if num < 0 else 1)
                        expected.update(volume=v, price=s1 + d1 - s0 - d0 - v, discount=d0 - d1)
                    elif q0:
                        expected["lost_pair" if key[0] in buyers[1] else "lost_customer"] = -s0
                    elif q1:
                        expected["new_pair" if key[0] in buyers[0] else "new_customer"] = s1
                    expected.update(base=s0 - r0, current=s1 - r1)
                    self.assertEqual({k: detail[key][k] * 100 for k in expected}, expected, key)
                rng.shuffle(rows)
                again = self.report(*rows)
                self.assertEqual(r["totals"], again["totals"])
                self.assertEqual(detail, pairs(again))

    @unittest.skipUnless(openpyxl, "Requires Excel extras")
    def test_xlsx_sheet_selection_dates_and_formula_rejection(self):
        path = self.root / "input.xlsx"
        wb = openpyxl.Workbook()
        self.addCleanup(wb.close)
        ws = wb.create_sheet("Продажи")
        ws.append(HEADER)
        ws.append(row("0001", date(2026, 10, 1), amount=150.25))
        ws.append(row("0002", date(2026, 11, 30), amount=100.50))
        wb.save(path)
        with self.assertRaises(ValueError):
            sd.analyze(path, *DATES)
        r = sd.analyze(path, *DATES, sheet="Продажи")
        self.assertEqual(r["totals"]["delta"], D("-49.75"))
        ws["J2"] = "=10+12"
        wb.save(path)
        with self.assertRaises(ValueError):
            sd.analyze(path, *DATES, sheet="Продажи")

    @unittest.skipUnless(openpyxl, "Requires Excel extras")
    def test_xlsx_literal_text_and_sheets(self):
        dest = self.root / "Отчёт.xlsx"
        r = self.report(row(1, customer="=2+2", name="https://example.org"),
                        row(2, C0, name="https://example.org"))
        sd.export(dest, r)
        book = openpyxl.load_workbook(dest)
        self.addCleanup(book.close)
        self.assertEqual(book.sheetnames, ["Обзор", "Клиенты", "Товары", "Клиент и товар",
                                           "Операции", "Проверка"])
        self.assertFalse(any(c.data_type == "f" or c.hyperlink for ws in book for cells in ws for c in cells))
        values = [c.value for cells in book["Операции"] for c in cells]
        for text in ("=2+2", "https://example.org", "0001"):
            self.assertIn(text, values)

    @unittest.skipUnless(openpyxl, "Requires Excel extras")
    def test_xlsx_negative_base_and_missing_discounts(self):
        r = self.report(row(1, operation=RETURN)[:10], row(2, C0)[:10], header=HEADER[:10])
        path = self.root / "returns.xlsx"
        sd.export(path, r)
        wb = openpyxl.load_workbook(path)
        self.addCleanup(wb.close)
        self.assertFalse(any(c.data_type == "e" for ws in wb for cells in ws for c in cells))

    @unittest.skipUnless(openpyxl, "Requires Excel extras")
    def test_xlsx_protect_existing_file_wrong_extension(self):
        r = self.report(row(1), row(2, C0))
        dest = self.root / "existing.xlsx"
        dest.write_bytes(b"preserve")
        with self.assertRaises((FileExistsError, ValueError)):
            sd.export(dest, r)
        self.assertEqual(dest.read_bytes(), b"preserve")
        with self.assertRaises(ValueError):
            sd.export(self.root / "bad.txt", r)


if __name__ == "__main__":
    unittest.main(verbosity=2)
