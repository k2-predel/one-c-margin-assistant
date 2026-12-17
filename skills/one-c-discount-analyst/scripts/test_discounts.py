"""Checks on synthetic data only. Run python -B scripts/test_discounts.py."""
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
from fractions import Fraction
from pathlib import Path

SCRIPTS = Path(__file__).resolve().parent
sys.path.insert(0, str(SCRIPTS))
from discounts import analyze, export

try:
    import openpyxl
    import xlsxwriter
except ImportError:
    openpyxl = None


HEADER = ("Организация;Валюта;Дата;Операция;Документ;Строка;Код продажи;Менеджер;"
          "Клиент;Товар;Единица;Количество;Цена по прайсу;Цена продажи;"
          "Себестоимость единицы;Лимит скидки %;Согласовано %;Основание").split(";")
AS_OF = "2026-11-30"
SALE, RETURN = "Продажа", "Возврат"
SHEETS = ["Обзор", "Менеджеры", "Клиенты", "Товары", "Сделки", "Операции", "Проверка"]


def sale(code="С1", *, when="2026-11-05", doc="Р-1", line="1", manager="Ирина",
         customer="Агро", product="Насос", unit="шт", qty=10, listed=100, price=80,
         cost=60, limit=10, approved="", reason="", company="Завод", currency="RUB"):
    return [company, currency, when, SALE, doc, line, code, manager, customer, product,
            unit, qty, listed, price, cost, limit, approved, reason]


def back(code="С1", *, when="2026-11-12", doc="В-1", line="1", qty=2):
    return ["Завод", "RUB", when, RETURN, doc, line, code, "", "", "", "", qty] + [""] * 6


def rounded(numerator, denominator):
    """Nearest integer, with exact ties rounded away from zero."""
    q, r = divmod(abs(numerator), denominator)
    return (q + (2 * r >= denominator)) * (-1 if numerator < 0 else 1)


def reference(qty, listed, price, cost, limit, approved, drop):
    """Inputs in thousandths, kopecks and basis points. No floating point or Decimal."""
    cap = approved if approved is not None else limit
    floor = rounded(listed * (10000 - cap), 10000) if cap is not None else None
    adjust = bool(qty and floor is not None and price < floor)
    gross, revenue, expense = [rounded(x * qty, 1000) for x in (listed, price, cost)]
    target = rounded(floor * qty, 1000) if adjust else revenue
    profit, target_profit = revenue - expense, target - expense
    stress = rounded(target_profit * (10000 - drop), 10000) if adjust else profit
    discount = max(0, gross - revenue)
    return dict(gross=gross, revenue=revenue, cost=expense, profit=profit,
                discount=discount, premium=max(0, revenue-gross), excess=target-revenue,
                unknown_discount=discount if cap is None else 0, loss=max(0, -profit),
                target_profit=target_profit, stress_profit=stress, stress_delta=stress-profit,
                active=int(qty > 0), violations=int(adjust), unknown=int(qty > 0 and cap is None),
                loss_count=int(profit < 0), approved=int(qty > 0 and approved is not None),
                full_returns=int(qty == 0))


class Discounts(unittest.TestCase):
    def setUp(self):
        temp = tempfile.TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        self.root = Path(temp.name)

    def source(self, *rows, header=HEADER, sep=";", encoding="utf-8"):
        path = self.root / ("input.tsv" if sep == "\t" else "input.csv")
        with path.open("w", newline="", encoding=encoding) as f:
            writer = csv.writer(f, delimiter=sep)
            writer.writerow(header)
            writer.writerows(rows)
        return path

    def report(self, *rows, start=None, cutoff=AS_OF, drop=10, **options):
        return analyze(self.source(*rows, **options), cutoff, from_date=start, volume_drop=drop)

    def command(self, path, *options):
        return subprocess.run([sys.executable, "-X", "utf8", "-B", str(SCRIPTS / "discounts.py"),
                               str(path), "--as-of", AS_OF, *options], capture_output=True,
                              encoding="utf-8", timeout=30)

    def test_fixed_volume_cap_and_demand_scenario(self):
        r = analyze(self.source(sale()), AS_OF)
        self.assertEqual((r["company"], r["currency"], r["volume_drop"]), ("Завод", "RUB", D(".1")))
        t = r["totals"]
        self.assertEqual((t["gross"], t["revenue"], t["cost"], t["profit"]), (1000, 800, 600, 200))
        self.assertEqual((t["discount"], t["discount_rate"], t["margin"]), (200, D(".2"), D(".25")))
        self.assertEqual((t["excess"], t["target_profit"], t["stress_profit"], t["stress_delta"]),
                         (100, 300, 270, 70))
        item = r["items"][0]
        self.assertEqual((item["limit"], item["floor"], item["target_price"]), (D(".1"), 90, 90))
        self.assertAlmostEqual(item["break_even_drop"], D(1) / 3, places=14)

    def test_discount_at_limit_preserves_actual_price(self):
        for price in (90, 93, 100, 110):
            with self.subTest(price=price):
                item = self.report(sale(price=price), drop=100)["items"][0]
                self.assertEqual((item["violations"], item["excess"], item["target_price"]), (0, 0, price))
                self.assertEqual(item["stress_profit"], item["profit"])
                self.assertIsNone(item["break_even_drop"])

    def test_high_volume_loss_can_reverse_the_scenario(self):
        t = self.report(sale(), drop=50)["totals"]
        self.assertEqual((t["target_profit"], t["stress_profit"], t["stress_delta"]), (300, 150, -50))

    def test_volume_drop_extremes_only_affect_excess_discounts(self):
        for drop, expected in ((0, 650), (100, 350)):
            t = self.report(sale(), sale("С2", doc="Р-2", price=95), drop=drop)["totals"]
            self.assertEqual(t["stress_profit"], expected)

    def test_loss_is_not_added_to_potential_gain(self):
        item = self.report(sale(cost=110))["items"][0]
        self.assertEqual((item["loss"], item["loss_count"], item["excess"]), (300, 1, 100))
        self.assertEqual((item["target_profit"], item["stress_profit"]), (-200, -180))
        self.assertIsNone(item["break_even_drop"])

    def test_loss_despite_no_discount(self):
        t = self.report(sale(price=100, cost=125))["totals"]
        self.assertEqual((t["profit"], t["loss"], t["violations"], t["stress_delta"]), (-250, 250, 0, 0))

    def test_free_item_has_no_margin(self):
        t = self.report(sale(price=0, cost=0, limit=100))["totals"]
        self.assertEqual((t["discount"], t["discount_rate"], t["violations"]), (1000, 1, 0))
        self.assertIsNone(t["margin"])

    def test_price_premium_does_not_cancel_discounts(self):
        t = self.report(sale(), sale("С2", doc="Р-2", price=125))["totals"]
        self.assertEqual((t["discount"], t["premium"], t["discount_rate"]), (200, 250, D(".1")))
        self.assertEqual(t["gross"] - t["discount"] + t["premium"], t["revenue"])

    def test_weighted_rates_and_loss_not_netted(self):
        t = self.report(sale(qty=1, price=0), sale("С2", doc="Р-2", qty=9, price=100))["totals"]
        self.assertEqual((t["discount_rate"], t["profit"], t["loss"]), (D(".1"), 300, 60))
        self.assertAlmostEqual(t["margin"], D(1) / 3, places=14)

    def test_unset_cap_is_not_a_zero_cap(self):
        r = self.report(sale(limit=""), sale("С2", doc="Р-2", limit=0))
        items = {i["id"]: i for i in r["items"]}
        self.assertIsNone(items["С1"]["limit"])
        self.assertIsNone(items["С1"]["floor"])
        self.assertEqual(items["С1"]["target_price"], 80)
        self.assertEqual(items["С2"]["floor"], 100)
        t = r["totals"]
        self.assertEqual((t["unknown"], t["unknown_discount"], t["violations"], t["excess"]), (1, 200, 1, 200))

    def test_individual_limit_replaces_default(self):
        for approved, floor, excess in ((25, 75, 0), (15, 85, 50), (0, 100, 200)):
            with self.subTest(approved=approved):
                i = self.report(sale(approved=approved, reason="Договор 11"))["items"][0]
                self.assertEqual((i["approved"], i["approved_limit"], i["approval"]),
                                 (1, D(approved) / 100, "Договор 11"))
                self.assertEqual((i["base_limit"], i["limit"], i["floor"], i["excess"]),
                                 (D(".1"), D(approved) / 100, floor, excess))

    def test_documented_cap_without_general_limit(self):
        t = self.report(sale(limit="", approved=20, reason="Соглашение"))["totals"]
        self.assertEqual((t["unknown"], t["approved"], t["violations"]), (0, 1, 0))

    def test_incomplete_approval_is_rejected(self):
        for row in (sale(approved=0), sale(approved=22, reason=" "), sale(reason="Акция")):
            with self.assertRaises(ValueError):
                self.report(row)

    def test_minimum_unit_price_rounded_before_multiplication(self):
        i = self.report(sale(listed="10.05", price="9.04", qty=100, cost=1))["items"][0]
        self.assertEqual((i["floor"], i["excess"]), (D("9.05"), 1))

    def test_net_quantity_before_rounding_monetary_amounts(self):
        r = self.report(sale(unit="кг", qty="1.500", listed="1.03", price="1.01", cost="0.55", limit=0),
                        back(qty="0.995"))
        i = r["items"][0]
        self.assertEqual((i["net_qty"], i["gross"], i["revenue"], i["cost"]),
                         (D(".505"), D(".52"), D(".51"), D(".28")))
        self.assertEqual(i["excess"], D(".01"))

    def test_signed_half_kopeck_in_stress_case(self):
        for cost, expected in (("0.99", "0.01"), ("1.01", "-0.01")):
            with self.subTest(cost=cost):
                item = self.report(sale(listed=1, price="0.90", cost=cost, limit=0, qty=1),
                                   drop=50)["items"][0]
                self.assertEqual(item["stress_profit"], D(expected))

    def test_fractional_drop_is_percentage_points(self):
        t = self.report(sale(), drop="12.35")
        self.assertEqual(t["volume_drop"], D(".1235"))
        self.assertEqual(t["totals"]["stress_profit"], D("262.95"))

    def test_return_before_sale_in_source_and_multiple_returns(self):
        r = self.report(back(qty=2), sale(), back(qty=3, doc="В-2"))
        i = r["items"][0]
        self.assertEqual((i["quantity"], i["returned"], i["net_qty"]), (10, 5, 5))
        self.assertEqual((i["revenue"], i["profit"], i["excess"]), (400, 100, 50))
        self.assertEqual(sum(e["quantity"] for e in r["rows"]), i["net_qty"])
        v = next(e for e in r["rows"] if e["doc"] == "В-1")
        self.assertEqual((v["row"], v["id"], v["kind"], v["quantity"]), (2, "С1", RETURN, -2))

    def test_same_day_return_with_matching_dimensions(self):
        row = back(when="2026-11-05")
        row[7:11] = sale()[7:11]
        self.assertEqual(self.report(row, sale())["totals"]["revenue"], 640)

    def test_full_returns_reset_counts_and_rates(self):
        r = self.report(sale(approved=5, reason="Скидка", cost=110), back(qty=10),
                        sale("С2", doc="Р-2", limit=""), back("С2", doc="В-2", qty=10))
        t = r["totals"]
        self.assertEqual(t["full_returns"], 2)
        for key in ("active", "violations", "loss_count", "approved", "unknown", "unknown_discount",
                    "profit", "revenue", "gross", "discount", "excess", "stress_profit"):
            self.assertEqual(t[key], 0, key)
        self.assertIsNone(t["discount_rate"])
        self.assertIsNone(t["margin"])

    def test_as_of_excludes_future_returns_and_sales(self):
        rows = (sale(), back(when=AS_OF), back(doc="В-2", when="2026-12-01"),
                sale("С2", doc="Р-2", when="2026-12-10"))
        r = self.report(*rows)
        self.assertEqual((r["start"], r["as_of"], r["skipped"]), ("2026-11-05", AS_OF, 2))
        self.assertEqual(r["totals"]["excess"], 80)
        self.assertEqual(self.report(*rows, cutoff="2026-11-29")["totals"]["excess"], 100)

    def test_selection_uses_sale_date_not_return_date(self):
        r = self.report(sale(when="2026-10-31"), back(), sale("С2", doc="Р-2", when="2026-11-01"),
                        sale("С3", doc="Р-3", when=AS_OF), start="2026-11-01")
        self.assertEqual({i["id"] for i in r["items"]}, {"С2", "С3"})
        self.assertEqual((r["totals"]["excess"], r["start"]), (200, "2026-11-01"))

    def test_doc_line_key_includes_kind(self):
        r = self.report(sale(doc="001"), back(doc="001"), sale("С2", doc="001", line="2"))
        self.assertEqual((len(r["rows"]), len(r["items"])), (3, 2))

    def test_duplicate_document_line_or_sale_code(self):
        for extra in (sale("С2"), sale(doc="Р-2"), sale(line="2")):
            with self.assertRaises(ValueError):
                self.report(sale(), extra)
        with self.assertRaises(ValueError):
            self.report(sale(), back(), back(qty=3))

    def test_return_missing_original(self):
        with self.assertRaises(ValueError):
            self.report(sale(), back("С2"))

    def test_return_chronology_and_amount(self):
        for rows in ((back(when="2026-11-04"),), (back(qty=11),),
                     (back(qty=6), back(doc="В-2", qty=5))):
            with self.assertRaises(ValueError):
                self.report(sale(), *rows)

    def test_return_with_conflicting_attributes(self):
        for index in range(7, 11):
            row = back()
            row[index] = "Несовпадение"
            with self.subTest(field=HEADER[index]), self.assertRaises(ValueError):
                self.report(sale(), row)

    def test_return_rejects_prices_and_terms(self):
        for index in range(12, 18):
            row = back()
            row[index] = "0"
            with self.subTest(field=HEADER[index]), self.assertRaises(ValueError):
                self.report(sale(), row)

    def test_mixed_company_or_currency(self):
        for options in (dict(company="Фабрика"), dict(currency="USD")):
            with self.assertRaises(ValueError):
                self.report(sale(), sale("С2", doc="Р-2", **options))

    def test_header_and_shape(self):
        for header, row in ((HEADER[1:], sale()[1:]), (HEADER + ["Товар"], sale() + ["Дубль"]),
                            (HEADER, sale()[:-1]), (HEADER, sale() + ["Лишнее"])):
            with self.assertRaises(ValueError):
                self.report(row, header=header)

    def test_missing_mandatory_fields(self):
        for i in range(15):
            row = sale()
            row[i] = ""
            with self.subTest(field=HEADER[i]), self.assertRaises(ValueError):
                self.report(row)

    def test_invalid_operation_or_dates(self):
        row = sale()
        row[3] = "Оплата"
        for record in (row, sale(when="31.11.2026")):
            with self.assertRaises(ValueError):
                self.report(record)
        for cutoff, start in (("2026-11-31", None), (AS_OF, "2026-12-01"), (AS_OF, "2026-11")):
            with self.assertRaises(ValueError):
                self.report(sale(), cutoff=cutoff, start=start)

    def test_empty_input_or_no_matching_sales(self):
        for rows in ((), (back(),), (sale(when="2026-12-01"),)):
            with self.assertRaises(ValueError):
                self.report(*rows)

    def test_invalid_money(self):
        for v in ("-1", "+1", "NaN", "1e3", "10.001", "1 00", "1,20.2"):
            for k in ("listed", "price", "cost"):
                with self.subTest(field=k, value=v), self.assertRaises(ValueError):
                    self.report(sale(**{k: v}))
        with self.assertRaises(ValueError):
            self.report(sale(listed=0))

    def test_invalid_unit_quantities_on_sale_and_return(self):
        for v in (0, -1, "0.25", "1.0001"):
            with self.assertRaises(ValueError):
                self.report(sale(qty=v))
            with self.assertRaises(ValueError):
                self.report(sale(), back(qty=v))
        with self.assertRaises(ValueError):
            self.report(sale(unit="м", qty="1.0001"))

    def test_invalid_percentages(self):
        for v in ("-1", "100.01", "NaN", "0.001"):
            for row in (sale(limit=v), sale(approved=v, reason="Договор")):
                with self.assertRaises(ValueError):
                    self.report(row)
            with self.assertRaises(ValueError):
                self.report(sale(), drop=v)

    def test_tsv_cp1251_local_numbers_and_dates(self):
        r = self.report(sale(when="5.11.2026", listed="1\u00a0000,50", price="900,45",
                             cost="500,40", limit="10,00"), sep="\t", encoding="cp1251")
        self.assertEqual((r["totals"]["profit"], r["totals"]["excess"]), (D("4000.50"), 0))

    def test_bom_reordered_header_quoted_fields_leading_zeros(self):
        customer = 'ООО "Содружество, Юг"'
        row = sale("0007", customer=customer, line="001")
        r = self.report(row[::-1], header=HEADER[::-1], sep=",", encoding="utf-8-sig")
        i = r["items"][0]
        self.assertEqual((i["id"], i["customer"], i["line"]), ("0007", customer, "001"))

    def test_portfolio_only_includes_repriced_items(self):
        t = self.report(sale(), sale("С2", doc="Р-2", price=100, qty=500))["totals"]
        self.assertAlmostEqual(t["portfolio_drop"], D(1) / D(3), places=24)

    def test_threshold_undefined_on_loss_or_no_repricing(self):
        for row in (sale(cost=90), sale(price=100), sale(limit="")):
            self.assertIsNone(self.report(row)["totals"]["portfolio_drop"])

    def test_sample_two_demand_scenarios(self):
        for drop, result in [(10, 3900), (15, -4400)]:
            r = analyze(SCRIPTS.parent / "sample.csv", AS_OF, "2026-11-01", drop)
            t = r["totals"]
            self.assertEqual((t["profit"], t["excess"], t["stress_delta"]), (182000, 20500, result))
            self.assertAlmostEqual(t["portfolio_drop"], D(20500) / 166000, places=24)
            s = next(x for x in r["items"] if x["id"] == "S-06")
            self.assertAlmostEqual(s["break_even_drop"], D(1) / 30, places=24)

    def test_skipped_limit_columns_are_unknown(self):
        t = self.report(sale()[:15], header=HEADER[:15])["totals"]
        self.assertEqual((t["unknown"], t["unknown_discount"], t["excess"]), (1, 200, 0))

    @unittest.skipUnless(openpyxl, "Requires Excel extras")
    def test_excel_percent_formats(self):
        path = self.root / "limits.xlsx"
        wb = openpyxl.Workbook()
        self.addCleanup(wb.close)
        ws = wb.active
        ws.append(HEADER)
        ws.append(sale(limit=0.1, approved=0.125, reason="Д-5"))
        ws["P2"].number_format = "0%"
        ws["Q2"].number_format = "0.00%"
        wb.save(path)
        r = analyze(path, AS_OF)["items"][0]
        self.assertEqual((r["base_limit"], r["limit"], r["excess"]), (D(".1"), D(".125"), 75))

    def compare_ledger(self, actual, entries):
        counts = {"active", "violations", "unknown", "approved", "loss_count", "full_returns"}
        sums = {k: sum(e[k] for e in entries) for k in entries[0]}
        for k, v in sums.items():
            self.assertEqual(actual[k] * (1 if k in counts else 100), v, k)
        for name, num, den in (("margin", "profit", "revenue"), ("discount_rate", "discount", "gross")):
            if sums[den]:
                expected = Fraction(sums[num], sums[den])
                self.assertLess(abs(Fraction(actual[name]) - expected), Fraction(1, 10**16), name)
            else:
                self.assertIsNone(actual[name], name)

    def test_independent_integer_ledger_100_datasets(self):
        rng = random.Random(20261217)
        for trial in range(100):
            rows, expected, labels = [], {}, {}
            drop = rng.randint(0, 10000)
            for n in range(12):
                code = f"С-{n}"
                names = (f"М-{n % 3}", f"К-{n % 4}", f"Т-{n % 5}")
                listed = rng.randint(1, 25000)
                price, cost = rng.randint(0, 24000), rng.randint(0, 22500)
                limit = rng.choice([None, 0, 10000, rng.randint(0, 10000)])
                approved = rng.randint(0, 10000) if rng.randrange(4) == 0 else None
                qty = rng.randint(1, 22000)
                returned = rng.choice([0, rng.randint(0, qty), qty]) if n >= 5 else 0
                rows.append(sale(code, doc=f"Р-{n}", manager=names[0], customer=names[1],
                                 product=names[2], unit="кг", qty=D(qty)/1000, listed=D(listed)/100,
                                 price=D(price)/100, cost=D(cost)/100,
                                 limit="" if limit is None else D(limit)/100,
                                 approved="" if approved is None else D(approved)/100,
                                 reason="" if approved is None else f"Договор {n}"))
                if returned:
                    rows.append(back(code, doc=f"В-{n}", qty=D(returned)/1000))
                expected[code] = reference(qty-returned, listed, price, cost, limit, approved, drop)
                labels[code] = names
            rng.shuffle(rows)
            with self.subTest(trial=trial):
                r = self.report(*rows, drop=D(drop)/100)
                self.assertEqual(len(r["rows"]), len(rows))
                self.compare_ledger(r["totals"], list(expected.values()))
                self.assertCountEqual([item["id"] for item in r["items"]], expected.keys())
                for item in r["items"]:
                    self.compare_ledger(item, [expected[item["id"]]])
                for j, kind in enumerate(("managers", "customers", "products")):
                    self.assertCountEqual([g["name"] for g in r[kind]], {t[j] for t in labels.values()})
                    for group in r[kind]:
                        entries = [expected[code] for code, names in labels.items() if names[j] == group["name"]]
                        self.compare_ledger(group, entries)

    def test_cli_top_zero_omits_names_and_preserves_input(self):
        src = self.source(sale(manager="PRIVATE_MANAGER", customer="PRIVATE_CLIENT",
                               company="PRIVATE_COMPANY", doc="PRIVATE_DOC"))
        before = src.read_bytes()
        cmd = self.command(src, "--top", "0")
        self.assertEqual(cmd.returncode, 0, cmd.stderr)
        self.assertNotIn("PRIVATE", cmd.stdout + cmd.stderr)
        self.assertEqual(D(json.loads(cmd.stdout)["totals"]["excess"]), 100)
        self.assertEqual(src.read_bytes(), before)

    def test_cli_rejects_invalid_source_before_creating_workbook(self):
        out = self.root / "bad.xlsx"
        cmd = self.command(self.source(sale(), sale()), "--xlsx", str(out))
        self.assertNotEqual(cmd.returncode, 0)
        self.assertFalse(out.exists())

    @unittest.skipUnless(openpyxl, "Requires Excel extras")
    def test_xlsx_sheet_selection_typed_dates_and_literal_values(self):
        source = self.root / "input.xlsx"
        wb = openpyxl.Workbook()
        self.addCleanup(wb.close)
        ws = wb.create_sheet("Продажи")
        ws.append(HEADER)
        ws.append(sale(when=date(2026, 11, 5), price=80.25))
        ws.append(back(when=date(2026, 11, 15)))
        wb.save(source)
        for sheet in (None, "Другой"):
            with self.assertRaises(ValueError):
                analyze(source, AS_OF, sheet=sheet)
        t = analyze(source, AS_OF, sheet="Продажи")["totals"]
        self.assertEqual((t["excess"], t["revenue"]), (78, 642))
        ws["N2"] = "=80+1"
        wb.save(source)
        with self.assertRaises(ValueError):
            analyze(source, AS_OF, sheet="Продажи")

    @unittest.skipUnless(openpyxl, "Requires Excel extras")
    def test_xlsx_seven_sheets_and_untrusted_text(self):
        path = self.root / "out.xlsx"
        args = dict(customer="=2+2", product="001", manager="https://example.org")
        export(path, self.report(sale(**args), back()))
        book = openpyxl.load_workbook(path)
        self.addCleanup(book.close)
        self.assertEqual(book.sheetnames, SHEETS)
        cells = [cell for ws in book for row in ws for cell in row]
        self.assertFalse(any(c.data_type in ("e", "f") or c.hyperlink for c in cells))
        for text in args.values():
            self.assertIn(text, [c.value for c in cells])
        self.assertTrue(book["Обзор"]._charts)

    @unittest.skipUnless(openpyxl, "Requires Excel extras")
    def test_xlsx_no_known_limit_is_not_a_verified_zero(self):
        path = self.root / "unknown.xlsx"
        export(path, self.report(sale(limit="")))
        book = openpyxl.load_workbook(path)
        self.addCleanup(book.close)
        self.assertEqual(book["Обзор"]["A8"].value, "—")
        for tab in ("Менеджеры", "Клиенты", "Товары", "Сделки"):
            cell = next(c for c in book[tab][3] if "сверх лимита" in c.value.lower())
            self.assertEqual(book[tab].cell(4, cell.column).value, "—")

    @unittest.skipUnless(openpyxl, "Requires Excel extras")
    def test_xlsx_handles_no_remaining_quantity(self):
        path = self.root / "zero.xlsx"
        export(path, self.report(sale(limit=""), back(qty=10)))
        wb = openpyxl.load_workbook(path)
        self.addCleanup(wb.close)
        self.assertFalse(any(c.data_type == "e" for ws in wb for row in ws for c in row))

    @unittest.skipUnless(openpyxl, "Requires Excel extras")
    def test_xlsx_refuses_overwrite_or_wrong_extension(self):
        r = self.report(sale())
        path = self.root / "existing.xlsx"
        path.write_bytes(b"original")
        with self.assertRaises((ValueError, FileExistsError)):
            export(path, r)
        self.assertEqual(path.read_bytes(), b"original")
        with self.assertRaises(ValueError):
            export(self.root / "wrong.csv", r)

    @unittest.skipUnless(openpyxl, "Requires Excel extras")
    def test_cli_no_console_details_full_workbook(self):
        path = self.root / "out.xlsx"
        cmd = self.command(self.source(sale(), sale("С2", doc="Р-2"), back()),
                           "--top", "0", "--xlsx", str(path))
        self.assertEqual(cmd.returncode, 0, cmd.stderr)
        self.assertEqual(D(json.loads(cmd.stdout)["totals"]["excess"]), 180)
        book = openpyxl.load_workbook(path)
        self.addCleanup(book.close)
        self.assertEqual(book["Операции"].max_row, 6)
        self.assertEqual(book["Сделки"].max_row, 5)


if __name__ == "__main__":
    unittest.main(verbosity=2)
