"""Synthetic checks. Run python -B scripts/test_suppliers.py."""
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
from pathlib import Path

SCRIPTS = Path(__file__).resolve().parent
sys.path.insert(0, str(SCRIPTS))
import suppliers as sp

try:
    import openpyxl
    import xlsxwriter
except ImportError:
    openpyxl = None


HEADER = ("Тип;Дата;Код строки;Поставщик;Заказ;Позиция;Документ;Артикул;Номенклатура;"
          "Единица;Количество;Срок;Цена без НДС;Валюта;Организация").split(";")
AS_OF = "2026-12-15"
ORDER, RECEIPT, RETURN = "Заказ", "Поступление", "Возврат"


def day(d):
    return (date(2026, 12, 1) + timedelta(days=d - 1)).isoformat()


def event(kind, code, when, qty, *, supplier="Восток", order="З-01", pos="01", doc=None,
          sku="0001", name="Фильтр", unit="шт", due="", price="", currency="RUB", org="Завод"):
    return [kind, day(when) if isinstance(when, int) else when, code, supplier, order, pos,
            (order if kind == ORDER else "Д-" + str(code)) if doc is None else doc,
            sku, name, unit, qty, day(due) if isinstance(due, int) else due, price, currency, org]


def buy(code="A", qty=10, price=50, when=1, due=10, **opts):
    return event(ORDER, code, when, qty, due=due, price=price, **opts)


def receive(code="B", qty=10, when=10, **opts):
    return event(RECEIPT, code, when, qty, **opts)


def back(code="C", qty=2, when=11, **opts):
    return event(RETURN, code, when, qty, **opts)


class Suppliers(unittest.TestCase):
    def setUp(self):
        temp = tempfile.TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        self.root = Path(temp.name)

    def source(self, *rows, header=HEADER, sep=";", encoding="utf-8"):
        path = self.root / ("events.tsv" if sep == "\t" else "events.csv")
        with path.open("w", encoding=encoding, newline="") as f:
            writer = csv.writer(f, delimiter=sep)
            writer.writerow(header)
            writer.writerows(rows)
        return path

    def report(self, *rows, minimum=3, **opts):
        return sp.analyze(self.source(*rows, **opts), AS_OF, min_orders=minimum)

    def one(self, *rows, **opts):
        return self.report(*rows, **opts)["items"][0]

    def command(self, source, *opts):
        return subprocess.run([sys.executable, "-X", "utf8", "-B", str(SCRIPTS / "suppliers.py"),
                               str(source), "--as-of", AS_OF, *opts], capture_output=True,
                              encoding="utf-8", timeout=30)

    def test_sample_after_replacement_and_late_arrival(self):
        report = sp.analyze(SCRIPTS.parent / "sample.csv", "2026-12-16")
        t = report["totals"]
        self.assertEqual((t["orders"], t["due"], t["success"], t["pending"]), (13, 12, 9, 1))
        self.assertEqual((t["otif"], t["on_time_rate"]), (D(".75"), 1))
        self.assertEqual((t["short_value"], t["gap_value"], t["returned_value"]), (57000, 58200, 8300))
        self.assertEqual([s["rank"] for s in report["suppliers"]], [1, 2, 3, None])
        self.assertEqual([p["impact"] for p in report["prices"]], [7000, 6000, 0])

    def test_sample_before_replacement_excludes_later_events(self):
        report = sp.analyze(SCRIPTS.parent / "sample.csv", "2026-12-08")
        t = report["totals"]
        self.assertEqual((t["success"], t["due"], t["pending"]), (3, 5, 6))
        self.assertEqual((t["short_value"], t["gap_value"]), (78000, 85100))
        self.assertTrue(all(s["rank"] is None for s in report["suppliers"]))
        self.assertTrue(all(e["date"] <= "2026-12-08" for e in report["rows"]))

    def test_late_replacement_distinct_from_late_original_shipment(self):
        report = sp.analyze(SCRIPTS.parent / "sample.csv", "2026-12-16")
        line = next(p for p in report["items"] if p["order"] == "М-301")
        self.assertEqual((line["delay"], line["met"], line["gap"]), (0, False, 0))
        self.assertEqual(line["status"], "Замена после срока")

    def test_delivery_on_deadline_and_cutoff(self):
        r = self.report(buy(due=15), receive(when=15), minimum=1)
        t = r["totals"]
        self.assertEqual((t["orders"], t["due"], t["success"], t["pending"], t["late"]), (1, 1, 1, 0, 0))
        self.assertEqual((t["otif"], t["fill_rate"], t["on_time_rate"], t["worst_days"]), (1, 1, 1, 0))
        self.assertEqual(r["suppliers"][0]["rank"], 1)
        self.assertEqual(r["items"][0]["full_date"], AS_OF)

    def test_part_on_time_balance_late(self):
        r = self.report(receive("P2", 6, 13), buy(), receive("P1", 4, 9))
        t, p = r["totals"], r["items"][0]
        self.assertEqual((p["first_date"], p["full_date"], p["delay"]), (day(9), day(13), 3))
        self.assertEqual((p["on_due"], p["received"], p["short"], p["gap"]), (4, 10, 0, 0))
        self.assertFalse(p["met"])
        self.assertEqual((t["on_time_rate"], t["otif"], t["fill_rate"], t["worst_days"]), (1, 0, 1, 3))

    def test_full_on_time_across_two_documents(self):
        p = self.one(buy(), receive("r2", 3, 10), receive("r1", 7, 4))
        self.assertEqual((p["first_date"], p["full_date"], p["met"], p["delay"]), (day(4), day(10), True, 0))

    def test_no_receipt_missing_is_not_unknown_quantity(self):
        r = self.report(buy())
        p, t = r["items"][0], r["totals"]
        self.assertEqual((p["short"], p["gap"], p["delay"], p["received"]), (10, 10, 5, 0))
        self.assertEqual((t["otif"], t["fill_rate"], t["on_time_rate"], t["short_value"]), (0, 0, 0, 500))
        self.assertIsNone(t["return_rate"])
        self.assertTrue(r["checks"])

    def test_open_line_on_deadline_failed_but_zero_elapsed_days(self):
        r = self.report(buy(due=15), receive(qty=9))
        self.assertEqual((r["totals"]["late"], r["items"][0]["delay"]), (1, 0))

    def test_future_due_excluded_even_with_early_receipt(self):
        r = self.report(buy(due=16), receive(), minimum=1)
        p, t = r["items"][0], r["totals"]
        self.assertEqual((t["orders"], t["pending"], t["lines"], t["due"], t["received_value"]), (1, 1, 0, 0, 0))
        for k in ("otif", "on_time_rate", "return_rate", "fill_rate"):
            self.assertIsNone(t[k], k)
        for k in ("met", "delay", "short", "gap", "short_value", "gap_value", "on_due"):
            self.assertIsNone(p[k], k)
        self.assertIsNone(r["suppliers"][0]["rank"])

    def test_future_movements_do_not_leak_into_results(self):
        p = self.one(buy(), receive(qty=5), receive("X", 5, 16), back(when=17))
        self.assertEqual((p["received"], p["returned"], p["short"], p["delay"]), (5, 0, 5, 5))

    def test_partially_due_order_has_no_order_score(self):
        t = self.report(buy(), buy("B", pos="02", due=20))["totals"]
        self.assertEqual((t["orders"], t["pending"], t["due"], t["lines"], t["short_lines"]), (1, 1, 0, 1, 1))
        self.assertEqual((t["short_value"], t["ordered_value"], t["worst_days"]), (500, 500, 5))
        self.assertIsNone(t["otif"])

    def test_order_uses_each_line_deadline(self):
        t = self.report(buy(due=6), buy("A2", pos="02", due=14), receive(when=7),
                        receive("B2", when=10, pos="02"))["totals"]
        self.assertEqual((t["orders"], t["success"], t["late"], t["lines"]), (1, 0, 1, 2))
        self.assertEqual((t["on_time_rate"], t["fill_rate"], t["otif"]), (D(".5"), 1, 0))

    def test_same_order_identifiers_across_suppliers(self):
        r = self.report(buy(), receive(), buy("A2", supplier="Запад"), minimum=1)
        self.assertEqual((r["totals"]["orders"], r["totals"]["otif"]), (2, D(".5")))
        self.assertEqual({s["supplier"]: s["rank"] for s in r["suppliers"]}, {"Восток": 1, "Запад": 2})

    def test_ranking_excludes_small_samples_and_shares_rank(self):
        rows = []
        for supplier, count in (("Первый", 3), ("Второй", 3), ("Третий", 2)):
            for i in range(count):
                tag = supplier + str(i)
                rows.append(buy("a" + tag, supplier=supplier, order=tag))
                if i < 2:
                    rows.append(receive("b" + tag, supplier=supplier, order=tag))
        r = self.report(*rows)
        ranks = {v["supplier"]: v["rank"] for v in r["suppliers"]}
        self.assertEqual(ranks, {"Первый": 1, "Второй": 1, "Третий": None})
        self.assertEqual(r["totals"]["otif"], D(".75"))

    def test_excess_one_position_cannot_cover_shortage_on_another(self):
        r = self.report(buy(), buy("a2", pos="02"), receive(qty=16), receive("b2", qty=4, pos="02"))
        t = r["totals"]
        self.assertEqual((t["short_value"], t["fill_rate"], t["received_value"]), (300, D(".7"), 1000))
        self.assertEqual((t["short_lines"], t["success"]), (1, 0))

    def test_mixed_units_use_value_weights(self):
        other = dict(pos="02", sku="0002", name="Кабель", unit="м")
        t = self.report(buy(), receive(), buy("A2", qty="10,5", price=20, **other),
                        receive("B2", qty="3,4", **other), back(qty="1,2", **other))["totals"]
        self.assertEqual((t["ordered_value"], t["received_value"], t["returned_value"]), (710, 568, 24))
        self.assertEqual((t["fill_rate"], t["short_value"], t["gap_value"]), (D(".8"), 142, 166))

    def test_fractional_half_kopeck_rounding_per_line(self):
        t = self.report(buy(unit="кг", qty="0.5", price="1.01"),
                        buy("A2", unit="кг", pos="02", qty="0.5", price="1.01"))["totals"]
        self.assertEqual((t["ordered_value"], t["short_value"], t["gap_value"]), (D("1.02"),) * 3)

    def test_return_after_deadline_does_not_rewrite_otif(self):
        r = self.report(buy(), receive(), back())
        p, t = r["items"][0], r["totals"]
        self.assertEqual((p["on_due"], p["net"], p["met"], p["gap"]), (10, 8, True, 2))
        self.assertEqual((t["otif"], t["return_rate"], t["gap_value"], t["short_value"]), (1, D(".2"), 100, 0))

    def test_same_day_receipt_then_return_reduces_otif(self):
        p = self.one(back("A0", when=10), receive("Z9"), buy())
        self.assertEqual((p["on_due"], p["met"], p["short"], p["gap"], p["delay"]), (8, False, 0, 2, 0))

    def test_replacement_by_deadline(self):
        p = self.one(buy(), receive(when=4), back(when=5), receive("D", 2, 10))
        self.assertEqual((p["on_due"], p["received"], p["returned"], p["met"]), (10, 12, 2, True))
        self.assertEqual((p["first_date"], p["full_date"], p["delay"]), (day(4), day(4), 0))

    def test_partial_return_and_partial_receipt(self):
        r = self.report(buy(), receive(qty=8), back())
        t = r["totals"]
        self.assertEqual((t["return_rate"], t["short_value"], t["gap_value"], t["short_lines"]),
                         (D(".25"), 100, 200, 1))

    def test_weighted_order_prices_and_last_volume(self):
        r = self.report(buy(qty=1, price=100), buy("A2", pos="02", qty=3, price=200),
                        buy("A3", when=5, order="З-02", qty=2, price=150),
                        buy("A4", when=5, order="З-02", pos="02", qty=3, price=250))
        self.assertEqual(len(r["prices"]), 1)
        p = r["prices"][0]
        self.assertEqual((p["first_date"], p["last_date"]), (day(1), day(5)))
        self.assertEqual((p["first_price"], p["last_price"], p["change"]), (175, 210, D(".2")))
        self.assertEqual((p["quantity"], p["impact"]), (5, 175))

    def test_falling_price_compares_first_and_last_distinct_dates(self):
        r = self.report(buy(price=100), buy("A2", when=3, order="З-02", price=200),
                        buy("A3", when=4, order="З-03", price=75))
        p = r["prices"][0]
        self.assertEqual((p["change"], p["impact"]), (D("-.25"), -250))

    def test_no_comparison_across_skus_or_suppliers(self):
        r = self.report(buy(), buy("A2", when=2, order="З-02", sku="0002"),
                        buy("A3", supplier="Запад", when=3))
        self.assertFalse(r["prices"])

    def test_no_price_comparison_for_same_day(self):
        self.assertFalse(self.report(buy(), buy("A2", order="З-02", price=80))["prices"])

    def test_missing_or_empty_required_values(self):
        for i in range(13):
            bad = buy()
            bad[i] = ""
            with self.subTest(field=HEADER[i]), self.assertRaises(ValueError):
                self.report(bad)

    def test_bad_header_and_width(self):
        for head, data in ((HEADER[1:], buy()[1:]), (HEADER + ["Дата"], buy() + [""]), (HEADER, buy()[:-1])):
            with self.subTest(head=head), self.assertRaises(ValueError):
                self.report(data, header=head)

    def test_unknown_type_and_empty_input(self):
        with self.assertRaises(ValueError):
            self.report(event("Оплата", "x", 1, 1))
        with self.assertRaises(ValueError):
            self.report()

    def test_invalid_as_of_or_minimum(self):
        path = self.source(buy())
        for when, minimum in (("2026-02-29", 1), (AS_OF, 0), (AS_OF, 10001), (AS_OF, 2.5)):
            with self.subTest(when=when, minimum=minimum), self.assertRaises(ValueError):
                sp.analyze(path, when, min_orders=minimum)

    def test_due_precedes_order_or_invalid_day(self):
        for x in (buy(when=5, due=4), buy(due="31.11.2026"), buy(when="01.13.2026")):
            with self.subTest(data=x), self.assertRaises(ValueError):
                self.report(x)

    def test_duplicate_event_identifier(self):
        with self.assertRaises(ValueError):
            self.report(buy(), receive("A"))

    def test_duplicate_order_position(self):
        with self.assertRaises(ValueError):
            self.report(buy(), buy("Y"))

    def test_unknown_link(self):
        for opts in ({"supplier": "Север"}, {"order": "З-99"}, {"pos": "02"}):
            with self.subTest(opts=opts), self.assertRaises(ValueError):
                self.report(buy(), receive(**opts))

    def test_movement_before_order(self):
        with self.assertRaises(ValueError):
            self.report(buy(when=4), receive(when=3))

    def test_return_cannot_exceed_receipts_at_any_point(self):
        with self.assertRaises(ValueError):
            self.report(buy(), receive(qty=1, when=2), back(qty=2, when=3), receive("D", 10, 4))

    def test_movement_must_match_order(self):
        for opts in ({"name": "Муфта"}, {"unit": "м"}, {"sku": "ой"}):
            with self.subTest(opts=opts), self.assertRaises(ValueError):
                self.report(buy(), receive(**opts))

    def test_movement_must_not_have_due_or_price(self):
        for opts in ({"price": 50}, {"due": 10}):
            with self.subTest(opts=opts), self.assertRaises(ValueError):
                self.report(buy(), receive(**opts))

    def test_negative_zero_fractional_or_non_numeric_quantities(self):
        for qty, unit in (("-1", "шт"), (0, "кг"), ("0.125", "шт"), ("1.0011", "кг"), ("NaN", "кг")):
            with self.subTest(qty=qty, unit=unit), self.assertRaises(ValueError):
                self.report(buy(qty=qty, unit=unit))

    def test_invalid_prices(self):
        for value in ("1,001", "-1", "1e3", "0", "NaN"):
            with self.subTest(value=value), self.assertRaises(ValueError):
                self.report(buy(price=value))

    def test_currency_and_company(self):
        for opts in ({"currency": "EUR"}, {"org": "Иная организация"}):
            with self.subTest(opts=opts), self.assertRaises(ValueError):
                self.report(buy(), receive(**opts))

    def test_tsv_cp1251_grouped_numbers_and_local_dates(self):
        p = self.one(buy(when="01.12.2026", due="10.12.2026", price="1\u00a0200,50"),
                     receive(when="10.12.2026"), encoding="cp1251", sep="\t")
        self.assertEqual((p["price"], p["met"]), (D("1200.50"), True))

    def test_quoted_csv_optional_fields_and_leading_zeros(self):
        rows = [buy(supplier='ООО "А, Б"'), buy("A2", sku="1", pos="02", supplier='ООО "А, Б"')]
        r = self.report(*(x[:13] for x in rows), header=HEADER[:13], encoding="utf-8-sig", sep=",")
        self.assertEqual({p["sku"] for p in r["items"]}, {"1", "0001"})

    def test_cli_summary_hides_private_values_and_preserves_source(self):
        src = self.source(buy(supplier="PRIVATE_SUPPLIER", org="PRIVATE_ORG", name="PRIVATE_NAME",
                              sku="PRIVATE_SKU", order="PRIVATE_ORDER", doc="PRIVATE_DOC"))
        before = src.read_bytes()
        cmd = self.command(src, "--min-orders", "1", "--top", "0")
        self.assertEqual(cmd.returncode, 0, cmd.stderr)
        self.assertNotIn("PRIVATE", cmd.stdout + cmd.stderr)
        self.assertEqual(json.loads(cmd.stdout)["totals"]["late"], 1)
        self.assertEqual(src.read_bytes(), before)

    def test_cli_invalid_input_does_not_create_output(self):
        dest = self.root / "bad.xlsx"
        cmd = self.command(self.source(buy(), buy()), "--xlsx", str(dest))
        self.assertNotEqual(cmd.returncode, 0)
        self.assertFalse(dest.exists())

    def test_random_reference_100_datasets(self):
        # Work in integer kopecks. Reconstruct line balances independently day by day.
        rng = random.Random(17122026)
        for trial in range(100):
            rows, facts, orders = [], {}, []
            for supplier in ("А", "Б"):
                for n in range(rng.randint(1, 4)):
                    lines = []
                    for j in range(rng.randint(1, 3)):
                        key = supplier, str(n), str(j)
                        keys = dict(supplier=supplier, order=str(n), pos=str(j), sku=str(j))
                        q, cents, due = rng.randint(1, 30), rng.randint(1, 10000), rng.randint(2, 18)
                        rows.append(buy(str(len(rows)), q, D(cents) / 100, due=due, **keys))
                        got = ret = 0
                        first = full = None
                        deadline_qty = None
                        for d in range(2, 16):
                            if rng.random() < .13:
                                qty = rng.randint(1, 15)
                                rows.append(receive(str(len(rows)), qty, d, **keys))
                                got += qty
                                first = first or d
                                if got >= q:
                                    full = full or d
                            if got > ret and rng.random() < .05:
                                qty = rng.randint(1, got - ret)
                                rows.append(back(str(len(rows)), qty, d, **keys))
                                ret += qty
                            if d == due:
                                deadline_qty = got - ret
                        met = deadline_qty >= q if due <= 15 else None
                        lines.append(met)
                        if due <= 15:
                            facts[key] = (q, cents, got, ret, bool(first and first <= due),
                                          max(0, (full or 15) - due), deadline_qty, met)
                    orders.append(None if None in lines else all(lines))
            with self.subTest(trial=trial):
                r = self.report(*rows)
                t = r["totals"]
                self.assertEqual((t["orders"], t["pending"], t["success"], t["late"], t["lines"]),
                                 (len(orders), orders.count(None), orders.count(True),
                                  orders.count(False), len(facts)))
                due = len(orders) - orders.count(None)
                self.assertEqual(t["due"], due)
                basis = got_total = ret_total = short = gap = timely = short_lines = worst = 0
                for p in r["items"]:
                    key = p["supplier"], p["order"], p["position"]
                    if key not in facts:
                        self.assertIsNone(p["met"])
                        continue
                    q, cents, got, ret, on_time, delay, net_due, met = facts[key]
                    basis += q * cents
                    got_total += got * cents
                    ret_total += ret * cents
                    short += max(0, q - got) * cents
                    gap += max(0, q - got + ret) * cents
                    short_lines += got < q
                    timely += on_time
                    worst = max(worst, delay)
                    self.assertEqual((p["on_due"], p["met"], p["delay"], p["net"]),
                                     (net_due, met, delay, got - ret))
                self.assertEqual((t["short_lines"], t["worst_days"]), (short_lines, worst))
                for k, expected in (("ordered_value", basis), ("received_value", got_total),
                                    ("returned_value", ret_total), ("short_value", short), ("gap_value", gap)):
                    self.assertEqual(t[k] * 100, expected, k)
                for k, num, den in (("otif", orders.count(True), due), ("on_time_rate", timely, len(facts)),
                                    ("fill_rate", basis - short, basis), ("return_rate", ret_total, got_total)):
                    if den:
                        self.assertLess(abs(F(t[k]) - F(num, den)), F(1, 10**16), k)
                    else:
                        self.assertIsNone(t[k], k)
                rng.shuffle(rows)
                shuffled = self.report(*rows)
                self.assertEqual(t, shuffled["totals"])
                self.assertEqual({x["supplier"]: x["otif"] for x in r["suppliers"]},
                                 {x["supplier"]: x["otif"] for x in shuffled["suppliers"]})

    @unittest.skipUnless(openpyxl, "Requires Excel extras")
    def test_xlsx_sheet_dates_and_formula_rejection(self):
        path = self.root / "input.xlsx"
        wb = openpyxl.Workbook()
        self.addCleanup(wb.close)
        ws = wb.create_sheet("Приход")
        ws.append(HEADER)
        record = buy(price=22.25)
        record[1], record[11] = date.fromisoformat(day(1)), date.fromisoformat(day(10))
        ws.append(record)
        wb.save(path)
        with self.assertRaises(ValueError):
            sp.analyze(path, AS_OF)
        self.assertEqual(sp.analyze(path, AS_OF, sheet="Приход")["totals"]["short_value"], D("222.50"))
        ws["M2"] = "=5+10"
        wb.save(path)
        with self.assertRaises(ValueError):
            sp.analyze(path, AS_OF, sheet="Приход")

    @unittest.skipUnless(openpyxl, "Requires Excel extras")
    def test_xlsx_six_sheets_and_literal_text(self):
        path = self.root / "report.xlsx"
        args = dict(name="https://example.org", supplier="=2+2")
        r = self.report(buy(**args), receive(**args), buy("К", order="З-02", when=3, price=55, **args),
                        minimum=1)
        sp.export(path, r)
        book = openpyxl.load_workbook(path)
        self.addCleanup(book.close)
        self.assertEqual(book.sheetnames, ["Обзор", "Рейтинг", "Позиции", "Цены", "Операции", "Проверка"])
        cells = [c for ws in book for line in ws for c in line]
        self.assertFalse(any(c.data_type == "f" or c.hyperlink for c in cells))
        for text in ("=2+2", "https://example.org", "0001"):
            self.assertIn(text, [c.value for c in cells])

    @unittest.skipUnless(openpyxl, "Requires Excel extras")
    def test_no_eligible_orders_workbook(self):
        path = self.root / "pending.xlsx"
        sp.export(path, self.report(buy(due=20)))
        book = openpyxl.load_workbook(path)
        self.addCleanup(book.close)
        self.assertFalse(any(c.data_type == "e" for ws in book for line in ws for c in line))

    @unittest.skipUnless(openpyxl, "Requires Excel extras")
    def test_no_overwrite_and_wrong_extension(self):
        report = self.report(buy())
        path = self.root / "existing.xlsx"
        path.write_bytes(b"original")
        with self.assertRaises((ValueError, FileExistsError)):
            sp.export(path, report)
        self.assertEqual(path.read_bytes(), b"original")
        with self.assertRaises(ValueError):
            sp.export(self.root / "bad.txt", report)


if __name__ == "__main__":
    unittest.main(verbosity=2)
