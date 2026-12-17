"""Check customer profitability on synthetic documents. Run python -B scripts/test_profitability.py."""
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
import profitability as pf

try:
    import openpyxl
    import xlsxwriter
except ImportError:
    openpyxl = None

START, END = "2026-12-01", "2026-12-31"
HEADER = ("Дата;Документ;Контрагент;Операция;Выручка без НДС;Себестоимость;Доставка;"
          "Обслуживание;Прочие расходы;Скидка;Основание;Валюта;Организация").split(";")


def sale(doc="0001", revenue=100, cost=60, *, when=START, customer="Покупатель А",
         delivery=0, service=0, other=0, discount=0, source="", op="Продажа",
         currency="RUB", company="Завод"):
    return [when, doc, customer, op, revenue, cost, delivery, service, other,
            discount, source, currency, company]


def refund(doc="В-1", revenue=20, cost=12, *, source="0001", when=END, **opts):
    return sale(doc, revenue, cost, when=when, op="Возврат", source=source, **opts)


def expense(doc="Р-1", service=10, **opts):
    return sale(doc, 0, 0, op="Расход", service=service, **opts)


def rub(cents):
    return D(cents) / 100


class Profitability(unittest.TestCase):
    def setUp(self):
        temp = tempfile.TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        self.root = Path(temp.name)

    def source(self, *rows, header=HEADER, sep=";", encoding="utf-8"):
        path = self.root / ("ledger.tsv" if sep == "\t" else "ledger.csv")
        with path.open("w", encoding=encoding, newline="") as f:
            writer = csv.writer(f, delimiter=sep)
            writer.writerow(header)
            writer.writerows(rows)
        return path

    def report(self, *rows, **opts):
        return pf.analyze(self.source(*rows), START, END, **opts)

    def command(self, src, *opts):
        return subprocess.run([sys.executable, "-X", "utf8", "-B", str(SCRIPTS / "profitability.py"),
                               str(src), "--start", START, "--end", END, *opts],
                              capture_output=True, encoding="utf-8", timeout=30)

    def test_demo_period_and_cost_bridge(self):
        data = pf.analyze(SCRIPTS.parent / "sample.csv", START, "2026-12-15")
        clients = {c["customer"]: c for c in data["customers"]}
        t = data["totals"]
        self.assertEqual((t["documents"], t["revenue"], t["gross"], t["contribution"], t["margin"]),
                         (9, 2400000, 550000, 172500, D("0.071875")))
        a = clients["Северная сеть"]
        self.assertEqual((a["revenue"], a["delivery"], a["service"], a["other"], a["contribution"]),
                         (1000000, 140000, 70000, 15000, -25000))
        self.assertEqual((a["breakeven"], a["gap"]), (25000, 125000))
        self.assertEqual(clients["Донские линии"]["margin"], D("0.25"))
        self.assertIsNone(clients["Мастерская Юг"]["breakeven"])
        self.assertEqual([x["document"] for x in data["checks"]], ["ВЗ-018"])

    def test_gap_rounded_up_to_a_kopeck(self):
        c = self.report(sale(revenue="100.01", cost="90.01"))["customers"][0]
        self.assertEqual(c["breakeven"], 0)
        self.assertLess(c["margin"], D("0.10"))
        self.assertEqual(c["gap"], D("0.01"))

    @unittest.skipUnless(openpyxl, "Requires Excel extras")
    def test_demo_workbook_trace(self):
        data = pf.analyze(SCRIPTS.parent / "sample.csv", START, "2026-12-15")
        target = self.root / "demo.xlsx"
        pf.export(target, data)
        wb = openpyxl.load_workbook(target)
        self.addCleanup(wb.close)
        self.assertEqual([wb["Обзор"][a].value for a in ("A5", "D5", "G5", "J5")],
                         [2400000, 550000, 172500, .071875])
        self.assertEqual([wb["Клиенты"][a].value for a in ("A4", "C4", "F4", "I4")],
                         ["Северная сеть", -25000, 125000, 25000])
        self.assertEqual(wb["Проверка"]["B4"].value, "ВЗ-018")

    def test_minimum_headers(self):
        r = pf.analyze(self.source(sale()[:9], header=HEADER[:9]), START, END)
        self.assertEqual((r["start"], r["end"], r["target"]), (START, END, D(".10")))
        self.assertEqual(r["rows"][0]["line"], 2)
        self.assertEqual(r["totals"]["contribution"], 40)
        self.assertIsNone(r["totals"]["discount"])

    def test_inclusive_period_does_not_backdate_returns(self):
        r = self.report(sale("До", when="2026-11-30"), sale(), sale("Б", when=END),
                        refund(when="2027-01-01"))
        self.assertEqual({x["document"] for x in r["rows"]}, {"0001", "Б"})
        self.assertEqual((r["totals"]["documents"], r["totals"]["revenue"]), (2, 200))

    def test_one_day_and_leap_year(self):
        f = self.source(sale(when="29.02.2024"))
        t = pf.analyze(f, "2024-02-29", "2024-02-29")["totals"]
        self.assertEqual(t["revenue"], 100)

    def test_net_sales_are_already_discounted(self):
        r = self.report(sale(discount=25, delivery=5, service=3, other=2))
        for t in (r["totals"], r["customers"][0]):
            self.assertEqual((t["sales"], t["discount"], t["revenue"], t["gross"]), (100, 25, 100, 40))
            self.assertEqual((t["contribution"], t["margin"]), (30, D(".30")))

    def test_partial_return_reverses_goods_but_adds_return_costs(self):
        r = self.report(sale(delivery=4, discount=5), refund(delivery=3, service=2, other=1))
        t = r["totals"]
        self.assertEqual((t["sales"], t["refunds"], t["revenue"], t["cost"]), (100, 20, 80, 48))
        self.assertEqual((t["gross"], t["delivery"], t["contribution"], t["margin"]),
                         (32, 7, 22, D(".275")))
        red = next(x for x in r["rows"] if x["document"] == "В-1")
        self.assertEqual((red["revenue"], red["cost"], red["gross"], red["contribution"]),
                         (-20, -12, -8, -14))

    def test_multiple_returns_to_exact_zero(self):
        r = self.report(refund("В-2", 80, 48), sale(delivery=2), refund())
        buyer = r["customers"][0]
        self.assertEqual((buyer["revenue"], buyer["cost"], buyer["contribution"]), (0, 0, -2))
        self.assertFalse(buyer["comparable"])
        self.assertIsNone(buyer["margin"])
        self.assertIsNone(buyer["gap"])

    def test_sales_with_zero_cost(self):
        t = self.report(sale(cost=0, service=10))["totals"]
        self.assertEqual((t["gross"], t["contribution"], t["margin"]), (100, 90, D(".9")))

    def test_separate_expense_can_turn_profit_into_loss(self):
        buyer = self.report(sale(delivery=15), expense(service=30, other=5))["customers"][0]
        self.assertEqual((buyer["gross"], buyer["contribution"], buyer["margin"]), (40, -10, D("-.1")))
        self.assertTrue(buyer["comparable"])
        self.assertEqual(buyer["gap"], 20)

    def test_expense_only_is_not_a_margin(self):
        buyer = self.report(expense())["customers"][0]
        self.assertFalse(buyer["comparable"])
        self.assertEqual((buyer["revenue"], buyer["contribution"]), (0, -10))
        self.assertIsNone(buyer["margin"])

    def test_weighted_portfolio_margin(self):
        r = self.report(sale("А", 900, 810), sale("Б", 100, 40, customer="Покупатель Б"))
        self.assertEqual(len(r["customers"]), 2)
        self.assertEqual(r["totals"]["margin"], D(".15"))
        self.assertEqual([c["margin"] for c in sorted(r["customers"], key=lambda c: c["customer"])],
                         [D(".10"), D(".60")])

    def test_target_changes_gap_only(self):
        src = self.source(sale(cost=90))
        for pct, gap in (("0", 0), ("10", 0), ("12.50", D("2.50")), ("100", 90)):
            with self.subTest(target=pct):
                r = pf.analyze(src, START, END, target=pct)
                self.assertEqual(r["target"], D(pct) / 100)
                self.assertEqual(r["customers"][0]["gap"], gap)
                self.assertEqual(r["totals"]["contribution"], 10)

    def test_unknown_direct_cost_propagates_only_to_affected_groups(self):
        for field in ("delivery", "service", "other"):
            with self.subTest(field=field):
                r = self.report(sale(**{field: ""}), sale("Б", customer="Б"), expense())
                by_name = {c["customer"]: c for c in r["customers"]}
                bad = by_name["Покупатель А"]
                self.assertFalse(bad["comparable"])
                self.assertIsNone(bad["gap"])
                for t in (bad, r["totals"]):
                    self.assertIsNone(t[field])
                    self.assertIsNone(t["margin"])
                    self.assertIsNone(t["contribution"])
                    self.assertEqual(t["missing"], 1)
                self.assertEqual(by_name["Б"]["contribution"], 40)
                self.assertTrue(r["checks"])

    def test_count_incomplete_documents_once(self):
        t = self.report(sale(service="", delivery="", other=""))["totals"]
        self.assertEqual((t["missing"], t["gross"]), (1, 40))

    def test_unknown_discount_is_not_an_extra_cost(self):
        t = self.report(sale(discount=""), sale("А", discount=30))["totals"]
        self.assertIsNone(t["discount"])
        self.assertEqual(t["contribution"], 80)

    def test_unmatched_refund_excludes_customer_from_comparison(self):
        for source in ("", "Вне выгрузки"):
            r = self.report(sale(), refund(source=source))
            buyer = r["customers"][0]
            self.assertEqual((buyer["unmatched"], buyer["revenue"]), (1, 80))
            self.assertFalse(buyer["comparable"])
            self.assertIsNone(buyer["gap"])
            self.assertTrue(r["checks"])

    def test_prior_period_sales_are_reference_only(self):
        r = self.report(sale(when="2026-11-30"), refund(), sale("Б"))
        t = r["totals"]
        self.assertEqual((t["prior"], t["unmatched"], t["documents"], t["revenue"]), (1, 0, 2, 80))
        self.assertFalse(r["customers"][0]["comparable"])
        self.assertTrue(r["checks"])

    def test_validate_cumulative_refund_amount_and_cost(self):
        for rev, cost in (("80.01", 48), (80, "48.01")):
            with self.subTest(revenue=rev, cost=cost), self.assertRaises(ValueError):
                self.report(sale(), refund(), refund("В-2", rev, cost))

    def test_prior_refund_counts_towards_cap(self):
        with self.assertRaises(ValueError):
            self.report(sale(when="2026-11-02"), refund(when="2026-11-15"), refund("В-2", "80.01", 40))

    def test_invalid_refund_links(self):
        for basis in (sale(customer="Б"), sale(when=END), expense(doc="0001")):
            with self.subTest(basis=basis), self.assertRaises(ValueError):
                self.report(basis, refund(when=START))

    def test_invalid_source_or_discount(self):
        for row in (sale(source="РТ-1"), expense(source="РТ-1"), expense(discount=5), refund(discount=2)):
            with self.subTest(row=row), self.assertRaises(ValueError):
                self.report(row)

    def test_expense_requires_zero_revenue_and_cost(self):
        for revenue, cost in ((10, 0), (0, 10)):
            with self.assertRaises(ValueError):
                self.report(sale(op="Расход", revenue=revenue, cost=cost, service=5))

    def test_duplicate_document_even_for_different_customer(self):
        with self.assertRaises(ValueError):
            self.report(sale(), sale(customer="Б", when=END))

    def test_single_organization_and_currency(self):
        for other in (sale("2", company="Филиал"), sale("2", currency="USD")):
            with self.subTest(row=other), self.assertRaises(ValueError):
                self.report(sale(), other)

    def test_bad_values(self):
        for field, value in (("doc", ""), ("customer", " "), ("op", "План"), ("revenue", "0"),
                             ("cost", ""), ("when", "31.11.2026"), ("when", "01.01.0001")):
            with self.subTest(field=field), self.assertRaises(ValueError):
                self.report(sale(**{field: value}))

    def test_invalid_money(self):
        for field in ("revenue", "cost", "delivery", "service", "other", "discount"):
            for amount in ("-1", "1,005", "1e5", "NaN", "1 2 3"):
                with self.subTest(field=field, value=amount), self.assertRaises(ValueError):
                    self.report(sale(**{field: amount}))

    def test_invalid_period_and_target(self):
        f = self.source(sale())
        with self.assertRaises(ValueError):
            pf.analyze(f, END, START)
        for pct in ("-0.01", "100.01", "NaN", "10%"):
            with self.subTest(target=pct), self.assertRaises(ValueError):
                pf.analyze(f, START, END, target=pct)

    def test_missing_or_ambiguous_headers_and_ragged_rows(self):
        for header, row in ((HEADER[1:], sale()[1:]), (HEADER + ["Документ"], sale() + ["1"]),
                            (HEADER, sale()[:-1])):
            with self.subTest(header=header), self.assertRaises(ValueError):
                pf.analyze(self.source(row, header=header), START, END)

    def test_tsv_windows_and_kopecks(self):
        f = self.source(sale(revenue="1\u00a0234,56", cost="1 000,01", service="0,54"),
                        sep="\t", encoding="cp1251")
        self.assertEqual(pf.analyze(f, START, END)["totals"]["contribution"], D("234.01"))

    def test_bom_quoted_customer_and_text_codes(self):
        client = 'ООО "Юг, Восток"'
        f = self.source(sale(customer=client), sep=",", encoding="utf-8-sig")
        r = pf.analyze(f, START, END)
        self.assertEqual((r["rows"][0]["document"], r["rows"][0]["customer"]), ("0001", client))

    def test_summary_hides_identifiers_and_preserves_input(self):
        src = self.source(sale("DOC_PRIVATE", customer="CUSTOMER_PRIVATE", company="FIRM_PRIVATE",
                               delivery=""))
        original = src.read_bytes()
        proc = self.command(src, "--top", "0", "--target", "13")
        self.assertEqual(proc.returncode, 0, proc.stderr)
        data = json.loads(proc.stdout)
        for key in ("rows", "customers", "checks"):
            self.assertFalse(data.get(key))
        self.assertNotIn("PRIVATE", proc.stdout + proc.stderr)
        self.assertEqual(src.read_bytes(), original)

    def test_invalid_input_creates_no_report(self):
        dest = self.root / "invalid.xlsx"
        proc = self.command(self.source(sale(service="-1")), "--xlsx", str(dest))
        self.assertNotEqual(proc.returncode, 0)
        self.assertFalse(dest.exists())

    def test_randomized_contributions_and_row_order(self):
        # Compute independent customer ledgers in integer kopecks before formatting input.
        rng = random.Random(171226)
        for trial in range(100):
            rows, expected = [], {}
            for i in range(rng.randint(1, 15)):
                name = f"Клиент {i % 4}"
                rev, cost = rng.randint(2, 200000), rng.randint(0, 220000)
                disc = rng.randint(0, 15000)
                refund_amt = rng.randrange(rev)
                recovered = rng.randint(0, cost) if refund_amt else 0
                ship, service, other = (rng.randint(0, 5000) for _ in range(3))
                back = rng.randint(0, 2000) if refund_amt else 0
                rows.append(sale(f"S{i}", rub(rev), rub(cost), customer=name,
                                 delivery=rub(ship), discount=rub(disc), other=rub(other)))
                if refund_amt:
                    rows.append(refund(f"R{i}", rub(refund_amt), rub(recovered),
                                       source=f"S{i}", customer=name, delivery=rub(back)))
                if service:
                    rows.append(expense(f"E{i}", service=rub(service), customer=name))
                net = rev - refund_amt
                delta = net - cost + recovered - ship - back - service - other
                values = dict(sales=rev, refunds=refund_amt, revenue=net, discount=disc,
                              cost=cost-recovered, delivery=ship+back, service=service, other=other,
                              gross=net-cost+recovered, contribution=delta)
                for group in (name, "all"):
                    acc = expected.setdefault(group, {})
                    for k, v in values.items():
                        acc[k] = acc.get(k, 0) + v
            with self.subTest(trial=trial):
                report = self.report(*rows)
                rng.shuffle(rows)
                again = self.report(*rows)
                self.assertEqual(report["totals"], again["totals"])
                clients = {c["customer"]: c for c in report["customers"]}
                self.assertEqual(clients, {c["customer"]: c for c in again["customers"]})
                clients["all"] = report["totals"]
                self.assertEqual(set(expected), set(clients))
                for group, totals in expected.items():
                    for k, cents in totals.items():
                        self.assertEqual(clients[group][k], rub(cents), (group, k))
                self.assertEqual(sum(r["contribution"] for r in report["rows"]),
                                 report["totals"]["contribution"])

    @unittest.skipUnless(openpyxl, "Requires Excel extras")
    def test_excel_sheet_selection_typed_values_and_formula_rejection(self):
        f = self.root / "input.xlsx"
        wb = openpyxl.Workbook()
        self.addCleanup(wb.close)
        ws = wb.create_sheet("Документы")
        ws.append(HEADER)
        ws.append(sale(when=date.fromisoformat(START), revenue=140.51))
        wb.save(f)
        with self.assertRaises(ValueError):
            pf.analyze(f, START, END)
        r = pf.analyze(f, START, END, sheet="Документы")
        self.assertEqual(r["rows"][0]["document"], "0001")
        self.assertEqual(r["totals"]["contribution"], D("80.51"))
        ws["E2"] = "=10+12"
        wb.save(f)
        with self.assertRaises(ValueError):
            pf.analyze(f, START, END, sheet="Документы")

    @unittest.skipUnless(openpyxl, "Requires Excel extras")
    def test_excel_literal_text_and_sheets(self):
        dest = self.root / "Отчёт.xlsx"
        r = self.report(sale("=2+2", customer="https://example.org"), sale(service=""))
        pf.export(dest, r)
        wb = openpyxl.load_workbook(dest)
        self.addCleanup(wb.close)
        self.assertEqual(wb.sheetnames, ["Обзор", "Клиенты", "Документы", "Проверка"])
        self.assertFalse(any(c.data_type == "f" or c.hyperlink for ws in wb for row in ws for c in row))
        values = [c.value for row in wb["Документы"] for c in row]
        for text in ("=2+2", "https://example.org", "0001"):
            self.assertIn(text, values)

    @unittest.skipUnless(openpyxl, "Requires Excel extras")
    def test_existing_file_and_wrong_extension_protected(self):
        report = self.report(sale())
        target = self.root / "existing.xlsx"
        target.write_bytes(b"keep me")
        with self.assertRaises((FileExistsError, ValueError)):
            pf.export(target, report)
        self.assertEqual(target.read_bytes(), b"keep me")
        with self.assertRaises(ValueError):
            pf.export(self.root / "wrong.csv", report)


if __name__ == "__main__":
    unittest.main(verbosity=2)
