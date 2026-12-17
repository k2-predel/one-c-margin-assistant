"""Synthetic receivables tests. Run python -B scripts/test_receivables.py."""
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
from pathlib import Path

SCRIPTS = Path(__file__).resolve().parent
sys.path.insert(0, str(SCRIPTS))
import receivables as ar

try:
    import openpyxl
    import xlsxwriter
except ImportError:
    openpyxl = None

AS_OF = "2026-12-15"
HEADER = (
    "Дата среза;Контрагент;Документ;Дата документа;Срок оплаты;Остаток;"
    "Договор;Этап;Валюта;Спор;Обещанная дата;Менеджер"
).split(";")


def item(doc="С-001", amount="100", *, due="2026-12-14", customer="Клиент А",
         issued="2026-01-01", snapshot=AS_OF, contract="Д-01", stage="",
         currency="RUB", dispute="", promise="", manager=""):
    return [snapshot, customer, doc, issued, due, amount, contract, stage, currency,
            dispute, promise, manager]


def offset(days):
    return (date.fromisoformat(AS_OF) + timedelta(days=days)).isoformat()


class Receivables(unittest.TestCase):
    def setUp(self):
        temp = tempfile.TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        self.root = Path(temp.name)

    def source(self, *rows, header=HEADER, sep=";", encoding="utf-8"):
        path = self.root / ("ledger.tsv" if sep == "\t" else "ledger.csv")
        with path.open("w", encoding=encoding, newline="") as f:
            w = csv.writer(f, delimiter=sep)
            w.writerow(header)
            w.writerows(rows)
        return path

    def report(self, *rows, horizon=7):
        return ar.analyze(self.source(*rows), AS_OF, horizon=horizon)

    def command(self, path, *args):
        return subprocess.run([sys.executable, "-X", "utf8", "-B", str(SCRIPTS / "receivables.py"),
                               str(path), "--as-of", AS_OF, *args],
                              capture_output=True, encoding="utf-8", timeout=30)

    def test_sample_and_horizon(self):
        src = SCRIPTS.parent / "sample.csv"
        baseline = ar.analyze(src, AS_OF)
        t = baseline["totals"]
        self.assertEqual((t["gross"], t["net"], t["overdue"]), (1100000, 1020000, 600000))
        self.assertEqual((t["today"], t["upcoming"], t["unknown"]), (95000, 205000, 50000))
        self.assertEqual((t["overdue_disputed"], t["missed"]), (120000, 300000))
        self.assertEqual(baseline["customers"][0]["overdue"], 365000)
        self.assertEqual(ar.analyze(src, AS_OF, horizon=14)["totals"]["upcoming"], 355000)

    def test_partial_payment_cross_check(self):
        headers = HEADER + ["Сумма к оплате", "Погашено"]
        for initial, paid in [("200,01", "100,01"), ("", "")]:
            f = self.source(item() + [initial, paid], header=headers)
            self.assertEqual(ar.analyze(f, AS_OF)["totals"]["overdue"], 100)
        for initial, paid in [("200,01", "100"), ("100", ""), ("", "1")]:
            f = self.source(item() + [initial, paid], header=headers)
            with self.assertRaises(ValueError):
                ar.analyze(f, AS_OF)

    def test_installments_and_whole_document_cannot_mix(self):
        for a, b in [("", "1"), ("1", "")]:
            with self.assertRaises(ValueError):
                self.report(item(stage=a), item(stage=b))

    def test_precision_limit_applies_to_aggregate(self):
        for sign in ("", "-"):
            with self.assertRaises(ValueError):
                self.report(item("1", sign+"9999999999999.99"), item("2", sign+"0.01"))

    def test_reject_ambiguous_balance_and_totals(self):
        f = self.source(item() + ["100"], header=HEADER + ["Остаток долга"])
        with self.assertRaises(ValueError):
            ar.analyze(f, AS_OF)
        with self.assertRaises(ValueError):
            self.report(item(customer="Итого:"))

    def test_stages_have_same_document_date(self):
        with self.assertRaises(ValueError):
            self.report(item(stage="1"), item(stage="2", issued="2026-01-04"))

    def test_organization_guard(self):
        for name in ("Б", ""):
            f = self.source(item("1") + ["А"], item("2") + [name], header=HEADER + ["Организация"])
            with self.assertRaises(ValueError):
                ar.analyze(f, AS_OF)
        f = self.source(item("1") + ["А"], item("2") + ["А"], header=HEADER + ["Организация"])
        self.assertEqual(ar.analyze(f, AS_OF)["totals"]["gross"], 200)

    def test_minimum_columns(self):
        r = ar.analyze(self.source(item()[:6], header=HEADER[:6]), AS_OF)
        self.assertEqual(r["totals"]["overdue"], 100)
        self.assertEqual((r["rows"][0]["line"], r["rows"][0]["days"]), (2, 1))

    def test_every_aging_boundary(self):
        days = [1, 7, 8, 30, 31, 60, 61, 90, 91, 300]
        r = self.report(*(item(str(d), d, due=offset(-d)) for d in days))
        self.assertEqual([g["amount"] for g in r["aging"]], [8, 38, 91, 151, 391])
        self.assertEqual([g["count"] for g in r["aging"]], [2] * 5)
        self.assertEqual({x["document"]: x["days"] for x in r["rows"]},
                         {str(d): d for d in days})
        self.assertEqual(r["customers"][0]["max_days"], 300)

    def test_today_and_horizon_are_inclusive(self):
        r = self.report(item("А", 5, due=AS_OF), item("Б", 15, due=offset(1)),
                        item("В", 20, due=offset(7)), item("Г", 60, due=offset(8)))
        t = r["totals"]
        self.assertEqual((t["overdue"], t["today"], t["upcoming"], t["later"]), (0, 5, 35, 60))
        self.assertEqual([x["date"] for x in r["calendar"]], [AS_OF, offset(1), offset(7)])

    def test_shorter_window_changes_only_the_schedule(self):
        f = self.source(item("1", 30), item("2", 50, due=offset(2)))
        for horizon, expected in [(1, 0), (2, 50), (365, 50)]:
            r = ar.analyze(f, AS_OF, horizon=horizon)
            t = r["totals"]
            self.assertEqual((t["gross"], t["overdue"], t["upcoming"]), (80, 30, expected))
            self.assertEqual(sum(e["amount"] for e in r["calendar"]), expected)

    def test_calendar_groups_dates_excludes_advances_and_closed(self):
        r = self.report(item("1", 40, due=offset(2), dispute="да"),
                        item("2", 60, due=offset(2), customer="Б"),
                        item("3", -15, due=offset(2)), item("4", 0, due=offset(2)))
        self.assertEqual(len(r["calendar"]), 1)
        day = r["calendar"][0]
        self.assertEqual((day["amount"], day["disputed"], day["count"]), (100, 40, 2))

    def test_credits_do_not_offset_debt_even_for_same_customer(self):
        r = self.report(item("1", "75,55"), item("2", "-120,99"), item("3", 0))
        for t in (r["totals"], r["customers"][0]):
            self.assertEqual((t["gross"], t["overdue"]), (D("75.55"), D("75.55")))
            self.assertEqual((t["credit"], t["net"]), (D("120.99"), D("-45.44")))
        self.assertEqual(r["customers"][0]["open_count"], 1)
        self.assertEqual(r["totals"]["closed"], 1)

    def test_missing_and_sentinel_dates_are_unclassified(self):
        for due in ("", "01.01.0001", "0001-01-01"):
            with self.subTest(due=due):
                r = self.report(item(due=due, promise=offset(2)))
                t = r["totals"]
                self.assertEqual((t["unknown"], t["gross"], t["overdue"]), (100, 100, 0))
                self.assertEqual(r["calendar"], [])

    def test_promises_cannot_replace_contractual_terms(self):
        r = self.report(item("1", 30, due=offset(-10), promise=offset(3)),
                        item("2", 40, due=offset(4), promise=offset(-1)),
                        item("3", 60, due="", promise=AS_OF),
                        item("4", 0, promise=offset(-2)),
                        item("5", -20, promise=offset(-2)))
        t = r["totals"]
        self.assertEqual((t["overdue"], t["upcoming"], t["unknown"], t["missed"]), (30, 40, 60, 40))
        self.assertEqual([x["document"] for x in r["rows"] if x["missed"]], ["2"])
        self.assertEqual([e["date"] for e in r["calendar"]], [offset(4)])

    def test_dispute_and_missed_promise_overlap_without_double_counting(self):
        r = self.report(item("1", 110, dispute="Да", promise=offset(-1)),
                        item("2", 70, due=AS_OF, dispute="да"),
                        item("3", 10, dispute="нет"))
        t = r["totals"]
        self.assertEqual((t["gross"], t["overdue"], t["disputed"], t["overdue_disputed"],
                          t["missed"]), (190, 120, 180, 110, 110))

    def test_zero_and_credit_only_snapshot(self):
        r = self.report(item("1", 0), item("2", -35))
        t = r["totals"]
        self.assertEqual((t["gross"], t["overdue"], t["net"], t["closed"]), (0, 0, -35, 1))
        self.assertEqual(sum(g["count"] for g in r["aging"]), 0)

    def test_leap_day(self):
        f = self.source(item(snapshot="01.03.2024", issued="20.02.2024", due="28.02.2024"))
        self.assertEqual(ar.analyze(f, "2024-03-01")["rows"][0]["days"], 2)

    def test_installments_and_separate_accounts(self):
        r = self.report(item(stage="1"), item(stage="2", due=offset(1)),
                        item(stage="1", contract="Д-02"), item(stage="1", customer="Б"))
        self.assertEqual(len(r["rows"]), 4)
        self.assertEqual(len(r["customers"]), 2)
        self.assertEqual((r["totals"]["gross"], r["totals"]["overdue"]), (400, 300))

    def test_repeated_key_with_different_dates_or_amounts(self):
        for other in (item(), item(amount=44), item(due=offset(5)), item(issued="01.02.2026")):
            with self.subTest(other=other), self.assertRaises(ValueError):
                self.report(item(), other)

    def test_snapshot_cannot_mix_dates(self):
        for day in (offset(1), offset(-1), ""):
            with self.subTest(day=day), self.assertRaises(ValueError):
                self.report(item("1"), item("2", snapshot=day))

    def test_invalid_dates(self):
        for change in (dict(issued=""), dict(issued=offset(1), due=offset(2)),
                       dict(issued="01.01.0001"), dict(due="31.02.2026"),
                       dict(due="31.12.2025"), dict(promise="35.12.2026")):
            with self.subTest(change=change), self.assertRaises(ValueError):
                self.report(item(**change))

    def test_reject_bad_amounts(self):
        for amount in ("", "1.999", "1E3", "NaN", "inf", "--45", "1 2 30", "1 000,00 ₽"):
            with self.subTest(amount=amount), self.assertRaises(ValueError):
                self.report(item(amount=amount))

    def test_bad_keys_currency_and_dispute(self):
        for change in (dict(customer=""), dict(doc="  "), dict(currency="EUR"),
                       dict(dispute="возможно")):
            with self.subTest(change=change), self.assertRaises(ValueError):
                self.report(item(**change))

    def test_invalid_horizon(self):
        for days in (0, -1, 366):
            with self.subTest(days=days), self.assertRaises(ValueError):
                self.report(item(), horizon=days)

    def test_missing_or_ambiguous_header_and_malformed_row(self):
        for header, row in ((HEADER[1:], item()[1:]), (HEADER + ["Остаток"], item() + [10]),
                            (HEADER, item()[:-1])):
            with self.subTest(header=header), self.assertRaises(ValueError):
                ar.analyze(self.source(row, header=header), AS_OF)
        with self.assertRaises(ValueError):
            self.report()

    def test_windows_tsv_and_kopecks(self):
        f = self.source(item("1", "1\u00a0234,56", currency="руб."), item("2", "-0,01"),
                        sep="\t", encoding="cp1251")
        self.assertEqual(ar.analyze(f, AS_OF)["totals"]["net"], D("1234.55"))

    def test_csv_bom_and_quoted_names(self):
        name = 'Завод, "Восток"'
        f = self.source(item("0001", "0,01", customer=name, currency="₽"),
                        sep=",", encoding="utf-8-sig")
        r = ar.analyze(f, AS_OF)
        self.assertEqual((r["rows"][0]["document"], r["rows"][0]["customer"]), ("0001", name))
        self.assertEqual(r["totals"]["overdue"], D("0.01"))

    def test_summary_contains_no_identifiers(self):
        identifiers = ["DemoCustomer", "DemoContract", "DemoDoc", "DemoManager"]
        f = self.source(item(identifiers[2], customer=identifiers[0],
                             contract=identifiers[1], manager=identifiers[3]))
        original = f.read_bytes()
        p = self.command(f, "--top", "0")
        self.assertEqual(p.returncode, 0, p.stderr)
        report = json.loads(p.stdout)
        for k in ("rows", "customers"):
            self.assertFalse(report.get(k))
        for token in identifiers:
            self.assertNotIn(token, p.stdout + p.stderr)
        self.assertEqual(D(str(report["totals"]["overdue"])), 100)
        self.assertEqual(f.read_bytes(), original)

    def test_cli_errors_leave_no_report(self):
        path = self.root / "invalid.xlsx"
        result = self.command(self.source(item(amount="bad")), "--xlsx", str(path))
        self.assertNotEqual(result.returncode, 0)
        self.assertFalse(path.exists())

    def test_randomized_partitions_and_input_order(self):
        rng = random.Random(17122026)
        for trial in range(100):
            horizon = rng.randint(1, 45)
            rows = []
            fields = ["overdue", "today", "upcoming", "later", "unknown", "credit"]
            expected = dict.fromkeys(fields, 0)
            for i in range(rng.randint(3, 22)):
                delay = rng.choice([None, 0, rng.randint(-120, 100), horizon])
                cents = rng.randint(-25000, 95000)
                due = "" if delay is None else offset(delay)
                rows.append(item(str(i), f"{D(cents)/100:.2f}", due=due, customer=f"А-{i%4}"))
                group = ("credit" if cents < 0 else "unknown" if delay is None
                         else "later" if delay > horizon else "upcoming" if delay > 0
                         else "today" if delay == 0 else "overdue")
                expected[group] += abs(cents)
            with self.subTest(trial=trial):
                r = self.report(*rows, horizon=horizon)
                rng.shuffle(rows)
                again = self.report(*rows, horizon=horizon)
                t = r["totals"]
                for key in ("totals", "aging", "calendar"):
                    self.assertEqual(r[key], again[key])
                for key, cents in expected.items():
                    self.assertEqual(t[key], D(cents) / 100)
                    self.assertEqual(t[key], sum(c[key] for c in r["customers"]))
                self.assertEqual(t["gross"], sum(t[k] for k in fields[:-1]))
                self.assertEqual(t["net"], t["gross"] - t["credit"])
                self.assertEqual(sum(g["amount"] for g in r["aging"]), t["overdue"])
                self.assertEqual(sum(d["amount"] for d in r["calendar"]), t["today"] + t["upcoming"])

    @unittest.skipUnless(openpyxl, "Requires Excel extras")
    def test_xlsx_typed_dates_sheet_selection_and_formula_rejection(self):
        path = self.root / "accounts.xlsx"
        book = openpyxl.Workbook()
        self.addCleanup(book.close)
        sheet = book.create_sheet("Остатки")
        sheet.append(HEADER)
        sheet.append(item("0007", 355.55, due=date(2026, 12, 14), snapshot=date(2026, 12, 15)))
        book.save(path)
        with self.assertRaises(ValueError):
            ar.analyze(path, AS_OF)
        r = ar.analyze(path, AS_OF, sheet="Остатки")
        self.assertEqual(r["rows"][0]["document"], "0007")
        self.assertEqual(r["totals"]["overdue"], D("355.55"))
        sheet["F2"] = "=1+1"
        book.save(path)
        with self.assertRaises(ValueError):
            ar.analyze(path, AS_OF, sheet="Остатки")

    @unittest.skipUnless(openpyxl, "Requires Excel extras")
    def test_sample_workbook_trace_to_partial_payment(self):
        target = self.root / "sample.xlsx"
        ar.export(target, ar.analyze(SCRIPTS.parent / "sample.csv", AS_OF))
        wb = openpyxl.load_workbook(target)
        self.addCleanup(wb.close)
        sheet = wb["Документы"]
        self.assertEqual([sheet[a].value for a in ("B4", "D4", "O4", "P4", "Q4")],
                         ["РТ-101", 300000, 2, 500000, 200000])
        self.assertEqual([wb["Обзор"][a].value for a in ("A5", "D5", "G5", "J5")],
                         [1100000, 600000, 95000, 205000])

    @unittest.skipUnless(openpyxl, "Requires Excel extras")
    def test_workbook_sheets_and_literal_values(self):
        path = self.root / "Отчёт.xlsx"
        data = self.report(item("=2+2", customer="https://example.org"), item("0007", due=AS_OF))
        ar.export(path, data)
        wb = openpyxl.load_workbook(path)
        self.addCleanup(wb.close)
        self.assertEqual(wb.sheetnames, ["Обзор", "Документы", "Клиенты", "Календарь"])
        self.assertEqual(len(wb["Обзор"]._charts), 1)
        cells = [c for tab in wb for row in tab for c in row]
        self.assertFalse(any(c.data_type == "f" or c.hyperlink for c in cells))
        documents = [c.value for row in wb["Документы"] for c in row]
        for text in ("=2+2", "0007", "https://example.org"):
            self.assertIn(text, documents)

    @unittest.skipUnless(openpyxl, "Requires Excel extras")
    def test_export_cannot_overwrite_existing_file(self):
        target = self.root / "work.xlsx"
        target.write_bytes(b"original")
        with self.assertRaises((FileExistsError, ValueError)):
            ar.export(target, self.report(item()))
        self.assertEqual(target.read_bytes(), b"original")


if __name__ == "__main__":
    unittest.main(verbosity=2)
