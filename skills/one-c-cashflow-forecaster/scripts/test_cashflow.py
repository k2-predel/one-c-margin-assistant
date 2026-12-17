"""Synthetic forecast checks. Run python -B scripts/test_cashflow.py."""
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
import cashflow as cf

try:
    import openpyxl
    import xlsxwriter
except ImportError:
    openpyxl = None

START = "2026-12-28"
HEADER = (
    "Дата;Документ;Направление;Сумма;Подтверждено;Статус;"
    "Контрагент;Этап;Статья;Валюта;Организация"
).split(";")


def day(n):
    return (date.fromisoformat(START) + timedelta(days=n)).isoformat()


def payment(doc="0001", amount="100", offset=0, *, incoming=False, flag=None,
            status="План", party="Тест", stage="", category="Прочее",
            currency="RUB", company="Завод А"):
    if flag is None:
        flag = "да" if incoming else ""
    return [day(offset), doc, "Поступление" if incoming else "Выплата", amount,
            flag, status, party, stage, category, currency, company]


def rub(cents):
    return D(cents) / 100


class Cashflow(unittest.TestCase):
    def setUp(self):
        folder = tempfile.TemporaryDirectory()
        self.addCleanup(folder.cleanup)
        self.root = Path(folder.name)

    def source(self, *rows, header=HEADER, sep=";", encoding="utf-8"):
        path = self.root / ("calendar.tsv" if sep == "\t" else "calendar.csv")
        with path.open("w", encoding=encoding, newline="") as f:
            writer = csv.writer(f, delimiter=sep)
            writer.writerow(header)
            writer.writerows(rows)
        return path

    def report(self, *rows, opening=0, horizon=7, **opts):
        return cf.analyze(self.source(*rows), START, opening, horizon=horizon, **opts)

    def command(self, path, *args):
        return subprocess.run([sys.executable, "-X", "utf8", "-B", str(SCRIPTS / "cashflow.py"),
                               str(path), "--start", START, "--opening", "100", *args],
                              capture_output=True, encoding="utf-8", timeout=30)

    def test_demo_three_scenarios(self):
        r = cf.analyze(SCRIPTS.parent / "sample.csv", "2026-12-15", 500000, horizon=14, reserve=100000)
        self.assertFalse(r["warnings"])
        self.assertEqual(r["counts"], dict(included=11, excluded=2, beyond=1))
        a, b, c = [s["totals"] for s in r["scenarios"]]
        self.assertEqual((a["first_intraday_amount"], a["first_gap_amount"], a["ending"]),
                         (50000, 80000, 220000))
        self.assertEqual((b["first_gap_amount"], b["peak_gap"], b["min_date"], b["reserve_need"]),
                         (80000, 400000, "2026-12-22", 500000))
        self.assertEqual((b["ending"], c["ending"]), (40000, -410000))
        self.assertEqual(r["scenarios"][1]["gaps"][1]["recovery"], "2026-12-25")

    def test_warn_incomplete_calendar(self):
        for row in (payment(offset=8), payment(), payment(incoming=True)):
            self.assertTrue(self.report(row)["warnings"])

    def test_installment_and_whole_document_rejected(self):
        with self.assertRaises(ValueError):
            self.report(payment(stage="1"), payment())

    @unittest.skipUnless(openpyxl, "Requires Excel extras")
    def test_workbook_scenario_trace_and_organization(self):
        report = cf.analyze(SCRIPTS.parent / "sample.csv", "2026-12-15", 500000, 14, 100000)
        path = self.root / "demo.xlsx"
        cf.export(path, report)
        wb = openpyxl.load_workbook(path)
        self.addCleanup(wb.close)
        cover = wb["Обзор"]
        self.assertIn("Завод Маяк", cover["A2"].value)
        self.assertEqual([cover[k].value for k in ("A5", "E5", "I5", "M5")],
                         [500000, 80000, 220000, 100000])
        self.assertEqual([wb["Календарь"][k].value for k in ("E11", "F11", "G11")],
                         [50000, -400000, -400000])
        self.assertEqual(len(cover._charts[0].series), 4)

    def test_minimum_headers_and_defaults(self):
        path = self.source(payment()[:6], header=HEADER[:6])
        report = cf.analyze(path, START, 20)
        self.assertEqual((report["start"], report["end"], report["horizon"],
                          report["delay"], report["reserve"]), (START, day(29), 30, 7, 0))
        self.assertEqual([s["key"] for s in report["scenarios"]], ["plan", "delayed", "confirmed"])
        self.assertEqual(report["rows"][0]["line"], 2)
        self.assertEqual(report["scenarios"][0]["totals"]["ending"], -80)

    def test_one_day_inclusive_and_later_rows(self):
        report = self.report(payment("1", 75), payment("2", 999, 1), horizon=1, opening=100)
        self.assertEqual(report["end"], START)
        self.assertEqual((report["counts"]["included"], report["counts"]["beyond"]), (1, 1))
        for s in report["scenarios"]:
            self.assertEqual(len(s["days"]), 1)
            self.assertEqual(s["totals"]["ending"], 25)

    def test_leap_day(self):
        row = payment()
        row[0] = "29.02.2024"
        r = cf.analyze(self.source(row), "2024-02-28", "0", horizon=3)
        self.assertEqual(r["end"], "2024-03-01")
        self.assertEqual(r["scenarios"][0]["totals"]["first_gap"], "2024-02-29")

    def test_delay_crosses_year_without_moving_outflows(self):
        r = self.report(payment("A", 70, 2, incoming=True, flag="нет"),
                        payment("B", 10, 2, incoming=True),
                        payment("C", 50, 2), delay=3)
        plan, delayed, confirmed = r["scenarios"]
        self.assertEqual([s["days"][2]["closing"] for s in r["scenarios"]], [30, -40, -40])
        self.assertEqual([s["totals"]["ending"] for s in r["scenarios"]], [30, 30, -40])
        self.assertFalse(plan["gaps"])
        self.assertEqual(delayed["gaps"][0]["recovery"], "2027-01-02")
        self.assertEqual(confirmed["gaps"][0]["recovery"], "")

    def test_delay_on_and_beyond_last_day(self):
        r = self.report(payment("A", 120, 3, incoming=True, flag="нет"),
                        payment("B", 90, 4, incoming=True, flag="нет"), delay=3)
        self.assertEqual([s["totals"]["inflow"] for s in r["scenarios"]], [210, 120, 0])
        self.assertEqual(r["scenarios"][1]["days"][-1]["inflow"], 120)

    def test_zero_delay_still_distinguishes_unconfirmed(self):
        r = self.report(payment(incoming=True, flag="нет"), delay=0)
        plan, delayed, confirmed = r["scenarios"]
        self.assertEqual(plan["days"], delayed["days"])
        self.assertEqual(confirmed["totals"]["ending"], 0)

    def test_longest_horizon_and_delay(self):
        r = self.report(payment(incoming=True, flag="нет"), delay=365, horizon=366)
        self.assertEqual(r["end"], day(365))
        shifted = r["scenarios"][1]["days"]
        self.assertEqual((len(shifted), shifted[-1]["inflow"]), (366, 100))

    def test_no_gap_at_zero_balance(self):
        p = self.report(payment(), opening=100)["scenarios"][0]
        self.assertFalse(p["gaps"])
        for key in ("first_gap", "first_reserve", "first_intraday"):
            self.assertEqual(p["totals"][key], "")
        for key in ("gap_days", "peak_gap", "reserve_need", "intraday_need"):
            self.assertEqual(p["totals"][key], 0)

    def test_intraday_warning_without_closing_gap(self):
        rows = [payment("A", 140, 1), payment("B", 160, 1, incoming=True)]
        for order in (rows, rows[::-1]):
            p = self.report(*order, opening="50")["scenarios"][0]
            t = p["totals"]
            self.assertEqual((t["first_intraday"], t["intraday_need"]), (day(1), 90))
            self.assertEqual((t["first_gap"], t["ending"]), ("", 70))
            self.assertEqual(p["days"][1]["intraday_need"], 90)

    def test_reserve_breach_before_gap(self):
        p = self.report(payment("1", 40, 1), payment("2", 95, 3),
                        opening=100, reserve="75")["scenarios"][0]
        t = p["totals"]
        self.assertEqual((t["first_reserve"], t["first_gap"]), (day(1), day(3)))
        self.assertEqual((t["minimum"], t["peak_gap"], t["reserve_need"]), (-35, 35, 110))
        self.assertEqual(p["days"][1]["reserve_need"], 15)

    def test_at_exact_reserve(self):
        t = self.report(payment(), opening=120, reserve=20)["scenarios"][0]["totals"]
        self.assertEqual((t["first_reserve"], t["reserve_need"], t["ending"]), ("", 0, 20))

    def test_multiple_distinct_gaps_and_recovery_to_zero(self):
        p = self.report(payment("A", 50), payment("B", 20, 2),
                        payment("C", 70, 3, incoming=True), payment("D", 30, 5))["scenarios"][0]
        self.assertEqual([d["closing"] for d in p["days"]], [-50, -50, -70, 0, 0, -30, -30])
        t = p["totals"]
        self.assertEqual((t["min_date"], t["gap_days"], t["peak_gap"]), (day(2), 5, 70))
        a, b = p["gaps"]
        self.assertEqual((a["start"], a["end"], a["days"], a["recovery"]),
                         (START, day(2), 3, day(3)))
        self.assertEqual((a["peak_date"], a["peak_gap"]), (day(2), 70))
        self.assertEqual((b["start"], b["end"], b["days"], b["recovery"]),
                         (day(5), day(6), 2, ""))

    def test_peak_is_not_sum_of_daily_deficits(self):
        p = self.report(payment("A", 17), payment("B", 17, 3, incoming=True))["scenarios"][0]
        t = p["totals"]
        self.assertEqual((t["min_date"], t["gap_days"], t["peak_gap"]), (START, 3, 17))
        self.assertEqual(p["gaps"][0]["peak_gap"], 17)

    def test_executed_cancelled_and_later_excluded(self):
        r = self.report(payment("А", 100, -1, status="Исполнено"),
                        payment("Б", 300, 0, status="Отменено"),
                        payment("В", 400, 9, status="Отменено"),
                        payment("Г", 500, 7, incoming=True),
                        payment("Д", 200, 6, incoming=True), opening=50)
        counts = r["counts"]
        self.assertEqual((counts["included"], counts["excluded"], counts["beyond"]), (1, 3, 1))
        for s in r["scenarios"]:
            self.assertEqual(s["totals"]["ending"], 250)

    def test_past_plan_must_be_reconciled(self):
        for incoming in (True, False):
            with self.subTest(incoming=incoming), self.assertRaises(ValueError):
                self.report(payment("1", offset=-1, incoming=incoming), payment("2"))

    def test_execution_cannot_overlap_forecast(self):
        for when in (0, 1, 7):
            with self.subTest(offset=when), self.assertRaises(ValueError):
                self.report(payment("1", offset=when, status="Исполнено"), payment("2"))

    def test_duplicate_stage_rejected_across_dates_and_parties(self):
        for other in (payment(stage="1"), payment(stage="1", offset=1, amount="20", party="А")):
            with self.assertRaises(ValueError):
                self.report(payment(stage="1"), other)

    def test_distinct_installments(self):
        r = self.report(payment(stage="1"), payment(stage="2", offset=2, amount=50))
        self.assertEqual(r["scenarios"][0]["totals"]["outflow"], 150)

    def test_single_organization_and_rubles_only(self):
        for other in (payment("2", company="Завод Б"), payment("2", currency="USD")):
            with self.assertRaises(ValueError):
                self.report(payment(), other)

    def test_receipt_requires_confirmation_status(self):
        for flag in ("", "неизвестно"):
            with self.subTest(flag=flag), self.assertRaises(ValueError):
                self.report(payment(incoming=True, flag=flag))

    def test_required_row_values(self):
        for index, bad in [(0, "31.12.0000"), (0, "31.02.2027"), (0, ""),
                           (1, " "), (2, "Конвертация"), (5, "В работе")]:
            row = payment()
            row[index] = bad
            with self.subTest(column=index, value=bad), self.assertRaises(ValueError):
                self.report(row)

    def test_reject_bad_money(self):
        for amount in ("", "0", "-100", "1,013", "1e4", "NaN", "inf", "1 2 3", "20 ₽"):
            with self.subTest(amount=amount), self.assertRaises(ValueError):
                self.report(payment(amount=amount))

    def test_invalid_options(self):
        for opts in (dict(horizon=0), dict(horizon=367), dict(delay=-1), dict(delay=366),
                     dict(opening="-1"), dict(reserve="-0.01"), dict(opening="1,001")):
            with self.subTest(opts=opts), self.assertRaises(ValueError):
                self.report(payment(), **opts)

    def test_invalid_headers_and_ragged_rows(self):
        for header, row in ((HEADER[1:], payment()[1:]), (HEADER + ["Сумма"], payment() + [1]),
                            (HEADER, payment()[:-1])):
            with self.subTest(header=header), self.assertRaises(ValueError):
                cf.analyze(self.source(row, header=header), START, 0)

    def test_tsv_cp1251_precision(self):
        path = self.source(payment("1", "1\u00a0234,56"), payment("2", "0,01", incoming=True),
                           encoding="cp1251", sep="\t")
        t = cf.analyze(path, START, "1234.54")["scenarios"][0]["totals"]
        self.assertEqual((t["ending"], t["intraday_need"]), (D("-0.01"), D("0.02")))

    def test_csv_quotes_and_document_codes(self):
        name = 'Склад, "Тест"'
        src = self.source(payment("0001", party=name), sep=",", encoding="utf-8-sig")
        r = cf.analyze(src, START, 100)["rows"][0]
        self.assertEqual((r["document"], r["party"]), ("0001", name))

    def test_console_summary_hides_identifiers_and_preserves_input(self):
        identifiers = ["SECRET_DOC", "SECRET_PARTY", "SECRET_STAGE", "SECRET_CATEGORY", "SECRET_COMPANY"]
        src = self.source(payment(identifiers[0], party=identifiers[1], stage=identifiers[2],
                                  category=identifiers[3], company=identifiers[4]))
        original = src.read_bytes()
        proc = self.command(src, "--top", "0", "--horizon", "2", "--delay", "3", "--reserve", "40")
        self.assertEqual(proc.returncode, 0, proc.stderr)
        summary = json.loads(proc.stdout)
        self.assertFalse(summary.get("rows"))
        for token in identifiers:
            self.assertNotIn(token, proc.stdout + proc.stderr)
        self.assertEqual(D(str(summary["scenarios"][0]["totals"]["reserve_need"])), 40)
        self.assertEqual(src.read_bytes(), original)

    def test_invalid_input_does_not_create_report(self):
        dest = self.root / "invalid.xlsx"
        proc = self.command(self.source(payment(amount="bad")), "--xlsx", str(dest))
        self.assertNotEqual(proc.returncode, 0)
        self.assertFalse(dest.exists())

    def test_randomized_balances_and_input_order(self):
        rng = random.Random(17122026)
        for trial in range(100):
            horizon, delay = rng.randint(1, 25), rng.randint(0, 10)
            opening, reserve = rng.randrange(50000), rng.randrange(30000)
            rows, flows = [], []
            for i in range(rng.randint(2, 25)):
                when = rng.randrange(horizon + (2 if i else 0))
                cents = rng.randint(1, 20000)
                kind = rng.choice(["out", "firm", "tentative"])
                rows.append(payment(str(i), f"{rub(cents):.2f}", when, incoming=kind != "out",
                                    flag="нет" if kind == "tentative" else None))
                flows.append((when, cents, kind))
            opts = dict(horizon=horizon, delay=delay, opening=str(rub(opening)), reserve=str(rub(reserve)))
            with self.subTest(trial=trial):
                scenarios = self.report(*rows, **opts)["scenarios"]
                rng.shuffle(rows)
                again = self.report(*rows, **opts)["scenarios"]
                for s, other in zip(scenarios, again):
                    self.assertEqual(s["totals"], other["totals"])
                    self.assertEqual(s["gaps"], other["gaps"])
                    # Independent integer-kopeck oracle using cumulative sums at each date.
                    shift = {"plan": 0, "delayed": delay, "confirmed": horizon}[s["key"]]
                    scheduled = [(d + (shift if kind == "tentative" else 0),
                                  -c if kind == "out" else c) for d, c, kind in flows]
                    closes = [opening + sum(c for d, c in scheduled if d <= n) for n in range(horizon)]
                    self.assertEqual([r["closing"] for r in s["days"]], list(map(rub, closes)))
                    self.assertEqual([r["opening"] for r in s["days"]], list(map(rub, [opening] + closes[:-1])))
                    self.assertEqual([r["gap"] for r in s["days"]], [rub(max(0, -x)) for x in closes])
                    t = s["totals"]
                    self.assertEqual(t["ending"], rub(opening) + t["inflow"] - t["outflow"])
                    self.assertEqual(t["minimum"], rub(min(closes)))
                    self.assertEqual(t["min_date"], day(closes.index(min(closes))))
                    self.assertEqual(t["gap_days"], sum(c < 0 for c in closes))
                    self.assertEqual(t["gap_days"], sum(g["days"] for g in s["gaps"]))
                    self.assertEqual(t["peak_gap"], rub(max(0, -min(closes))))
                    self.assertEqual(t["reserve_need"], rub(max(0, reserve - min(closes))))

    @unittest.skipUnless(openpyxl, "Requires Excel extras")
    def test_excel_typed_dates_sheet_choice_and_formula_rejection(self):
        path = self.root / "input.xlsx"
        wb = openpyxl.Workbook()
        self.addCleanup(wb.close)
        sheet = wb.create_sheet("План")
        sheet.append(HEADER)
        row = payment("0007", 315.17)
        row[0] = date.fromisoformat(START)
        sheet.append(row)
        wb.save(path)
        with self.assertRaises(ValueError):
            cf.analyze(path, START, 0)
        report = cf.analyze(path, START, 0, sheet="План")
        self.assertEqual(report["rows"][0]["document"], "0007")
        self.assertEqual(report["scenarios"][0]["totals"]["peak_gap"], D("315.17"))
        sheet["D2"] = "=10+20"
        wb.save(path)
        with self.assertRaises(ValueError):
            cf.analyze(path, START, 0, sheet="План")

    @unittest.skipUnless(openpyxl, "Requires Excel extras")
    def test_excel_structure_and_literal_payment_text(self):
        path = self.root / "Разрывы.xlsx"
        cf.export(path, self.report(payment("=2+2", party="https://example.org"), payment("0007")))
        wb = openpyxl.load_workbook(path)
        self.addCleanup(wb.close)
        self.assertEqual(wb.sheetnames, ["Обзор", "Календарь", "Разрывы", "Платежи"])
        self.assertTrue(wb["Обзор"]._charts)
        self.assertFalse(any(c.data_type == "f" or c.hyperlink for ws in wb for row in ws for c in row))
        cells = [c.value for row in wb["Платежи"] for c in row]
        for text in ("=2+2", "https://example.org", "0007"):
            self.assertIn(text, cells)

    @unittest.skipUnless(openpyxl, "Requires Excel extras")
    def test_existing_file_and_wrong_extension_protected(self):
        report = self.report(payment())
        target = self.root / "existing.xlsx"
        target.write_bytes(b"keep me")
        with self.assertRaises((FileExistsError, ValueError)):
            cf.export(target, report)
        self.assertEqual(target.read_bytes(), b"keep me")
        with self.assertRaises(ValueError):
            cf.export(self.root / "wrong.csv", report)


if __name__ == "__main__":
    unittest.main(verbosity=2)
