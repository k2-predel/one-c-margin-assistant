"""Synthetic checkout, historical replay and workbook checks. Run python -B scripts/test_churn.py."""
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
from churn import analyze, export

try:
    import openpyxl
    import xlsxwriter
except ImportError:
    openpyxl = None


HEADER = ("Организация;Валюта;Дата;Операция;Код операции;Код продажи;"
          "Код клиента;Клиент;Менеджер;Сумма").split(";")
AS_OF = date(2026, 12, 15)


def ago(days):
    return (AS_OF - timedelta(days=days)).isoformat()


def operation(code="А", age=0, amount=100, *, ref="", op=None, name=None, manager="Анна"):
    return ["Завод", "RUB", ago(age), "Возврат" if ref else "Продажа", op or f"{code}-{age}",
            ref, code, name or f"Покупатель {code}", manager, amount]


def regular(code="А", idle=20, step=10, amount=100, **kw):
    return [operation(code, idle + j * step, amount, **kw) for j in range(4)]


def history(amount=500):
    # Cutoffs 90, 60 and 30 days ago expose [A,B], [B], [B]. A's big sale cannot offset B.
    return (regular("A", 120) + regular("B", 120, amount=200) +
            [operation("A", 89, 600), operation("B", 10, amount)] + regular("C", amount=1000))


def round_ratio(n, d):
    """Positive exact fraction rounded to nearest integer, half up."""
    return (2*n + d) // (2*d)


def median2(values):
    """Twice the median as an integer, preserving half-kopecks and half-days."""
    v = sorted(values)
    return v[len(v)//2] + v[(len(v)-1)//2]


def snapshot(ledger, cut, horizon):
    """Independent oracle. Ledger entries hold ages and integer kopecks, including linked credits."""
    totals = {}
    for age, value, credit_age, credit in ledger:
        if age >= cut:
            net = value - (credit if credit_age >= cut else 0)
            if net:
                totals[age] = totals.get(age, 0) + net
    recent = sorted(totals)[:7]
    if len(recent) < 4:
        return "Мало данных", 0
    gaps = [older-newer for newer, older in zip(recent, recent[1:])]
    cycle2, idle = median2(gaps), recent[0]-cut
    if 2 * max(gaps) > 3 * cycle2:
        return "Нерегулярно", 0
    if idle > max(180, 3 * cycle2):
        return "Архив", 0
    status = "Пауза" if 2*idle >= 3*cycle2 else "Задержка" if 4*idle >= 3*cycle2 else "В ритме"
    base = round_ratio(median2([totals[d] for d in recent])*horizon, cycle2)
    return status, base


def replay(portfolio, cut, horizon):
    end = cut-horizon
    result = {}
    for code, ledger in portfolio.items():
        status, base = snapshot(ledger, cut, horizon)
        if status in ("Задержка", "Пауза"):
            actual = sum(value - (credit if credit_age >= end else 0)
                         for age, value, credit_age, credit in ledger if end <= age < cut)
            result[code] = (base, actual, max(base-actual, 0))
    return result


def training(windows):
    visits = [(code, v) for w in windows for code, v in w.items()]
    if len(visits) < 3 or len({c for c, v in visits}) < 2:
        return None
    return sum(v[2] for c, v in visits), sum(v[0] for c, v in visits)


class Churn(unittest.TestCase):
    def setUp(self):
        temp = tempfile.TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        self.root = Path(temp.name)

    def source(self, rows, header=HEADER, sep=";", encoding="utf-8"):
        path = self.root / ("input.tsv" if sep == "\t" else "input.csv")
        with path.open("w", newline="", encoding=encoding) as f:
            writer = csv.writer(f, delimiter=sep)
            writer.writerow(header)
            writer.writerows(rows)
        return path

    def report(self, rows, cutoff=AS_OF.isoformat(), horizon=30, **options):
        return analyze(self.source(rows, **options), cutoff, horizon=horizon)

    def customer(self, rows, **options):
        return self.report(rows, **options)["customers"][0]

    def command(self, src, *options):
        return subprocess.run([sys.executable, "-X", "utf8", "-B", str(SCRIPTS / "churn.py"),
                               str(src), "--as-of", AS_OF.isoformat(), *options],
                              capture_output=True, encoding="utf-8", timeout=30)

    def test_regular_customer_and_calendar_dates(self):
        r = self.report(regular(idle=7), cutoff=AS_OF)
        self.assertEqual((r["org"], r["rows"], r["start"], r["as_of"], r["end"]),
                         ("Завод", 4, ago(37), ago(0), "2027-01-14"))
        c = r["customers"][0]
        self.assertEqual((c["days"], c["idle"], c["last"], c["cycle"], c["due"], c["ticket"]),
                         (4, 7, ago(7), 10, ago(-3), 100))
        self.assertEqual((c["status"], c["baseline"], c["risk"], c["forecast"]), ("В ритме", 300, 0, 0))
        self.assertTrue(c["action"])

    def test_status_boundaries_and_archived_accounts(self):
        for idle, status in [(14, "В ритме"), (15, "Задержка"), (29, "Задержка"), (30, "Пауза"),
                             (180, "Пауза"), (181, "Архив")]:
            with self.subTest(idle=idle):
                c = self.customer(regular(idle=idle))
                self.assertEqual(c["status"], status)
                self.assertEqual(c["baseline"], 0 if idle > 180 else 300)
                self.assertEqual(c["risk"], 300 if 15 <= idle <= 180 else 0)

    def test_slow_cycle_extends_archive_boundary(self):
        self.assertEqual(self.customer(regular(idle=360, step=60))["status"], "Пауза")
        self.assertEqual(self.customer(regular(idle=361, step=60))["status"], "Архив")

    def test_only_four_distinct_days_are_enough(self):
        rows = [operation(age=d) for d in (1, 3, 7)] + [operation(age=3, op="ещё")]
        c = self.customer(rows)
        self.assertEqual((c["days"], c["status"], c["risk"]), (3, "Мало данных", 0))
        for field in ("ticket", "cycle", "due"):
            self.assertIsNone(c[field])

    def test_merge_documents_before_median(self):
        rows = [operation(age=i*10, amount=a) for i, a in enumerate([20, 30, 100, 200])]
        rows += [operation(age=0, amount=280, op="ещё")]
        c = self.customer(rows)
        self.assertEqual((c["days"], c["ticket"], c["baseline"]), (4, 150, 450))

    def test_fractional_cycle_and_due_rounding(self):
        rows = [operation(age=d) for d in (14, 22, 31, 41, 52)]
        c = self.customer(rows)
        self.assertEqual((c["cycle"], c["status"], c["due"], c["baseline"]),
                         (D("9.5"), "В ритме", ago(4), D("315.79")))
        self.assertEqual(self.customer(rows, cutoff=ago(-1))["status"], "Задержка")

    def test_half_kopecks_retained_until_baseline(self):
        rows = [operation(age=i*10, amount=a) for i, a in enumerate(["1", "1", "1.01", "2"])]
        self.assertEqual(self.customer(rows)["baseline"], D("3.02"))
        self.assertEqual(self.customer(rows, horizon=20)["baseline"], D("2.01"))

    def test_last_seven_days_limit_both_amounts_and_gaps(self):
        rows = [operation(age=10*d, amount=d+1) for d in range(7)] + [operation(age=500, amount=999)]
        c = self.customer(rows)
        self.assertEqual((c["days"], c["status"], c["cycle"], c["ticket"]), (8, "В ритме", 10, 4))

    def test_irregular_only_beyond_triple_median(self):
        rows = [operation(age=d) for d in (15, 25, 35)]
        self.assertEqual(self.customer(rows + [operation(age=65)])["status"], "Задержка")
        c = self.customer(rows + [operation(age=66)])
        self.assertEqual((c["status"], c["baseline"], c["due"]), ("Нерегулярно", 0, None))

    def test_horizon_changes_scale_not_risk_status(self):
        for h in (7, 45, 90):
            r = self.report(regular(), horizon=h)
            self.assertEqual((r["horizon"], r["end"], r["summary"]["risk"]), (h, ago(-h), 10*h))
            self.assertEqual([(w["cut"], w["end"]) for w in r["windows"]],
                             [(ago(i*h), ago((i-1)*h)) for i in range(6, 0, -1)])

    def test_namesakes_have_separate_histories_sorted_by_risk_then_id(self):
        rows = sum([regular(c, amount=a, name="ООО Союз") for c, a in (("2", 100), ("1", 100), ("3", 500))], [])
        r = self.report(rows)
        self.assertEqual([c["code"] for c in r["customers"]], ["3", "1", "2"])
        self.assertEqual((r["summary"]["total"], r["summary"]["risk"]), (3, 2100))

    def test_manager_is_latest_by_date_not_file_position(self):
        rows = regular()
        rows[0][8] = "Игорь"
        r = self.report(rows)
        self.assertEqual((r["customers"][0]["manager"], len(r["managers"])), ("Игорь", 1))
        self.assertEqual((r["managers"][0]["manager"], r["managers"][0]["risk"]), ("Игорь", 300))

    def test_managers_and_status_reconciliation(self):
        rows = (regular("A") + regular("B", 35, manager="Елена") + regular("C", 181) +
                regular("D", 1) + [operation("E", 10)] + [operation("F", d) for d in (0, 1, 2, 7)])
        r = self.report(rows)
        keys = ["total", "regular", "at_risk", "delayed", "paused", "excluded", "baseline", "risk"]
        self.assertEqual([r["summary"][k] for k in keys], [6, 3, 2, 1, 1, 3, 900, 600])
        self.assertEqual(len(r["managers"]), 2)
        for key in keys:
            self.assertEqual(sum(m[key] for m in r["managers"]), r["summary"][key], key)

    def test_multiple_credits_before_sale_in_input(self):
        rows = [operation(age=i*10, amount=a) for i, a in enumerate([500, 500, 140, 60])]
        rows = [operation(age=d, amount=200, ref="А-10", op=f"В{d}") for d in (0, 3)] + rows
        c = self.customer(rows)
        self.assertEqual((c["days"], c["ticket"], c["baseline"]), (4, 120, 360))

    def test_credit_cannot_reactivate_customer(self):
        rows = regular(idle=20) + [operation(age=0, ref="А-20", amount=60)]
        c = self.customer(rows)
        self.assertEqual((c["last"], c["days"], c["status"]), (ago(20), 4, "Задержка"))

    def test_full_credit_removes_last_day_only_when_final_sale_is_gone(self):
        rows = regular() + [operation(age=20, op="дубль"), operation(age=0, ref="А-20")]
        self.assertEqual(self.customer(rows)["days"], 4)
        c = self.customer(rows + [operation(age=0, ref="дубль", op="В")])
        self.assertEqual((c["days"], c["last"], c["status"]), (3, ago(30), "Мало данных"))

    def test_full_credit_has_no_retained_day(self):
        c = self.customer([operation(age=5), operation(age=5, ref="А-5", op="В")])
        self.assertEqual((c["days"], c["idle"], c["last"], c["risk"]), (0, None, None, 0))

    def test_future_sales_and_credits_excluded(self):
        rows = regular()
        r = self.report(rows + [operation(age=-1), operation(age=-2, ref="А-20")])
        self.assertEqual((r["skipped"], r["rows"]), (2, 4))
        prior = self.report(rows)
        for key in ("customers", "summary", "windows", "validation"):
            self.assertEqual(prior[key], r[key])

    def test_surplus_of_one_client_cannot_cover_another(self):
        w = self.report(history())["windows"][-3]
        self.assertEqual((w["at_risk"], w["risk"], w["actual"], w["shortfall"], w["returned"]),
                         (2, 900, 600, 600, 1))
        self.assertEqual(w["loss_pct"], D("66.67"))

    def test_historical_exposure_weighting_and_full_precision(self):
        t = self.report(history())["summary"]
        self.assertEqual((t["exposures"], t["clients"], t["risk"]), (4, 2, 3000))
        # 1300 / 2100, not 61.90% rounded before multiplication and not an average of rates.
        self.assertEqual((t["loss_pct"], t["forecast"]), (D("61.90"), D("1857.14")))

    def test_validation_uses_earlier_windows_only_then_refits(self):
        r1, r2 = self.report(history()), self.report(history(1300))
        for r in (r1, r2):
            v = r["validation"]
            self.assertEqual((v["loss_pct"], v["forecast"]), (80, 480))
        self.assertEqual((r1["validation"]["actual"], r1["validation"]["error"]), (100, 380))
        self.assertEqual((r2["validation"]["actual"], r2["validation"]["error"]), (0, 480))
        self.assertNotEqual(r1["summary"]["forecast"], r2["summary"]["forecast"])

    def test_risk_set_uses_only_sales_retained_at_historical_cut(self):
        rows = regular("A", 50) + [operation("A", 15, ref="A-50")]
        r = self.report(rows)
        self.assertEqual(r["summary"]["regular"], 0)
        w = r["windows"][-1]
        self.assertEqual((w["risk"], w["actual"], w["shortfall"]), (300, 0, 300))

    def test_net_sale_at_window_end_and_later_credit(self):
        rows = regular("A", 80) + [operation("A", 30, 180)]
        rows += [operation("A", 30, 80, ref="A-30", op="В1"),
                 operation("A", 29, 100, ref="A-30", op="В2")]
        w = self.report(rows)["windows"][-2]
        self.assertEqual((w["end"], w["actual"], w["returned"], w["shortfall"]), (ago(30), 100, 1, 200))

    def test_window_edges_and_unrelated_sales(self):
        rows = regular("A", 50) + [operation("A", 0, 300), operation("Z", 1, 10000)]
        w = self.report(rows)["windows"][-1]
        self.assertEqual((w["at_risk"], w["actual"], w["shortfall"], w["loss_pct"]), (1, 300, 0, 0))

    def test_single_account_with_many_exposures_not_sufficient(self):
        t = self.report(regular(idle=180))["summary"]
        self.assertEqual((t["clients"], t["exposures"]), (1, 5))
        self.assertIsNone(t["loss_pct"])
        self.assertIsNone(t["forecast"])

    def test_two_exposures_unknown_not_zero(self):
        r = self.report(regular("A", 50) + regular("B", 50))
        self.assertEqual((r["summary"]["clients"], r["summary"]["exposures"]), (2, 2))
        self.assertIsNone(r["summary"]["loss_pct"])
        self.assertIsNone(r["managers"][0]["forecast"])
        self.assertTrue(all(c["forecast"] is None for c in r["customers"]))
        self.assertTrue(r["warnings"])

    def test_minimum_three_observations_two_clients(self):
        r = self.report(regular("A", 80) + regular("B", 50))
        t = r["summary"]
        self.assertEqual((t["clients"], t["exposures"], t["loss_pct"], t["forecast"]), (2, 3, 100, 600))
        for key in ("loss_pct", "forecast", "error"):
            self.assertIsNone(r["validation"][key])

    def test_calibrated_zero_not_missing(self):
        rows = regular("D", 20)
        for code in "ABC":
            rows += regular(code, 60) + [operation(code, 0, 400)]
        t = self.report(rows)["summary"]
        self.assertEqual((t["loss_pct"], t["risk"], t["forecast"]), (0, 300, 0))

    def test_round_each_forecast_then_sum(self):
        rows = regular("D", amount="0.01") + regular("E", amount="0.01", manager="Игорь")
        for code in "ABC":
            rows += regular(code, 60) + [operation(code, 0, 150)]
        r = self.report(rows)
        self.assertEqual((r["summary"]["loss_pct"], r["summary"]["forecast"]), (50, D(".04")))
        self.assertEqual([m["forecast"] for m in r["managers"]], [D(".02"), D(".02")])

    def test_nonuniform_input_order_preserves_results(self):
        rows = history() + [operation("A", 40, 100, ref="A-89")]
        r = self.report(rows)
        random.Random(739).shuffle(rows)
        other = self.report(rows)
        for key in ("summary", "validation", "windows", "customers"):
            self.assertEqual(other[key], r[key])

    def test_100_synthetic_portfolios_against_integer_replay(self):
        rng = random.Random(20261217)
        for trial in range(100):
            horizon = rng.choice([7, 14, 30, 45, 90])
            portfolio, rows = {}, []
            for i in range(10):
                code = f"K{i}"
                ledger = portfolio[code] = []
                idle, interval = rng.randint(0, 220), rng.randint(2, 45)
                for j in range(rng.randint(2, 12)):
                    age = idle+j*interval+rng.randint(0, 3)
                    value = rng.randint(100, 500000)
                    key = f"{code}-{j}"
                    rows.append(operation(code, age, D(value)/100, op=key))
                    credit = rng.choice([0, 0, 0, value, rng.randint(1, value)])
                    credit_age = rng.randint(0, age)
                    if credit:
                        rows.append(operation(code, credit_age, D(credit)/100, op=f"R{key}", ref=key))
                    ledger.append((age, value, credit_age, credit))
            rng.shuffle(rows)
            with self.subTest(trial=trial, days=horizon):
                r = self.report(rows, horizon=horizon)
                history_rows = [replay(portfolio, horizon*i, horizon) for i in range(6, 0, -1)]
                for w, ref in zip(r["windows"], history_rows):
                    self.assertEqual(w["at_risk"], len(ref))
                    self.assertEqual(w["returned"], sum(v[1] > 0 for v in ref.values()))
                    for k, key in enumerate(("risk", "actual", "shortfall")):
                        self.assertEqual(w[key]*100, sum(v[k] for v in ref.values()), key)
                prior = training(history_rows[:-1])
                if prior and history_rows[-1]:
                    expected = sum(round_ratio(v[0]*prior[0], prior[1]) for v in history_rows[-1].values())
                    self.assertEqual(r["validation"]["forecast"]*100, expected)
                model = training(history_rows)
                self.assertEqual(len(r["customers"]), len(portfolio))
                for c in r["customers"]:
                    status, base = snapshot(portfolio[c["code"]], 0, horizon)
                    risk = base if status in ("Задержка", "Пауза") else 0
                    self.assertEqual((c["status"], c["baseline"]*100, c["risk"]*100), (status, base, risk))
                    expected = D(round_ratio(risk*model[0], model[1]))/100 if model else None
                    self.assertEqual(c["forecast"], expected if risk else 0)
                self.assertEqual(sum(c["risk"] for c in r["customers"]), r["summary"]["risk"])
                if model:
                    self.assertEqual(sum(c["forecast"] for c in r["customers"]), r["summary"]["forecast"])

    def test_duplicate_operation_across_sale_and_credit(self):
        for other in (operation("B", op="X"), operation(age=0, ref="X", op="X")):
            with self.assertRaises(ValueError):
                self.report([operation(age=1, op="X"), other])

    def test_reference_is_for_returns_only(self):
        for kind, ref in (("Продажа", "А-1"), ("Возврат", ""), ("Оплата", "")):
            r = operation()
            r[3], r[5] = kind, ref
            with self.assertRaises(ValueError):
                self.report([operation(age=1), r])

    def test_return_must_link_existing_sale_to_same_customer(self):
        for other in (operation(ref="нет"), operation("B", ref="А-1"),
                      operation(age=2, ref="А-1")):
            with self.assertRaises(ValueError):
                self.report([operation(age=1), other])

    def test_credit_total_cannot_exceed_sale(self):
        for amounts in ((101,), (40, 60, "0.01")):
            with self.assertRaises(ValueError):
                self.report([operation(age=5)] +
                            [operation(age=i, ref="А-5", amount=a) for i, a in enumerate(amounts)])

    def test_conflicting_master_data(self):
        for other in (operation(age=0, name="Другой"), operation(age=1, manager="Елена", op="X")):
            with self.assertRaises(ValueError):
                self.report([operation(age=1), other])

    def test_single_organization_and_rubles(self):
        for index, value in ((0, "Группа"), (1, "CNY")):
            row = operation()
            row[index] = value
            with self.assertRaises(ValueError):
                self.report([operation(age=1), row])

    def test_amount_format_and_range(self):
        for value in ("0", "-10", "NaN", "1e3", "5.123", "4 10", "1000000000.01"):
            with self.subTest(value=value), self.assertRaises(ValueError):
                self.report([operation(amount=value)])
        self.assertEqual(self.customer(regular(amount=1000000000))["risk"], 3000000000)

    def test_date_and_horizon_validation(self):
        for h in (6, 91, 30.5):
            with self.assertRaises(ValueError):
                self.report(regular(), horizon=h)
        with self.assertRaises(ValueError):
            self.report(regular(), cutoff="29.02.2026")
        row = operation()
        row[2] = "31.11.2026"
        with self.assertRaises(ValueError):
            self.report([row])

    def test_header_shape_and_missing_headers(self):
        row = operation()
        for header, values in ((HEADER[1:], row[1:]), (HEADER, row[:-1]), (HEADER, row+[0]),
                               (HEADER+["  сумма "], row+[1])):
            with self.assertRaises(ValueError):
                self.report([values], header=header)

    def test_blank_mandatory_sale_fields(self):
        for i in range(len(HEADER)):
            if i != 5:
                row = operation()
                row[i] = " "
                with self.subTest(field=HEADER[i]), self.assertRaises(ValueError):
                    self.report([row])

    def test_no_in_scope_sales(self):
        for rows in ([], [operation(age=-1)], [operation(ref="нет")]):
            with self.assertRaises(ValueError):
                self.report(rows)

    def test_cp1251_tsv_local_dates_and_amounts(self):
        rows = regular(idle=0, amount="1\u00a0000,95")
        rows[0][2] = "15.12.2026"
        c = self.customer(rows, sep="\t", encoding="cp1251")
        self.assertEqual((c["last"], c["baseline"]), (ago(0), D("3002.85")))

    def test_bom_quoted_extra_and_reordered_columns(self):
        name = 'ООО "А, Б"'
        row = operation("001", name=name)
        c = self.customer([row[::-1]+["ok"]], header=HEADER[::-1]+["Склад"], sep=",", encoding="utf-8-sig")
        self.assertEqual((c["code"], c["name"]), ("001", name))

    def test_cli_summary_hides_identifiers_and_preserves_source(self):
        rows = regular("PRIVATE_CODE", name="PRIVATE_NAME", manager="PRIVATE_MANAGER")
        for row in rows:
            row[0] = "PRIVATE_ORG"
        src = self.source(rows)
        before = src.read_bytes()
        cmd = self.command(src, "--top", "0")
        self.assertEqual(cmd.returncode, 0, cmd.stderr)
        self.assertNotIn("PRIVATE", cmd.stdout + cmd.stderr)
        r = json.loads(cmd.stdout)
        self.assertEqual((r["customers"], r["managers"], D(r["summary"]["risk"])), ([], [], 300))
        self.assertEqual(src.read_bytes(), before)

    def test_cli_priority_order_and_complete_totals(self):
        cmd = self.command(self.source(history()), "--top", "1")
        self.assertEqual(cmd.returncode, 0, cmd.stderr)
        r = json.loads(cmd.stdout)
        self.assertEqual([c["code"] for c in r["customers"]], ["C"])
        self.assertEqual((r["summary"]["total"], D(r["summary"]["forecast"])), (3, D("1857.14")))

    def test_cli_invalid_requests_cannot_produce_workbook(self):
        dst = self.root / "bad.xlsx"
        for rows, top in (([operation(), operation()], 1), (regular(), -1), (regular(), 101)):
            cmd = self.command(self.source(rows), "--top", str(top), "--xlsx", str(dst))
            self.assertNotEqual(cmd.returncode, 0)
            self.assertFalse(dst.exists())

    def test_dominant_history_does_not_change_current_portfolio(self):
        r = analyze(SCRIPTS.parent / "sample.csv", ago(0))
        impact = r["sensitivity"]
        self.assertEqual((impact["code"], impact["observations"], impact["shortfall"]),
                         ("0010", 5, 225000))
        self.assertEqual(impact["share_pct"], D("47.62"))
        self.assertEqual(impact["forecast_without"], D("147873.42"))
        self.assertEqual(r["summary"]["at_risk"], 3)

    def test_sensitivity_respects_minimum_sample_and_privacy(self):
        r = self.report(history())
        self.assertIsNone(r["sensitivity"]["forecast_without"])
        cmd = self.command(self.source(history()), "--top", "0")
        self.assertEqual(cmd.returncode, 0, cmd.stderr)
        self.assertNotIn("code", json.loads(cmd.stdout)["sensitivity"])
        self.assertIsNone(self.report(regular())["sensitivity"])

    def test_demo_report_and_holdout(self):
        r = analyze(SCRIPTS.parent / "sample.csv", ago(0))
        t, v = r["summary"], r["validation"]
        self.assertEqual((t["total"], t["regular"], t["at_risk"]), (12, 9, 3))
        self.assertEqual((t["risk"], t["forecast"]), (354000, D("204605.51")))
        self.assertEqual((v["forecast"], v["actual"], v["error"]), (D("122533.01"), 104000, D("18533.01")))

    @unittest.skipUnless(openpyxl, "Requires Excel extras")
    def test_xlsx_sheet_selection_typed_dates_and_formula_rejection(self):
        path = self.root / "sales.xlsx"
        wb = openpyxl.Workbook()
        self.addCleanup(wb.close)
        sheet = wb.create_sheet("Продажи")
        sheet.append(HEADER)
        for row in regular(amount=100.25):
            row[2] = date.fromisoformat(row[2])
            sheet.append(row)
        wb.save(path)
        for name in (None, "Другой"):
            with self.assertRaises(ValueError):
                analyze(path, AS_OF, sheet=name)
        r = analyze(path, AS_OF, sheet="Продажи")
        self.assertEqual(r["summary"]["risk"], D("300.75"))
        sheet["J2"] = "=100+0.25"
        wb.save(path)
        with self.assertRaises(ValueError):
            analyze(path, AS_OF, sheet="Продажи")

    @unittest.skipUnless(openpyxl, "Requires Excel extras")
    def test_xlsx_unknown_and_untrusted_text(self):
        path = self.root / "report.xlsx"
        rows = regular("001", name="=2+2", manager="https://example.org")
        export(path, self.report(rows))
        book = openpyxl.load_workbook(path)
        self.addCleanup(book.close)
        self.assertCountEqual(book.sheetnames, ["Обзор", "Клиенты", "Менеджеры", "История", "Методика"])
        self.assertFalse(any(c.data_type in ("e", "f") or c.hyperlink for s in book for row in s for c in row))
        self.assertEqual([c.value for c in book["Клиенты"][4][:6]],
                         ["001", "=2+2", "https://example.org", "Задержка", 300, "—"])
        self.assertEqual(book["Обзор"]["M5"].value, "—")

    @unittest.skipUnless(openpyxl, "Requires Excel extras")
    def test_xlsx_overwrite_and_extension(self):
        path = self.root / "existing.xlsx"
        path.write_bytes(b"original")
        report = self.report(regular())
        with self.assertRaises((ValueError, FileExistsError)):
            export(path, report)
        self.assertEqual(path.read_bytes(), b"original")
        with self.assertRaises(ValueError):
            export(self.root / "wrong.csv", report)

    @unittest.skipUnless(openpyxl, "Requires Excel extras")
    def test_cli_no_details_still_exports_all_customers(self):
        path = self.root / "full.xlsx"
        cmd = self.command(self.source(history()), "--top", "0", "--xlsx", str(path))
        self.assertEqual(cmd.returncode, 0, cmd.stderr)
        self.assertEqual(json.loads(cmd.stdout)["customers"], [])
        book = openpyxl.load_workbook(path)
        self.addCleanup(book.close)
        self.assertEqual([book["Клиенты"][f"A{i}"].value for i in range(4, 7)], ["C", "A", "B"])
        self.assertEqual([book["Обзор"][f"{col}5"].value for col in "AEM"], [1, 3000, 1857.14])
        self.assertAlmostEqual(book["Обзор"]["I5"].value, 1300 / 2100)
        self.assertAlmostEqual(book["Обзор"]["A19"].value, 0.8)
        self.assertAlmostEqual(book["История"]["H7"].value, 2 / 3)


if __name__ == "__main__":
    unittest.main(verbosity=2)
