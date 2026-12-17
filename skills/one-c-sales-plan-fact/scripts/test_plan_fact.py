"""Synthetic checks. Run python -B scripts/test_plan_fact.py."""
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
from plan_fact import analyze, export

try:
    import openpyxl
    import xlsxwriter
except ImportError:
    openpyxl = None


HEADER = ("Организация;Валюта;Дата;Операция;Документ;Строка;"
          "Подразделение;Менеджер;Товар;Клиент;Выручка;Себестоимость").split(";")
DIMENSIONS = ("department", "manager", "product", "customer")
AS_OF = "2026-11-30"
PLAN, SALE, RETURN = "План", "Продажа", "Возврат"


def entry(kind, doc, revenue, cost, *, when="2026-11-01", line="1", department="Юг",
          manager="Анна", product="Насос", customer="Маяк", company="Завод", currency="RUB"):
    return [company, currency, when, kind, doc, line, department, manager, product,
            customer, revenue, cost]


def plan(amount=100, cost=60, doc="П-1", **kwargs):
    return entry(PLAN, doc, amount, cost, **kwargs)


def sale(amount=100, cost=60, doc="Р-1", **kwargs):
    return entry(SALE, doc, amount, cost, **kwargs)


def back(amount=20, cost=12, doc="В-1", **kwargs):
    return entry(RETURN, doc, amount, cost, **kwargs)


def reference(events):
    """Independent ledger in integer kopecks. Each event has a month and four labels."""
    plans = {key for key, kind, _, _ in events if kind == PLAN}
    values = {}
    for kind, label in ((PLAN, "plan"), (SALE, "sales"), (RETURN, "returns")):
        stream = [(rev, cost) for _, k, rev, cost in events if k == kind]
        values[label] = len(stream), sum(r for r, _ in stream), sum(c for _, c in stream)
    np, pr, pc = values["plan"]
    ns, sr, sc = values["sales"]
    nr, rr, rc = values["returns"]
    ar, ac = sr - rr, sc - rc
    pp, ap = pr - pc, ar - ac
    ur = up = 0
    for key, kind, rev, cost in events:
        if key not in plans:
            sign = 1 if kind == SALE else -1
            ur += rev * sign
            up += (rev - cost) * sign
    cents = dict(plan_revenue=pr, actual_revenue=ar, revenue_delta=ar-pr,
                 plan_cost=pc, actual_cost=ac, cost_delta=ac-pc,
                 plan_profit=pp, actual_profit=ap, profit_delta=ap-pp,
                 sales_revenue=sr, returns_revenue=rr, returns_profit=rr-rc,
                 unplanned_revenue=ur, unplanned_profit=up)
    counts = dict(plan_count=np, sales_count=ns, return_count=nr)
    ratios = dict(revenue_rate=Fraction(ar, pr) if pr > 0 else None,
                  profit_rate=Fraction(ap, pp) if pp > 0 else None,
                  plan_margin=Fraction(pp, pr) if pr > 0 else None,
                  actual_margin=Fraction(ap, ar) if ar > 0 else None,
                  margin_delta=Fraction(ap, ar) - Fraction(pp, pr) if ar > 0 and pr > 0 else None)
    return cents, counts, ratios


class PlanFact(unittest.TestCase):
    def setUp(self):
        temp = tempfile.TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        self.root = Path(temp.name)

    def source(self, *rows, header=HEADER, sep=";", encoding="utf-8"):
        path = self.root / ("input.tsv" if sep == "\t" else "input.csv")
        with path.open("w", encoding=encoding, newline="") as f:
            writer = csv.writer(f, delimiter=sep)
            writer.writerow(header)
            writer.writerows(rows)
        return path

    def report(self, *rows, cutoff=AS_OF, start=None, **options):
        return analyze(self.source(*rows, **options), cutoff, from_month=start)

    def command(self, src, *options):
        return subprocess.run([sys.executable, "-X", "utf8", "-B", str(SCRIPTS / "plan_fact.py"),
                               str(src), "--as-of", AS_OF, *options], capture_output=True,
                              encoding="utf-8", timeout=30)

    def test_revenue_above_plan_profit_below(self):
        report = self.report(plan(), sale(120, 90))
        t = report["totals"]
        self.assertEqual((report["company"], report["currency"]), ("Завод", "RUB"))
        self.assertEqual((t["revenue_delta"], t["cost_delta"], t["profit_delta"]), (20, 30, -10))
        self.assertEqual((t["revenue_rate"], t["profit_rate"]), (D("1.2"), D(".75")))
        self.assertEqual((t["plan_margin"], t["actual_margin"], t["margin_delta"]),
                         (D(".4"), D(".25"), D("-.15")))

    def test_returns_reverse_revenue_and_cost_once(self):
        r = self.report(plan(), sale(), back(30, 15))
        t = r["totals"]
        self.assertEqual((t["sales_revenue"], t["returns_revenue"], t["returns_profit"]), (100, 30, 15))
        self.assertEqual((t["actual_revenue"], t["actual_cost"], t["actual_profit"]), (70, 45, 25))
        v = next(row for row in r["rows"] if row["kind"] == RETURN)
        self.assertEqual((v["row"], v["revenue"], v["cost"], v["profit"]), (4, -30, -15, -15))

    def test_return_of_loss_making_line_increases_profit(self):
        t = self.report(plan(), sale(), back(20, 35))["totals"]
        self.assertEqual((t["returns_profit"], t["actual_profit"], t["profit_delta"]), (-15, 55, 15))

    def test_return_from_prior_month_can_make_actual_negative(self):
        t = self.report(plan(), back())["totals"]
        self.assertEqual((t["actual_revenue"], t["actual_profit"], t["profit_rate"]), (-20, -8, D("-.2")))
        self.assertIsNone(t["actual_margin"])
        self.assertIsNone(t["margin_delta"])

    def test_net_zero_revenue_has_no_margin(self):
        t = self.report(plan(), sale(), back(100, 60))["totals"]
        self.assertEqual((t["revenue_rate"], t["profit_rate"]), (0, 0))
        self.assertIsNone(t["actual_margin"])
        self.assertIsNone(t["margin_delta"])

    def test_zero_or_negative_planned_profit_has_no_attainment_ratio(self):
        for cost in (100, 120):
            with self.subTest(cost=cost):
                t = self.report(plan(cost=cost), sale())["totals"]
                self.assertIsNone(t["profit_rate"])
                self.assertEqual(t["plan_margin"], D(100 - cost) / 100)
                self.assertEqual(t["profit_delta"], cost - 60)

    def test_explicit_zero_plan_is_not_a_missing_plan(self):
        r = self.report(plan(0, 0), sale(), sale(15, 10, "Р-2", product="Вал"))
        t = r["totals"]
        for key in ("revenue_rate", "profit_rate", "plan_margin", "margin_delta"):
            self.assertIsNone(t[key], key)
        self.assertEqual((t["unplanned_revenue"], t["unplanned_profit"]), (15, 5))
        self.assertEqual({p["product"]: p["plan_count"] for p in r["items"]}, {"Насос": 1, "Вал": 0})

    def test_no_actuals_retains_plan(self):
        t = self.report(plan())["totals"]
        self.assertEqual((t["plan_count"], t["sales_count"], t["return_count"]), (1, 0, 0))
        self.assertEqual((t["revenue_delta"], t["profit_delta"], t["profit_rate"]), (-100, -40, 0))

    def test_kopecks_sum_without_binary_float_drift(self):
        t = self.report(plan("0.30", "0.21"), sale("0.10", "0.07"),
                        sale("0.20", "0.14", "Р-2"))["totals"]
        self.assertEqual((t["actual_revenue"], t["actual_profit"]), (D(".30"), D(".09")))
        self.assertEqual((t["revenue_delta"], t["profit_delta"], t["margin_delta"]), (0, 0, 0))

    def test_ratio_of_sums_instead_of_average_ratios(self):
        r = self.report(plan(900, 810), plan(100, 10, "П-2", manager="Борис"),
                        sale(600, 480), sale(200, 80, "Р-2", manager="Борис"))
        t = r["totals"]
        self.assertEqual((t["revenue_rate"], t["plan_margin"], t["actual_margin"]),
                         (D(".8"), D(".18"), D(".3")))
        by_name = {g["name"]: g["profit_delta"] for g in r["groups"] if g["dimension"] == "manager"}
        self.assertEqual(by_name, {"Анна": 30, "Борис": 30})

    def test_customer_switch_is_unplanned_even_on_target_in_total(self):
        r = self.report(plan(), sale(customer="Другой"))
        t = r["totals"]
        self.assertEqual((t["profit_delta"], t["unplanned_profit"]), (0, 40))
        self.assertEqual(sorted(x["profit_delta"] for x in r["items"]), [-40, 40])
        self.assertEqual(len({x["status"] for x in r["items"]}), 2)

    def test_unplanned_amount_net_of_returns(self):
        t = self.report(plan(), sale(product="Вал"), back(product="Вал"))["totals"]
        self.assertEqual((t["unplanned_revenue"], t["unplanned_profit"]), (80, 32))
        self.assertEqual((t["actual_revenue"], t["actual_profit"]), (80, 32))

    def test_same_plan_at_coarse_grain_counted_once(self):
        r = self.report(plan(manager="", product="", customer=""), sale(60, 40),
                        sale(40, 20, "Р-2", manager="Борис", product="Вал", customer="Ирис"))
        self.assertEqual(r["dimensions"], ["department"])
        self.assertEqual(len(r["items"]), 1)
        self.assertEqual(len(r["groups"]), 1)
        self.assertEqual((r["totals"]["plan_revenue"], r["totals"]["unplanned_profit"]), (100, 0))
        self.assertEqual(r["items"][0]["profit_delta"], 0)
        self.assertIn("Борис", {row["manager"] for row in r["rows"]})

    def test_missing_optional_columns_organization_level_plan(self):
        def minimal(row):
            return row[:6] + row[-2:]
        r = self.report(minimal(plan()), minimal(sale()), header=minimal(HEADER))
        self.assertFalse(r["dimensions"])
        self.assertFalse(r["groups"])
        self.assertEqual(r["totals"]["profit_rate"], 1)

    def test_more_than_one_line_same_document(self):
        r = self.report(plan(), sale(60, 35), sale(40, 25, line="2"))
        self.assertEqual(r["totals"]["sales_count"], 2)
        self.assertEqual(r["totals"]["actual_profit"], 40)
        self.assertEqual({e["line"] for e in r["rows"] if e["kind"] == SALE}, {"1", "2"})

    def test_unique_key_includes_kind(self):
        r = self.report(plan(doc="001"), sale(doc="001"), back(doc="001"))
        self.assertEqual(len(r["rows"]), 3)
        self.assertEqual(r["totals"]["actual_profit"], 32)

    def test_partial_month_full_target_inclusive_cutoff(self):
        r = self.report(plan(when=AS_OF), sale(when="2026-11-15"), back(when="2026-11-16"),
                        sale(doc="Р-2", when="2026-11-17"), cutoff="2026-11-15")
        self.assertTrue(r["partial"])
        self.assertEqual((r["start"], r["as_of"], r["skipped"]), ("2026-11", "2026-11-15", 2))
        self.assertEqual((r["totals"]["plan_revenue"], r["totals"]["actual_profit"]), (100, 40))
        self.assertEqual({row["kind"] for row in r["rows"]}, {PLAN, SALE})

    def test_default_month_excludes_older_actuals_and_future_targets(self):
        r = self.report(plan(), sale(when=AS_OF), back(when="2026-10-31"),
                        plan(doc="П-2", when="2026-12-01"))
        self.assertFalse(r["partial"])
        self.assertEqual(r["skipped"], 2)
        self.assertEqual((r["totals"]["actual_profit"], r["totals"]["plan_count"]), (40, 1))

    def test_leap_month_end(self):
        src = self.source(plan(when="2024-02-29"))
        self.assertTrue(analyze(src, "2024-02-28")["partial"])
        self.assertFalse(analyze(src, "2024-02-29")["partial"])

    def test_month_specific_match_over_year_boundary(self):
        r = self.report(plan(when="2025-12-01"), plan(doc="П-2", when="2026-01-31", product="Вал"),
                        sale(when="2025-12-30"), sale(doc="Р-2", when="2026-01-03"),
                        cutoff="2026-01-31", start="2025-12")
        self.assertEqual([x["month"] for x in r["periods"]], ["2025-12", "2026-01"])
        self.assertEqual(len(r["items"]), 3)
        self.assertEqual(r["totals"]["unplanned_profit"], 40)
        self.assertEqual(r["totals"]["profit_delta"], 0)

    def test_missing_intermediate_plan_with_no_events(self):
        with self.assertRaises(ValueError):
            self.report(plan(), plan(doc="П-2", when="2026-09-01"), start="2026-09")

    def test_missing_plan_for_last_month(self):
        with self.assertRaises(ValueError):
            self.report(plan(when="2026-10-01"), sale(), start="2026-10")

    def test_invalid_period(self):
        src = self.source(plan())
        for as_of, start in (("2026-11-31", None), (AS_OF, "2026-13"), (AS_OF, "2026-12"),
                             (AS_OF, "2026-10-30"), (AS_OF, "01.11.26")):
            with self.subTest(as_of=as_of, start=start), self.assertRaises(ValueError):
                analyze(src, as_of, from_month=start)

    def test_duplicate_target_even_if_document_numbers_differ(self):
        with self.assertRaises(ValueError):
            self.report(plan(), plan(doc="П-2", when=AS_OF))

    def test_duplicate_line_even_when_values_differ(self):
        with self.assertRaises(ValueError):
            self.report(plan(), sale(), sale(110, 71, product="Вал", when=AS_OF))

    def test_inconsistent_planning_dimensions(self):
        for dim in DIMENSIONS:
            with self.subTest(dim=dim), self.assertRaises(ValueError):
                self.report(plan(), plan(doc="П-2", **{dim: ""}))

    def test_missing_planned_dimension_in_actuals(self):
        for dim in DIMENSIONS:
            with self.subTest(dim=dim), self.assertRaises(ValueError):
                self.report(plan(), sale(**{dim: ""}))

    def test_mixed_organizations_or_currency(self):
        for event in (sale(company="Торговый дом"), sale(currency="EUR"), back(currency="USD")):
            with self.subTest(event=event), self.assertRaises(ValueError):
                self.report(plan(), event)

    def test_required_fields(self):
        for i in [0, 1, 2, 3, 4, 5, 10, 11]:
            record = sale()
            record[i] = ""
            with self.subTest(field=HEADER[i]), self.assertRaises(ValueError):
                self.report(plan(), record)

    def test_header_shape_or_missing_required_column(self):
        for header, event in ((HEADER[1:], plan()[1:]), (HEADER[:-1], plan()[:-1]),
                              (HEADER + ["Операция"], plan() + [PLAN]), (HEADER, plan()[:-1])):
            with self.subTest(header=header), self.assertRaises(ValueError):
                self.report(event, header=header)

    def test_bad_amounts(self):
        for value in ("-1", "+1", "NaN", "Infinity", "1.001", "1e3", "2 00", "4,12.2"):
            for field in ("amount", "cost"):
                with self.subTest(value=value, field=field), self.assertRaises(ValueError):
                    self.report(plan(), back(**{field: value}))

    def test_bad_dates_or_unknown_operation(self):
        for event in (entry("Оплата", "Д", 10, 0), sale(when="31.11.2026")):
            with self.subTest(event=event), self.assertRaises(ValueError):
                self.report(plan(), event)

    def test_empty_or_no_plan(self):
        for rows in ([], [sale()]):
            with self.subTest(rows=rows), self.assertRaises(ValueError):
                self.report(*rows)

    def test_tsv_cp1251_local_date_and_grouped_money(self):
        t = self.report(plan("1\u00a0000,50", 700, when="1.11.2026"),
                        sale("1 000,50", "700,00", when="30.11.2026"),
                        sep="\t", encoding="cp1251")["totals"]
        self.assertEqual((t["actual_profit"], t["plan_profit"]), (D("300.50"),) * 2)

    def test_csv_quotes_numeric_labels_bom_and_reordered_header(self):
        customer = 'ООО "Север, Юг"'
        rows = [plan(customer=customer, product="001"), sale(customer=customer, product="1")]
        r = self.report(*(x[::-1] for x in rows), header=HEADER[::-1], encoding="utf-8-sig", sep=",")
        self.assertEqual({x["product"] for x in r["items"]}, {"001", "1"})
        self.assertEqual(r["totals"]["unplanned_profit"], 40)

    def test_cli_top_zero_omits_names_and_preserves_source(self):
        private = dict(company="PRIVATE_COMPANY", customer="PRIVATE_CLIENT", manager="PRIVATE_MANAGER")
        path = self.source(plan(doc="PRIVATE_PLAN", **private), sale(doc="PRIVATE_SALE", **private))
        before = path.read_bytes()
        cmd = self.command(path, "--top", "0")
        self.assertEqual(cmd.returncode, 0, cmd.stderr)
        self.assertNotIn("PRIVATE", cmd.stdout + cmd.stderr)
        self.assertEqual(D(json.loads(cmd.stdout)["totals"]["profit_delta"]), 0)
        self.assertEqual(path.read_bytes(), before)

    def test_cli_no_output_on_failure(self):
        path = self.root / "bad.xlsx"
        cmd = self.command(self.source(plan(), sale(), sale()), "--xlsx", str(path))
        self.assertNotEqual(cmd.returncode, 0)
        self.assertFalse(path.exists())

    def test_effects_round_half_kopeck_away_from_zero(self):
        for amount, expected in (("100.01", "0.01"), ("99.99", "-0.01")):
            t = self.report(plan(100, 50), sale(amount, 40))["totals"]
            self.assertEqual(t["revenue_effect"], D(expected))
            self.assertEqual(t["margin_effect"], 10)

    def test_effects_need_positive_revenue_on_both_sides(self):
        for rows in ((plan(0, 0), sale()), (plan(), back()), (plan(), sale(), back(100, 60))):
            t = self.report(*rows)["totals"]
            self.assertIsNone(t["revenue_effect"])
            self.assertIsNone(t["margin_effect"])

    def test_effects_calculated_at_portfolio_margin(self):
        r = self.report(plan(100, 50), plan(100, 90, doc="П-2", product="Кран"),
                        sale(150, 75), sale(50, 45, doc="Р-2", product="Кран"))
        self.assertEqual(r["totals"]["revenue_effect"], 0)
        self.assertEqual(r["totals"]["margin_effect"], 20)
        self.assertEqual(sum(i["margin_effect"] for i in r["items"]), 0)
        self.assertEqual(sum(i["profit_delta"] for i in r["items"]), 20)

    def test_example_reconciliation(self):
        r = analyze(SCRIPTS.parent / "sample.csv", AS_OF)
        t = r["totals"]
        self.assertEqual((t["profit_delta"], t["revenue_effect"], t["margin_effect"]),
                         (-60000, 30000, -90000))
        self.assertEqual((t["returns_profit"], t["unplanned_profit"]), (7000, 8000))
        self.assertEqual([i["profit_delta"] for i in r["items"]], [-60000, -20000, 0, 8000, 12000])

    def compare_ledger(self, actual, events):
        cents, counts, ratios = reference(events)
        if ratios["margin_delta"] is None:
            self.assertIsNone(actual["revenue_effect"])
            self.assertIsNone(actual["margin_effect"])
        else:
            exact = cents["revenue_delta"] * ratios["plan_margin"]
            rounded = int(abs(exact) + Fraction(1, 2)) * (-1 if exact < 0 else 1)
            self.assertEqual(actual["revenue_effect"] * 100, rounded)
            self.assertEqual(actual["margin_effect"] * 100, cents["profit_delta"] - rounded)
        for key, value in cents.items():
            self.assertEqual(actual[key] * 100, value, key)
        for key, value in counts.items():
            self.assertEqual(actual[key], value, key)
        for key, value in ratios.items():
            if value is None:
                self.assertIsNone(actual[key], key)
            else:
                self.assertLess(abs(Fraction(actual[key]) - value), Fraction(1, 10**16), key)

    def test_randomized_independent_ledger_100_datasets(self):
        rng = random.Random(20261217)
        months = ("2026-10", "2026-11")
        for trial in range(100):
            rows, ledger = [], []
            for month in months:
                for i in range(6):
                    labels = ("Юг" if i % 2 else "Север", f"М-{i % 3}", f"Т-{i % 4}", f"К-{i // 2}")
                    ops = [PLAN] if i == 0 or rng.random() < .6 else []
                    ops += [SALE] * rng.randint(0, 3)
                    ops += [RETURN] * rng.randint(0, 1)
                    for kind in ops:
                        d = rng.randint(1, 28)
                        rev, cost = rng.randint(0, 300000), rng.randint(0, 200000)
                        rows.append(entry(kind, f"Д-{len(rows)}", D(rev) / 100, D(cost) / 100,
                                          when=f"{month}-{d:02d}", **dict(zip(DIMENSIONS, labels))))
                        if kind == PLAN or month == months[0] or d <= 17:
                            ledger.append(((month, *labels), kind, rev, cost))
            rng.shuffle(rows)
            with self.subTest(trial=trial):
                r = self.report(*rows, start=months[0], cutoff="2026-11-17")
                self.assertEqual(r["skipped"], len(rows) - len(ledger))
                self.assertEqual(len(r["rows"]), len(ledger))
                self.compare_ledger(r["totals"], ledger)
                for index, dimension in enumerate(("month", *DIMENSIONS)):
                    if index == 0:
                        groups = [(g["month"], g) for g in r["periods"]]
                    else:
                        groups = [(g["name"], g) for g in r["groups"] if g["dimension"] == dimension]
                    self.assertCountEqual([name for name, _ in groups], {k[index] for k, *_ in ledger})
                    for name, metrics in groups:
                        self.compare_ledger(metrics, [v for v in ledger if v[0][index] == name])
                keys = []
                for p in r["items"]:
                    key = tuple(p[col] for col in ("month", *DIMENSIONS))
                    keys.append(key)
                    self.compare_ledger(p, [v for v in ledger if v[0] == key])
                self.assertCountEqual(keys, {e[0] for e in ledger})
                self.assertEqual(sum(p["profit_delta"] for p in r["items"]), r["totals"]["profit_delta"])

    @unittest.skipUnless(openpyxl, "Requires Excel extras")
    def test_xlsx_selected_sheet_typed_dates_and_literal_numbers(self):
        path = self.root / "input.xlsx"
        wb = openpyxl.Workbook()
        self.addCleanup(wb.close)
        ws = wb.create_sheet("Продажи")
        ws.append(HEADER)
        ws.append(plan(when=date(2026, 11, 1)))
        ws.append(sale(100.75, 60.25, when=date(2026, 11, 30)))
        wb.save(path)
        with self.assertRaises(ValueError):
            analyze(path, AS_OF)
        with self.assertRaises(ValueError):
            analyze(path, AS_OF, sheet="Другой")
        t = analyze(path, AS_OF, sheet="Продажи")["totals"]
        self.assertEqual(t["actual_profit"], D("40.50"))
        ws["K3"] = "=100+1"
        wb.save(path)
        with self.assertRaises(ValueError):
            analyze(path, AS_OF, sheet="Продажи")

    @unittest.skipUnless(openpyxl, "Requires Excel extras")
    def test_xlsx_six_sheets_literal_text_and_totals(self):
        path = self.root / "out.xlsx"
        args = dict(customer="=2+2", product="001", manager="https://example.org")
        r = self.report(plan(**args), sale(120, 90, **args))
        export(path, r)
        book = openpyxl.load_workbook(path)
        self.addCleanup(book.close)
        self.assertEqual(book.sheetnames, ["Обзор", "Периоды", "Разрезы", "Детали", "Операции", "Проверка"])
        dashboard = book["Обзор"]
        self.assertTrue(dashboard._charts)
        for i, expected in ((5, [100, 120, 20, 1.2]), (8, [40, 30, -10, .75])):
            self.assertEqual([dashboard[f"{c}{i}"].value for c in "AEIM"], expected)
        cells = [c for ws in book for line in ws for c in line]
        self.assertFalse(any(c.data_type in ("f", "e") or c.hyperlink for c in cells))
        for text in args.values():
            self.assertIn(text, [c.value for c in cells])

    @unittest.skipUnless(openpyxl, "Requires Excel extras")
    def test_xlsx_zero_base_and_no_grouping(self):
        path = self.root / "zero.xlsx"
        export(path, self.report(plan(0, 0, **dict.fromkeys(DIMENSIONS, ""))))
        wb = openpyxl.load_workbook(path)
        self.addCleanup(wb.close)
        self.assertFalse(any(c.data_type == "e" for ws in wb for line in ws for c in line))
        self.assertTrue(wb["Обзор"]._charts)

    @unittest.skipUnless(openpyxl, "Requires Excel extras")
    def test_xlsx_refuses_overwrite_or_wrong_extension(self):
        r = self.report(plan())
        path = self.root / "original.xlsx"
        path.write_bytes(b"original")
        with self.assertRaises((ValueError, FileExistsError)):
            export(path, r)
        self.assertEqual(path.read_bytes(), b"original")
        with self.assertRaises(ValueError):
            export(self.root / "wrong.csv", r)

    @unittest.skipUnless(openpyxl, "Requires Excel extras")
    def test_cli_no_console_details_full_workbook(self):
        path = self.root / "out.xlsx"
        cmd = self.command(self.source(plan(), sale(), back()), "--top", "0", "--xlsx", str(path))
        self.assertEqual(cmd.returncode, 0, cmd.stderr)
        self.assertEqual(D(json.loads(cmd.stdout)["totals"]["actual_profit"]), 32)
        book = openpyxl.load_workbook(path)
        self.addCleanup(book.close)
        self.assertEqual(book["Операции"].max_row, 6)
        self.assertEqual(book["Детали"].max_row, 4)


if __name__ == "__main__":
    unittest.main(verbosity=2)
