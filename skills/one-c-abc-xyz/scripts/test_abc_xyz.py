"""Synthetic checks. Run python -B scripts/test_abc_xyz.py."""
from __future__ import annotations

import csv
import json
import random
import statistics
import subprocess
import sys
import tempfile
import unittest
from datetime import date
from decimal import Decimal as D
from pathlib import Path

SCRIPTS = Path(__file__).resolve().parent
sys.path.insert(0, str(SCRIPTS))
import abc_xyz as ax

try:
    import openpyxl
    import xlsxwriter
except ImportError:
    openpyxl = None

MONTHS = ("2025-10", "2025-11", "2025-12", "2026-01", "2026-02", "2026-03")
START, END = MONTHS[0], MONTHS[-1]
HEADER = ("Месяц;Артикул;Номенклатура;Единица;Количество;Выручка без НДС;Себестоимость;"
          "Дефицит;Сезонный;Остаток по себестоимости;Валюта;Организация").split(";")


def row(month=START, sku="0001", quantity=10, revenue=100, cost=60, *, name="Фильтр",
        unit="шт", stockout="нет", seasonal="нет", stock="", currency="RUB", company="Завод"):
    return [month, sku, name, unit, quantity, revenue, cost, stockout, seasonal, stock, currency, company]


def series(sku="0001", revenue=100, cost=60, quantities=(10,) * 6, **opts):
    return [row(m, sku, q, revenue if q else 0, cost if q else 0, **opts)
            for m, q in zip(MONTHS, quantities)]


def items(report):
    return {v["sku"]: v for v in report["items"]}


class ABCXYZ(unittest.TestCase):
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
        return ax.analyze(self.source(*rows), START, END, **opts)

    def command(self, src, *opts):
        return subprocess.run([sys.executable, "-X", "utf8", "-B", str(SCRIPTS / "abc_xyz.py"),
                               str(src), "--start", START, "--end", END, *opts],
                              capture_output=True, encoding="utf-8", timeout=30)

    def test_published_example_reconciles_both_matrices(self):
        path = SCRIPTS.parent / "sample.csv"
        for metric, count, base, covered, pump in (
                ("revenue", 10, 5994000, 5958000, "AX"),
                ("profit", 9, 835200, 826800, "CX")):
            r = ax.analyze(path, "2026-06", "2026-11", metric=metric)
            t = r["totals"]
            self.assertEqual((t["items"], t["complete"], t["classified"]), (13, 12, count))
            self.assertEqual((t["revenue"], t["profit"], t["stock"]), (6146000, 877600, 1010060))
            self.assertEqual((t["base"], t["covered"]), (base, covered))
            self.assertEqual(sum(c["value"] for c in r["matrix"]), covered)
            self.assertEqual(items(r)["001"]["group"], pump)
            self.assertEqual(items(r)["002"]["group"], "AY")

    def test_unknown_shortage_is_distinct_from_no_shortage(self):
        r = self.report(*series("1", stockout=""), *series("2", stockout="нет"))
        self.assertIsNone(items(r)["1"]["stockout"])
        self.assertIs(items(r)["2"]["stockout"], False)
        self.assertTrue(items(r)["1"]["note"])
        self.assertEqual(items(r)["1"]["xyz"], "X")

    def test_minimum_headers_and_cross_year_range(self):
        path = self.source(*(r[:7] for r in series()), header=HEADER[:7])
        report = ax.analyze(path, START, END)
        self.assertEqual(list(report["months"]), list(MONTHS))
        self.assertEqual(report["rows"][0]["line"], 2)
        one = items(report)["0001"]
        self.assertEqual((one["months"], one["quantity"], one["mean"], one["cv"]), (6, 60, 10, 0))
        self.assertEqual((one["group"], one["share"], one["profit"]), ("AX", 1, 240))
        self.assertIsNone(report["totals"]["stock"])

    def test_range_ignores_outside_sales(self):
        r = self.report(row("2025-09", "X"), *series(), row("2026-04", "Y"))
        self.assertEqual(set(items(r)), {"0001"})
        self.assertEqual((r["totals"]["revenue"], len(r["rows"])), (600, 6))

    def test_cumulative_boundaries_and_population_cv(self):
        data = self.report(*series("1", 80, 40, [9, 11] * 3),
                           *series("2", 15, 10, [3, 5] * 3),
                           *series("3", 5, 2, [1, 7] * 3))
        d = items(data)
        for sku, group, share, cumulative, cv in (
                ("1", "AX", ".8", ".8", ".1"),
                ("2", "BY", ".15", ".95", ".25"),
                ("3", "CZ", ".05", "1", ".75")):
            one = d[sku]
            self.assertEqual((one["group"], one["share"], one["cumulative"], one["cv"]),
                             (group, D(share), D(cumulative), D(cv)))
        self.assertEqual((data["totals"]["base"], data["totals"]["covered"]), (600, 600))

    def test_first_item_can_exceed_both_thresholds(self):
        d = items(self.report(*series("1", 99), *series("2", 1)))
        self.assertEqual((d["1"]["abc"], d["2"]["abc"]), ("A", "C"))

    def test_equal_values_crossing_cutoff_stay_together(self):
        rows = [r for sku, rev in zip("WXYZ", [70, 12, 12, 6]) for r in series(sku, rev, 1)]
        d = items(self.report(*reversed(rows)))
        self.assertEqual([d[k]["abc"] for k in "WXYZ"], ["A", "A", "A", "B"])
        self.assertEqual([d[k]["cumulative"] for k in "XY"], [D(".94")] * 2)

    def test_custom_abc_and_xyz_thresholds(self):
        d = items(self.report(*series("1", 60, 5, [9, 11] * 3), *series("2", 30, 5),
                              *series("3", 10, 5, [3, 5] * 3),
                              a="60", b="100", x="0", y="10"))
        self.assertEqual([d[k]["group"] for k in "123"], ["AY", "BX", "BZ"])

    def test_abc_alternative_metric_changes_group_without_reassigning_xyz(self):
        rows = series("1", 90, 89) + series("2", 10, 1)
        by_revenue, by_profit = [items(self.report(*rows, metric=m)) for m in ("revenue", "profit")]
        self.assertEqual([by_revenue[k]["group"] for k in "12"], ["AX", "BX"])
        self.assertEqual([by_profit[k]["group"] for k in "12"], ["BX", "AX"])
        for k in "12":
            for d in (by_revenue, by_profit):
                self.assertEqual((d[k]["abc_revenue"], d[k]["abc_profit"]),
                                 (by_revenue[k]["abc"], by_profit[k]["abc"]))

    def test_net_returns_preserve_signed_costs(self):
        rows = series()
        rows[1][4:7] = [0, "-20,25", "-15,50"]
        t = self.report(*rows)["totals"]
        self.assertEqual((t["revenue"], t["cost"], t["profit"]), (D("479.75"), D("284.50"), D("195.25")))

    def test_nonpositive_profit_excluded_only_from_positive_base(self):
        r = self.report(*series("1", 100, 120), *series("2", 80, 60),
                        *series("3", 50, 50), metric="profit")
        self.assertEqual((r["totals"]["profit"], r["totals"]["base"]), (0, 120))
        self.assertEqual(items(r)["2"]["share"], 1)
        for k in "13":
            one = items(r)[k]
            self.assertEqual((one["abc_profit"], one["group"]), ("", ""))
            self.assertTrue(one["abc_revenue"])

    def test_negative_profit_portfolio_has_no_denominator(self):
        r = self.report(*series(cost=120), metric="profit")
        self.assertEqual((r["totals"]["profit"], r["totals"]["base"]), (-120, 0))
        self.assertEqual(r["totals"]["classified"], 0)
        self.assertTrue(all(cell["share"] is None for cell in r["matrix"]))

    def test_missing_month_excluded_from_both_axes_but_counted_in_totals(self):
        rows = series("2", 1000, 600)
        del rows[2]
        r = self.report(*rows, *series("1"))
        t, bad = r["totals"], items(r)["2"]
        self.assertEqual((t["items"], t["complete"], t["classified"]), (2, 1, 1))
        self.assertEqual((t["revenue"], t["base"], t["covered"]), (5600, 600, 600))
        self.assertEqual((bad["months"], bad["abc"], bad["xyz"], bad["group"]), (5, "", "", ""))
        self.assertIn("2", {c["sku"] for c in r["checks"]})

    def test_explicit_zero_sales_month_is_an_observation(self):
        v = self.report(*series(quantities=[0, 10] * 3))["items"][0]
        self.assertEqual((v["months"], v["mean"], v["cv"], v["group"]), (6, 5, 1, "AZ"))

    def test_dead_stock_has_no_xyz(self):
        report = self.report(*series(quantities=[0] * 6, stock=73))
        v = report["items"][0]
        self.assertEqual((v["xyz"], v["cv"], v["stock"]), ("", None, 73))
        self.assertTrue(report["checks"])

    def test_stockout_reduces_coverage_without_removing_revenue(self):
        rows = series("2")
        rows[2][7] = "да"
        r = self.report(*series("1"), *rows)
        t, v = r["totals"], items(r)["2"]
        self.assertEqual((v["stockout"], v["abc"], v["xyz"], v["group"]), (True, "A", "", ""))
        self.assertEqual((t["complete"], t["classified"], t["base"], t["covered"]), (2, 1, 1200, 600))
        self.assertEqual(sum(c["share"] for c in r["matrix"]), D(".5"))

    def test_seasonal_item_keeps_xyz_and_warning(self):
        r = self.report(*series(seasonal="да", quantities=[2, 8] * 3))
        v = r["items"][0]
        self.assertTrue(v["seasonal"])
        self.assertEqual(v["group"], "AZ")
        self.assertTrue(v["note"])

    def test_short_history_allows_abc_only_until_minimum(self):
        path = self.source(*series())
        v = ax.analyze(path, START, MONTHS[2])["items"][0]
        self.assertEqual((v["abc"], v["xyz"], v["group"]), ("A", "", ""))
        v = ax.analyze(path, START, MONTHS[2], min_months=3)["items"][0]
        self.assertEqual(v["group"], "AX")

    def test_final_stock_not_sum_of_snapshots(self):
        rows = series("1", stock=100)
        rows[-1][9] = "12,34"
        t = self.report(*reversed(rows), *series("2", stock=0))["totals"]
        self.assertEqual(t["stock"], D("12.34"))

    def test_unknown_final_stock_remains_unknown(self):
        rows = series("2", stock=100)
        rows[-1][9] = ""
        for partial in (rows, rows[:-1]):
            r = self.report(*series("1", stock=50), *partial)
            self.assertIsNone(items(r)["2"]["stock"])
            self.assertIsNone(r["totals"]["stock"])

    def test_quantity_not_price_determines_xyz(self):
        rows = series(unit="кг", quantities=["0,125"] * 6)
        rows[-1][5] = 5000
        one = self.report(*rows)["items"][0]
        self.assertEqual((one["quantity"], one["cv"], one["xyz"]), (D(".75"), 0, "X"))

    def test_duplicate_sku_month_in_different_date_formats(self):
        with self.assertRaises(ValueError):
            self.report(row(), row("01.10.2025"))

    def test_fixed_name_and_unit_by_sku(self):
        for change in ({"unit": "кг"}, {"name": "Вал"}):
            with self.subTest(change=change), self.assertRaises(ValueError):
                self.report(row(), row(END, **change))

    def test_required_cells_and_bad_flags(self):
        for field in range(7):
            bad = row()
            bad[field] = " "
            with self.subTest(field=field), self.assertRaises(ValueError):
                self.report(bad)
        for bad in (row(stockout="возможно"), row(seasonal="лето")):
            with self.assertRaises(ValueError):
                self.report(bad)

    def test_invalid_months(self):
        for m in ("02.10.2025", "2025-11-30", "2025-13", "29.02.2025"):
            with self.subTest(m=m), self.assertRaises(ValueError):
                self.report(row(), row(m, "2"))

    def test_invalid_analysis_range_or_empty_period(self):
        f = self.source(row())
        for start, end in ((END, START), ("2020-01", END), (END, END), ("2025-00", END)):
            with self.subTest(start=start, end=end), self.assertRaises(ValueError):
                ax.analyze(f, start, end)

    def test_invalid_settings(self):
        for setting in ({"a": "0"}, {"a": "95"}, {"b": "101"}, {"b": "70"}, {"a": "NaN"},
                        {"x": "-1"}, {"y": "10"}, {"x": "26"}, {"y": "inf"},
                        {"min_months": 2}, {"min_months": 61}, {"metric": "cost"}):
            with self.subTest(setting=setting), self.assertRaises(ValueError):
                self.report(*series(), **setting)

    def test_invalid_money_and_stock(self):
        for field in ("revenue", "cost", "stock"):
            for amount in ("1,005", "--10", "1 2 3", "1e3", "NaN"):
                with self.subTest(field=field, value=amount), self.assertRaises(ValueError):
                    self.report(row(**{field: amount}))
        with self.assertRaises(ValueError):
            self.report(row(stock=-1))

    def test_invalid_quantities(self):
        for value, unit in (("-1", "шт"), ("0.1", "шт"), ("1,0001", "кг"), ("NaN", "л")):
            with self.subTest(value=value), self.assertRaises(ValueError):
                self.report(row(quantity=value, unit=unit))

    def test_single_company_and_currency(self):
        for change in ({"company": "Иной завод"}, {"currency": "USD"}):
            with self.subTest(change=change), self.assertRaises(ValueError):
                self.report(row(), row(END, **change))

    def test_missing_duplicate_headers_and_ragged_rows(self):
        for head, data in ((HEADER[1:], row()[1:]), (HEADER + ["Артикул"], row() + ["2"]),
                           (HEADER, row()[:-1])):
            with self.subTest(head=head), self.assertRaises(ValueError):
                ax.analyze(self.source(data, header=head), START, END)

    def test_tsv_cp1251_and_nonbreaking_spaces(self):
        f = self.source(row("01.10.2025", revenue="1\u00a0234,56", cost="1 000,01"), sep="\t", encoding="cp1251")
        self.assertEqual(ax.analyze(f, START, START)["totals"]["profit"], D("234.55"))

    def test_quoted_csv_and_text_identifiers(self):
        name = 'Болт "А, Б"'
        f = self.source(row(name=name), row(sku="1"), sep=",", encoding="utf-8-sig")
        d = items(ax.analyze(f, START, START))
        self.assertEqual(set(d), {"1", "0001"})
        self.assertEqual(d["0001"]["name"], name)

    def test_summary_does_not_leak_names_or_modify_input(self):
        src = self.source(*series("SKU_PRIVATE", name="NAME_PRIVATE", company="FIRM_PRIVATE", stockout="да"))
        before = src.read_bytes()
        p = self.command(src, "--top", "0", "--metric", "profit")
        self.assertEqual(p.returncode, 0, p.stderr)
        result = json.loads(p.stdout)
        self.assertNotIn("PRIVATE", p.stdout + p.stderr)
        self.assertFalse(result.get("rows"))
        self.assertEqual(src.read_bytes(), before)

    def test_invalid_input_creates_no_report(self):
        dest = self.root / "invalid.xlsx"
        proc = self.command(self.source(row(), row()), "--xlsx", str(dest))
        self.assertNotEqual(proc.returncode, 0)
        self.assertFalse(dest.exists())

    def test_randomized_reference_results_and_row_order(self):
        # Independent rankings by pairwise comparison, integer kopecks and statistics.pstdev.
        rng = random.Random(171226)
        for trial in range(100):
            rows, values, classes = [], {}, {}
            metric = "profit" if trial % 2 else "revenue"
            for i in range(rng.randint(2, 15)):
                sku = f"{i:04}"
                quantities = [rng.randint(100, 100 + i * 20) for _ in MONTHS]
                price = rng.randint(1, 20)
                margin = rng.randint(-3, price)
                for month, qty in zip(MONTHS, quantities):
                    rows.append(row(month, sku, qty, D(qty * price) / 100, D(qty * (price - margin)) / 100))
                values[sku] = sum(quantities) * (price if metric == "revenue" else margin)
                cv = statistics.pstdev(quantities) / statistics.mean(quantities)
                classes[sku] = "X" if cv <= .1 else "Y" if cv <= .25 else "Z"
            base = sum(v for v in values.values() if v > 0)
            with self.subTest(trial=trial):
                r = self.report(*rows, metric=metric)
                rng.shuffle(rows)
                again = self.report(*rows, metric=metric)
                self.assertEqual(r["totals"], again["totals"])
                self.assertEqual(items(r), items(again))
                self.assertEqual(r["matrix"], again["matrix"])
                self.assertEqual(r["totals"]["base"], D(base) / 100)
                self.assertEqual(r["totals"][metric], D(sum(values.values())) / 100)
                expected = {a + b: [0, 0] for a in "ABC" for b in "XYZ"}
                actual = items(r)
                for sku, cents in values.items():
                    prior = sum(v for v in values.values() if v > cents)
                    letter = "A" if 100 * prior < 80 * base else "B" if 100 * prior < 95 * base else "C"
                    group = letter + classes[sku] if cents > 0 else ""
                    self.assertEqual(actual[sku]["group"], group)
                    self.assertEqual(actual[sku]["xyz"], classes[sku])
                    if group:
                        expected[group][0] += 1
                        expected[group][1] += D(cents) / 100
                self.assertEqual({c["group"]: [c["count"], c["value"]] for c in r["matrix"]}, expected)

    @unittest.skipUnless(openpyxl, "Requires Excel extras")
    def test_sheet_selection_typed_months_and_formula_rejection(self):
        path = self.root / "input.xlsx"
        wb = openpyxl.Workbook()
        self.addCleanup(wb.close)
        ws = wb.create_sheet("Продажи")
        ws.append(HEADER)
        ws.append(row(date(2025, 10, 1), revenue=140.51))
        wb.save(path)
        with self.assertRaises(ValueError):
            ax.analyze(path, START, END)
        r = ax.analyze(path, START, START, sheet="Продажи")
        self.assertEqual(r["rows"][0]["sku"], "0001")
        self.assertEqual(r["totals"]["profit"], D("80.51"))
        ws["F2"] = "=10+12"
        wb.save(path)
        with self.assertRaises(ValueError):
            ax.analyze(path, START, END, sheet="Продажи")

    @unittest.skipUnless(openpyxl, "Requires Excel extras")
    def test_excel_literal_text_and_sheets(self):
        dest = self.root / "Отчёт.xlsx"
        report = self.report(*series("=2+2", name="https://example.org"), row())
        ax.export(dest, report)
        wb = openpyxl.load_workbook(dest)
        self.addCleanup(wb.close)
        self.assertEqual(wb.sheetnames, ["Матрица", "Товары", "По месяцам", "Проверка"])
        self.assertFalse(any(c.data_type == "f" or c.hyperlink for ws in wb for cells in ws for c in cells))
        values = [c.value for cells in wb["По месяцам"] for c in cells]
        for text in ("=2+2", "https://example.org", "0001"):
            self.assertIn(text, values)
        self.assertIn("AX", [c.value for cells in wb["Товары"] for c in cells])

    @unittest.skipUnless(openpyxl, "Requires Excel extras")
    def test_no_positive_base_workbook(self):
        dest = self.root / "empty.xlsx"
        ax.export(dest, self.report(*series(cost=120), metric="profit"))
        wb = openpyxl.load_workbook(dest)
        self.addCleanup(wb.close)
        self.assertFalse(any(c.data_type == "e" for ws in wb for cells in ws for c in cells))

    @unittest.skipUnless(openpyxl, "Requires Excel extras")
    def test_existing_file_and_wrong_extension_protected(self):
        report = self.report(*series())
        target = self.root / "existing.xlsx"
        target.write_bytes(b"keep me")
        with self.assertRaises((FileExistsError, ValueError)):
            ax.export(target, report)
        self.assertEqual(target.read_bytes(), b"keep me")
        with self.assertRaises(ValueError):
            ax.export(self.root / "wrong.csv", report)


if __name__ == "__main__":
    unittest.main(verbosity=2)
