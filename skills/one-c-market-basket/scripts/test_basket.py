"""Synthetic basket, holdout and Excel tests. Run python -B scripts/test_basket.py."""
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
from itertools import permutations
from pathlib import Path

SCRIPTS = Path(__file__).resolve().parent
sys.path.insert(0, str(SCRIPTS))
from basket import analyze, export

try:
    import openpyxl
    import xlsxwriter
except ImportError:
    openpyxl = None


HEADER = ("Организация;Валюта;Дата;Операция;Код операции;Код продажи;Заказ;"
          "Код клиента;Клиент;Менеджер;Артикул;Товар;Сумма").split(";")
TODAY = date(2026, 12, 15)


def ago(n):
    return (TODAY - timedelta(days=n)).isoformat()


def order(key, items="A", code=None, age=0, manager="Вера", amount=100):
    customer = code or key
    return [["Фабрика", "RUB", ago(age), "Продажа", f"{key}-{i}", "", key, customer,
             f"Клиент {customer}", manager, sku, f"Товар {sku}", amount]
            for i, sku in enumerate(items)]


def credit(sale, age=0, amount=None, key="R"):
    return [*sale[:2], ago(age), "Возврат", key, sale[4], *sale[6:12],
            sale[12] if amount is None else amount]


def sample(items="AB", age=30):
    # Three joint orders, one eligible buyer and four orders of a popular standalone item.
    return ([row for i in range(3) for row in order(f"Z{i}", items, age=60)] +
            order("X", "A", "001", age) +
            [order(f"S{i}", "C", "002", 60)[0] for i in range(4)])


def combinations(*patterns):
    return [row for i, items in enumerate(patterns) for row in order(str(i), items)]


def round_half_up(x):
    return (2 * x.numerator + x.denominator) // (2 * x.denominator)


def oracle(ledger, cut, lookback, limit):
    """Independent enumeration of the SKU universe on a ledger in kopecks, using rational scores."""
    baskets, owners, dates, seen = {}, {}, {}, {}
    for key, code, age, sku, value, refunded, when in ledger:
        if age < cut:
            continue
        seen.setdefault(code, set()).add(sku)
        net = value - (refunded if when >= cut else 0)
        if net:
            owners[key], dates[key] = code, age
            basket = baskets.setdefault(key, {})
            basket[sku] = basket.get(sku, 0) + net
    n = len(baskets)
    catalog = {sku for b in baskets.values() for sku in b}
    contained = {sku: {k for k, b in baskets.items() if sku in b} for sku in catalog}
    popular = sorted(catalog, key=lambda sku: (-len(contained[sku]), sku))
    rules, pairs = [], set()
    for a, b in permutations(catalog, 2):
        joint = contained[a] & contained[b]
        if not joint:
            continue
        pairs.add(frozenset((a, b)))
        count = len(joint)
        buyers = len({owners[k] for k in joint})
        confidence = F(count, len(contained[a]))
        base = F(len(contained[b]), n)
        lift = confidence / base
        if count < 2 or buyers < 2 or confidence < F(1, 4) or lift < F(6, 5):
            continue
        values = sorted(baskets[k][b] for k in joint)
        cents = (values[count//2] + values[(count-1)//2] + 1) // 2
        rules.append((base-confidence, -count, a, b, buyers, lift, cents))
    rules.sort()
    offers, active = [], 0
    for code in sorted(seen):
        own = [k for k in baskets if owners[k] == code and dates[k] < cut + lookback]
        if not own:
            continue
        active += 1
        newest = min(dates[k] for k in own)
        anchors = {s for k in own if dates[k] == newest for s in baskets[k]}
        ranked = {}
        for _, _, a, b, _, _, _ in rules:
            if a in anchors and b not in seen[code]:
                ranked.setdefault(b, a)
        benchmark = [s for s in popular if s not in seen[code]]
        for i, b in enumerate(list(ranked)[:limit]):
            offers.append((code, i+1, ranked[b], b, benchmark[i]))
    return baskets, owners, dates, rules, offers, active, len(pairs)


class Basket(unittest.TestCase):
    def setUp(self):
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.root = Path(tmp.name)

    def source(self, rows, header=HEADER, sep=";", encoding="utf-8"):
        path = self.root / ("input.tsv" if sep == "\t" else "input.csv")
        with path.open("w", newline="", encoding=encoding) as f:
            writer = csv.writer(f, delimiter=sep)
            writer.writerow(header)
            writer.writerows(rows)
        return path

    def report(self, rows, **options):
        return analyze(self.source(rows), TODAY, **options)

    def command(self, src, *options):
        return subprocess.run([sys.executable, "-X", "utf8", "-B", str(SCRIPTS / "basket.py"),
                               str(src), "--as-of", ago(0), *options],
                              capture_output=True, encoding="utf-8", timeout=30)

    def test_counts_include_standalone_baskets(self):
        r = self.report(sample())
        self.assertEqual((r["org"], r["as_of"], r["start"], r["rows"], r["skipped"]),
                         ("Фабрика", ago(0), ago(60), 11, 0))
        keys = ("baskets", "singles", "empty", "customers", "active", "products", "pairs", "rules",
                "clients", "offers", "net", "typical_total")
        self.assertEqual([r["summary"][k] for k in keys], [8, 5, 0, 5, 5, 3, 1, 2, 1, 1, 1100, 100])

    def test_directional_denominators_and_gain_are_not_symmetric(self):
        ba, ab = self.report(sample())["rules"]
        self.assertEqual((ba["source"], ba["target"], ba["orders"], ba["buyers"]), ("B", "A", 3, 3))
        self.assertEqual((ab["source"], ab["target"], ab["source_count"], ab["target_count"]),
                         ("A", "B", 4, 3))
        self.assertEqual((ba["confidence_pct"], ba["base_pct"], ba["gain_pp"]), (100, 50, 50))
        self.assertEqual((ab["confidence_pct"], ab["base_pct"], ab["gain_pp"]),
                         (75, D("37.5"), D("37.5")))
        for rule in ba, ab:
            self.assertEqual((rule["lift"], rule["support_pct"]), (2, D("37.5")))

    def test_identical_lines_count_once_and_values_add(self):
        rows = sample("ABB")
        for i, row in enumerate(rows[:9]):
            row[-1] = [30, 90, 30, 70, 60, 10, 50, 40, 40][i]
        r = self.report(rows)
        ba, ab = r["rules"]
        self.assertEqual((ab["orders"], ab["target_count"], ab["typical"], ba["typical"]), (3, 3, 80, 50))
        self.assertEqual(r["summary"]["typical_total"], 80)

    def test_partial_refunds_and_half_kopecks_in_median(self):
        rows = sample() + order("Y", "AB", age=80)
        for i, amount in zip((1, 3, 5, 12), ("1.03", "1.01", "1.00", "1.02")):
            rows[i][-1] = amount
        rows = [credit(rows[1], amount="0.02", key="1R"), credit(rows[1], amount="0.01")] + rows
        offer = self.report(rows)["offers"][0]
        self.assertEqual((offer["orders"], offer["typical"]), (4, D("1.01")))

    def test_same_day_different_orders_do_not_make_a_pair(self):
        t = self.report(order("1", "A", "K") + order("2", "B", "K"))["summary"]
        self.assertEqual((t["baskets"], t["pairs"], t["customers"]), (2, 0, 1))

    def test_same_sku_in_two_orders_by_one_customer_counts_one_buyer(self):
        rows = order("1", "AB", "K") + order("2", "AB", "K") + order("3", "AB", "K") + order("4", "D")
        self.assertFalse(self.report(rows)["rules"])
        rules = self.report(rows, min_buyers=1)["rules"]
        self.assertEqual([(x["orders"], x["buyers"]) for x in rules], [(3, 1), (3, 1)])

    def test_namesakes_and_products_with_same_title_stay_separate(self):
        rows = sample()
        for row in rows:
            row[8], row[11] = "Компания", "Деталь"
        r = self.report(rows)
        self.assertEqual((r["summary"]["customers"], r["summary"]["products"]), (5, 3))
        self.assertEqual((r["offers"][0]["code"], r["offers"][0]["target"]), ("001", "B"))

    def test_equal_to_threshold_qualifies(self):
        rules = self.report(sample(), min_orders=3, min_buyers=3, min_confidence=75, min_lift="2.00")["rules"]
        self.assertEqual(len(rules), 2)
        for kw in (dict(min_orders=4), dict(min_buyers=4), dict(min_lift="2.01")):
            self.assertFalse(self.report(sample(), **kw)["rules"])
        rules = self.report(sample(), min_confidence="75.01")["rules"]
        self.assertEqual([x["source"] for x in rules], ["B"])

    def test_min_lift_one_still_rejects_independent_and_negative_pairs(self):
        for patterns in (["AB"]*3 + ["A"]*3 + ["B"]*3 + ["C"]*3,
                         ["AB"]*3 + ["A"]*3 + ["B"]*3):
            r = self.report(combinations(*patterns), min_lift=1, min_confidence=0)
            self.assertEqual((r["summary"]["pairs"], r["rules"]), (1, []))

    def test_rounded_confidence_cannot_cross_threshold(self):
        rows = combinations("AB", "AB", "AB", "AB", "A", "A", "C", "C")
        rules = self.report(rows, min_confidence="66.67")["rules"]
        self.assertEqual([x["source"] for x in rules], ["B"])

    def test_rounded_lift_cannot_cross_threshold(self):
        # 71*95 / (73*77) = 1.199964..., which displays as 1.2000.
        rows = combinations(*(["AB"]*71 + ["A"]*2 + ["B"]*6 + ["C"]*16))
        self.assertFalse(self.report(rows)["rules"])
        self.assertEqual(self.report(rows, min_lift="1.19")["rules"][0]["lift"], D("1.2000"))

    def test_gain_is_rounded_after_subtraction(self):
        rows = combinations(*(["AB"]*4 + ["A"]*2 + ["B"] + ["C"]*4))
        ab = next(x for x in self.report(rows)["rules"] if x["source"] == "A")
        self.assertEqual((ab["confidence_pct"], ab["base_pct"], ab["gain_pp"]),
                         (D("66.67"), D("45.45"), D("21.21")))

    def test_source_and_target_tie_break(self):
        rows = sample("ABD")
        r = self.report(rows, limit=2)
        self.assertEqual([(x["source"], x["target"], x["rank"]) for x in r["offers"]],
                         [("A", "B", 1), ("A", "D", 2)])
        self.assertEqual((r["summary"]["clients"], r["summary"]["offers"]), (1, 2))
        self.assertEqual(self.report(rows)["offers"][0]["target"], "B")

    def test_distinct_targets_across_multiple_sources(self):
        rows = sample("ABD") + order("Y", "D", "001", age=30)
        offers = self.report(rows, limit=5)["offers"]
        self.assertEqual([(x["source"], x["target"]) for x in offers], [("A", "B")])

    def test_latest_day_anchors_and_manager_of_last_order(self):
        rows = sample() + order("Y", "C", "001", age=30, manager="Игорь")
        x = self.report(rows)["offers"][0]
        self.assertEqual((x["source"], x["manager"], x["last"], x["order"]),
                         ("A", "Игорь", ago(30), "X"))
        self.assertFalse(self.report(rows + order("Q", "C", "001", age=29))["offers"])

    def test_lookback_boundary_is_inclusive_of_today(self):
        self.assertEqual(self.report(sample(age=89))["offers"][0]["code"], "001")
        self.assertFalse(self.report(sample(age=90))["offers"])
        self.assertEqual(self.report(sample(age=0), lookback=1)["summary"]["active"], 1)

    def test_prior_purchase_outside_lookback_excludes_target(self):
        rows = sample() + order("B1", "B", "001", age=500)
        self.assertFalse(self.report(rows)["offers"])
        self.assertFalse(self.report(rows + [credit(rows[-1])])["offers"])

    def test_latest_fully_returned_order_restores_previous_anchor(self):
        rows = sample() + order("Q", "C", "001", age=1)
        r = self.report([credit(rows[-1], age=1)] + rows)
        self.assertEqual((r["offers"][0]["order"], r["summary"]["empty"]), ("X", 1))

    def test_refund_removes_only_the_returned_sku(self):
        rows = sample()
        t = self.report(rows + [credit(rows[1])])["summary"]
        self.assertEqual((t["empty"], t["singles"], t["baskets"], t["net"], t["rules"]), (0, 6, 8, 1000, 0))

    def test_fully_returned_file_is_valid(self):
        rows = order("X", "ABB")
        r = self.report([credit(row, key=f"R{i}") for i, row in enumerate(rows)] + rows)
        t = r["summary"]
        self.assertEqual((t["empty"], t["baskets"], t["customers"], t["products"], t["net"]), (1, 0, 0, 0, 0))
        self.assertFalse(r["offers"])

    def test_future_operations_do_not_leak(self):
        rows = sample()
        extra = [credit(rows[1], age=-1)] + order("L", "B", "001", age=-1)
        original, r = self.report(rows), self.report(rows + extra)
        self.assertEqual((r["rows"], r["skipped"]), (11, 2))
        for key in ("summary", "offers", "rules", "checks", "validation"):
            self.assertEqual(original[key], r[key])

    def test_permutation_invariance_with_refund(self):
        rows = sample("ABD")
        rows.append(credit(rows[1], amount=25))
        a = self.report(rows, limit=2)
        random.Random(17).shuffle(rows)
        b = self.report(rows, limit=2)
        for key in ("summary", "offers", "rules", "checks", "validation"):
            self.assertEqual(a[key], b[key])

    def test_holdout_does_not_train_on_later_products_or_credit(self):
        rows = sample()
        r = self.report(rows + [credit(rows[1], age=29)] + order("Y", "B", "001", age=0))
        v = r["validation"]
        self.assertEqual((v["cut"], v["active"], v["clients"], v["offers"]), (ago(30), 5, 1, 1))
        self.assertEqual((v["hits"], v["baseline_hits"], v["hit_pct"], v["diff_pp"]), (1, 0, 100, 100))
        c = r["checks"][0]
        self.assertEqual((c["code"], c["target"], c["baseline"]), ("001", "B", "C"))
        self.assertIs(c["hit"], True)
        self.assertIs(c["baseline_hit"], False)
        self.assertFalse(r["rules"])

    def test_baseline_can_win(self):
        rows = sample() + order("Y", "C", "001", age=29)
        v = self.report(rows)["validation"]
        self.assertEqual((v["hits"], v["baseline_hits"], v["baseline_pct"], v["diff_pp"]), (0, 1, 100, -100))

    def test_popular_benchmark_matches_slots_and_skips_old_product(self):
        rows = sample("ABD") + order("Y", "C", "001", age=240)
        r = self.report(rows, limit=2)
        self.assertEqual([c["baseline"] for c in r["checks"]], ["B", "D"])
        self.assertEqual((r["validation"]["offers"], r["validation"]["clients"]), (2, 1))

    def test_holdout_no_reorder_counts_as_miss(self):
        v = self.report(sample())["validation"]
        self.assertEqual((v["offers"], v["hits"], v["hit_pct"], v["diff_pp"]), (1, 0, 0, 0))

    def test_holdout_excludes_cut_day_from_outcome(self):
        r = self.report(sample(age=29))
        self.assertEqual((r["validation"]["offers"], r["summary"]["offers"]), (0, 1))
        for key in ("hit_pct", "baseline_pct", "diff_pp"):
            self.assertIsNone(r["validation"][key])
        self.assertEqual(self.report(sample(age=29), horizon=29)["validation"]["offers"], 1)

    def test_holdout_requires_positive_remaining_sale(self):
        rows = sample() + order("L", "BB", "001", age=5)
        rows += [credit(rows[-1], key="V"), credit(rows[-2], amount="99.99")]
        self.assertEqual(self.report(rows)["validation"]["hits"], 1)
        rows.append(credit(rows[-4], amount="0.01", key="V2"))
        self.assertEqual(self.report(rows)["validation"]["hits"], 0)

    def test_validation_gain_uses_raw_hit_counts(self):
        rows = sample() + order("P", "A", "X2", 30) + order("Q", "A", "X3", 30)
        rows += order("L", "B", "001") + order("M", "B", "X2") + order("N", "C", "X2")
        v = self.report(rows)["validation"]
        self.assertEqual((v["offers"], v["hits"], v["baseline_hits"]), (3, 2, 1))
        self.assertEqual((v["hit_pct"], v["baseline_pct"], v["diff_pp"]),
                         (D("66.67"), D("33.33"), D("33.33")))

    def test_100_random_stores_against_independent_rational_oracle(self):
        rng = random.Random(1817)
        for trial in range(100):
            ledger, rows = [], []
            horizon = rng.choice((7, 14, 30, 45))
            lookback, limit = rng.choice((14, 90, 180)), rng.randint(1, 4)
            for j in range(rng.randint(18, 60)):
                key, code, age = str(j), str(rng.randrange(16)), rng.randrange(110)
                items = rng.choices("ABCDEGF", k=rng.randint(1, 4))
                for sale in order(key, items, code, age):
                    value = rng.randint(100, 100000)
                    sale[-1] = D(value)/100
                    rows.append(sale)
                    refund = rng.choice([0, 0, 0, 0, value, rng.randint(1, value)])
                    when = rng.randint(0, age)
                    if refund:
                        rows.append(credit(sale, when, D(refund)/100, "R"+sale[4]))
                    ledger.append((key, code, age, sale[10], value, refund, when))
            rng.shuffle(rows)
            with self.subTest(trial=trial):
                r = self.report(rows, min_orders=2, horizon=horizon, lookback=lookback, limit=limit)
                baskets, owners, dates, rules, offers, active, pairs = oracle(ledger, 0, lookback, limit)
                t = r["summary"]
                self.assertEqual((t["baskets"], t["pairs"], t["active"]), (len(baskets), pairs, active))
                self.assertEqual(t["net"]*100, sum(sum(b.values()) for b in baskets.values()))
                self.assertEqual([(x["source"], x["target"]) for x in r["rules"]],
                                 [(z[2], z[3]) for z in rules])
                for x, (neg, count, a, b, buyers, lift, cents) in zip(r["rules"], rules):
                    self.assertEqual((x["orders"], x["buyers"], x["typical"]*100), (-count, buyers, cents))
                    self.assertEqual(x["gain_pp"]*100, round_half_up(-neg*10000))
                    self.assertEqual(x["lift"]*10000, round_half_up(lift*10000))
                self.assertEqual([(x["code"], x["rank"], x["source"], x["target"]) for x in r["offers"]],
                                 [offer[:4] for offer in offers])
                self.assertEqual(t["typical_total"], sum(x["typical"] for x in r["offers"]))
                old = oracle(ledger, horizon, lookback, limit)[4]
                expected = []
                for code, rank, a, b, popular in old:
                    products = {p for k, v in baskets.items() if owners[k] == code and dates[k] < horizon
                                for p in v}
                    expected.append((code, rank, b, popular, b in products, popular in products))
                fields = ("code", "rank", "target", "baseline", "hit", "baseline_hit")
                self.assertEqual(sorted(tuple(x[k] for k in fields) for x in r["checks"]), sorted(expected))
                v = r["validation"]
                self.assertEqual((v["offers"], v["hits"], v["baseline_hits"]),
                                 (len(old), sum(x[-2] for x in expected), sum(x[-1] for x in expected)))

    def test_duplicate_identifier_across_all_operation_types(self):
        row = order("X")[0]
        for extra in (row, credit(row, key=row[4])):
            with self.assertRaises(ValueError):
                self.report([row, extra])

    def test_sale_and_refund_references(self):
        for kind, ref in (("Продажа", "X-0"), ("Возврат", ""), ("Выплата", ""), ("Возврат", "unknown")):
            row = order("Y")[0]
            row[3], row[5] = kind, ref
            with self.assertRaises(ValueError):
                self.report(order("X") + [row])

    def test_reject_wrong_order_sku_client_or_early_return(self):
        sale = order("X", age=4)[0]
        for i, value in ((2, ago(5)), (6, "Y"), (7, "C2"), (10, "B")):
            refund = credit(sale)
            refund[i] = value
            with self.subTest(field=HEADER[i]), self.assertRaises(ValueError):
                self.report([sale, refund])

    def test_credit_to_credit_rejected(self):
        sale = order("X")[0]
        first = credit(sale, amount=50)
        with self.assertRaises(ValueError):
            self.report([sale, first, credit(first, amount=10, key="V")])

    def test_over_refund_cumulative_on_each_line(self):
        rows = order("X", "AA")
        rows += [credit(rows[0], amount=70), credit(rows[0], amount="30.01", key="V")]
        with self.assertRaises(ValueError):
            self.report(rows)

    def test_order_consistency(self):
        for index, value in ((2, ago(1)), (7, "Y"), (9, "Мария")):
            rows = order("X", "AB")
            rows[1][index] = value
            with self.subTest(field=HEADER[index]), self.assertRaises(ValueError):
                self.report(rows)

    def test_master_data_consistency(self):
        for index in (8, 11):
            rows = order("X", code="1") + order("Y", code="1")
            rows[1][index] = "Другой"
            with self.assertRaises(ValueError):
                self.report(rows)

    def test_org_and_currency_must_match(self):
        for i, value in ((0, "Завод"), (1, "CNY")):
            rows = sample()
            rows[-1][i] = value
            with self.assertRaises(ValueError):
                self.report(rows)

    def test_mandatory_fields(self):
        for i, field in enumerate(HEADER):
            if i != 5:
                row = order("X")[0]
                row[i] = " "
                with self.subTest(column=field), self.assertRaises(ValueError):
                    self.report([row])

    def test_amount_syntax_and_range(self):
        for x in (0, -1, "NaN", "Infinity", "1e3", "2.012", "1000000000.01", "1 02"):
            with self.subTest(value=x), self.assertRaises(ValueError):
                self.report(order("X", amount=x))
        t = self.report(order("X", "AB", amount=10**9))["summary"]
        self.assertEqual(t["net"], 2*10**9)

    def test_demo_explains_returned_and_absent_products(self):
        result = analyze(Path(__file__).resolve().parents[1] / "sample.csv", "2026-12-15")
        rows = {row["code"]: row for row in result["checks"]}
        self.assertEqual(rows["0018"]["outcome"], "Полный возврат")
        self.assertEqual(rows["0015"]["outcome"], "Нет покупки")
        self.assertEqual(rows["0014"]["baseline_outcome"], "Куплен")

    def test_sku_limit_checks_distinct_skus_not_lines(self):
        skus = [str(i) for i in range(100)]
        r = self.report(order("X", skus + skus))
        self.assertEqual((r["summary"]["pairs"], r["summary"]["products"]), (4950, 100))
        with self.assertRaises(ValueError):
            self.report(order("X", skus + ["NEW"]))

    def test_pair_budget_includes_repeated_pairs_across_orders(self):
        skus = [str(i) for i in range(100)]
        # 51 * 4950 occurrences, despite only 4950 distinct pairs.
        with self.assertRaises(ValueError):
            self.report([row for i in range(51) for row in order(str(i), skus)])

    def test_bundled_example(self):
        r = analyze(SCRIPTS.parent / "sample.csv", TODAY)
        t, v = r["summary"], r["validation"]
        self.assertEqual((r["rows"], t["baskets"], t["empty"], t["net"]), (82, 53, 1, 685450))
        self.assertEqual((t["rules"], t["clients"], t["offers"], t["typical_total"]), (6, 6, 6, 9700))
        self.assertEqual((v["offers"], v["hits"], v["baseline_hits"], v["diff_pp"]), (9, 5, 1, D("44.44")))
        first = r["offers"][0]
        self.assertEqual((first["code"], first["target"], first["typical"]), ("0015", "B01", 1800))

    def test_invalid_dates_and_empty_file(self):
        bad = order("X")
        bad[0][2] = "31.11.2026"
        for rows in (bad, [], order("X", age=-1)):
            with self.assertRaises(ValueError):
                self.report(rows)
        with self.assertRaises(ValueError):
            analyze(self.source(sample()), "2026-02-29")

    def test_reject_invalid_tuning_options(self):
        invalid = {"horizon": (6, 91, 9.5), "limit": (0, 6), "lookback": (0, 366),
                   "min_orders": (0, 50001), "min_buyers": (0, 50001),
                   "min_lift": ("0.99", "1000.01", "NaN", "1.201"),
                   "min_confidence": (-1, "100.01", "NaN", "98.456")}
        for field, values in invalid.items():
            for value in values:
                with self.subTest(field=field, value=value), self.assertRaises(ValueError):
                    self.report(sample(), **{field: value})

    def test_reject_missing_duplicate_headers_and_misaligned_data(self):
        row = order("A")[0]
        for header, values in ((HEADER[1:], row[1:]), (HEADER, row[:-1]), (HEADER, row+[1]),
                               (HEADER+[" сумма "], row+[2])):
            with self.assertRaises(ValueError):
                analyze(self.source([values], header), TODAY)

    def test_cp1251_tsv_local_dates_and_currency(self):
        rows = order("X", "AB", amount="1\u00a0000,55")
        rows[0][2] = "15.12.2026"
        r = analyze(self.source(rows, sep="\t", encoding="cp1251"), TODAY)
        self.assertEqual(r["summary"]["net"], D("2001.10"))

    def test_bom_csv_reordered_extra_and_quoted_fields(self):
        rows = sample()
        rows[6][8] = 'ООО "А, Б"'
        path = self.source([row[::-1]+["ok"] for row in rows], HEADER[::-1]+["Склад"], ",", "utf-8-sig")
        x = analyze(path, ago(0))["offers"][0]
        self.assertEqual((x["code"], x["name"]), ("001", 'ООО "А, Б"'))

    def test_cli_summary_does_not_disclose_identifiers_or_modify_input(self):
        rows = sample()
        for row in rows:
            for i in (0, 8, 9, 11):
                row[i] = "PRIVATE_" + row[i]
        src = self.source(rows)
        before = src.read_bytes()
        cmd = self.command(src, "--top", "0")
        self.assertEqual(cmd.returncode, 0, cmd.stderr)
        self.assertNotIn("PRIVATE", cmd.stdout + cmd.stderr)
        self.assertEqual(src.read_bytes(), before)
        r = json.loads(cmd.stdout)
        self.assertNotIn("org", r)
        for key in ("offers", "rules", "checks"):
            self.assertEqual(r[key], [])
        self.assertEqual(D(r["summary"]["net"]), 1100)

    def test_cli_top_keeps_full_counts(self):
        cmd = self.command(self.source(sample("ABD")), "--top", "1", "--limit", "2")
        self.assertEqual(cmd.returncode, 0, cmd.stderr)
        r = json.loads(cmd.stdout)
        self.assertEqual((len(r["offers"]), len(r["rules"]), len(r["checks"])), (1, 1, 1))
        self.assertEqual((r["summary"]["offers"], r["validation"]["offers"]), (2, 2))

    def test_cli_invalid_parameters_and_bad_input_write_nothing(self):
        path = self.root / "report.xlsx"
        for rows, top in ((sample(), -1), (sample(), 101), (order("X")*2, 1)):
            cmd = self.command(self.source(rows), "--top", str(top), "--xlsx", str(path))
            self.assertNotEqual(cmd.returncode, 0)
            self.assertFalse(path.exists())

    @unittest.skipUnless(openpyxl, "Requires Excel extras")
    def test_excel_typed_dates_selected_sheet_and_formula_rejection(self):
        path = self.root / "store.xlsx"
        wb = openpyxl.Workbook()
        self.addCleanup(wb.close)
        sheet = wb.create_sheet("Заказы")
        sheet.append(HEADER)
        for row in sample():
            row[2] = date.fromisoformat(row[2])
            sheet.append(row)
        wb.save(path)
        for name in (None, "Другой"):
            with self.assertRaises(ValueError):
                analyze(path, TODAY, sheet=name)
        self.assertEqual(analyze(path, TODAY, sheet="Заказы"), self.report(sample()))
        sheet["M2"] = "=100+3"
        wb.save(path)
        with self.assertRaises(ValueError):
            analyze(path, TODAY, sheet="Заказы")

    @unittest.skipUnless(openpyxl, "Requires Excel extras")
    def test_excel_uses_text_for_names_urls_and_leading_zeros(self):
        path = self.root / "report.xlsx"
        rows = sample()
        rows[6][8:10] = ["=3+4", "https://example.org"]
        export(path, self.report(rows))
        book = openpyxl.load_workbook(path)
        self.addCleanup(book.close)
        self.assertCountEqual(book.sheetnames, ["Обзор", "Предложения", "Связки", "Проверка", "Методика"])
        self.assertFalse(any(c.data_type in ("e", "f") or c.hyperlink for ws in book for row in ws for c in row))
        self.assertEqual([c.value for c in book["Предложения"][4][:5]],
                         ["001", "=3+4", "https://example.org", 1, "B"])

    @unittest.skipUnless(openpyxl, "Requires Excel extras")
    def test_excel_protect_existing_files(self):
        path = self.root / "old.xlsx"
        path.write_bytes(b"original")
        r = self.report(sample())
        with self.assertRaises((ValueError, FileExistsError)):
            export(path, r)
        self.assertEqual(path.read_bytes(), b"original")
        with self.assertRaises(ValueError):
            export(self.root / "bad.csv", r)

    @unittest.skipUnless(openpyxl, "Requires Excel extras")
    def test_excel_full_details_despite_top_zero(self):
        path = self.root / "full.xlsx"
        cmd = self.command(self.source(sample("ABD") + order("L", "B", "001")), "--limit", "2",
                           "--top", "0", "--xlsx", str(path))
        self.assertEqual(cmd.returncode, 0, cmd.stderr)
        self.assertFalse(json.loads(cmd.stdout)["checks"])
        book = openpyxl.load_workbook(path)
        self.addCleanup(book.close)
        s = book["Обзор"]
        self.assertEqual([s[x+"19"].value for x in "AEIM"], [2, 0.5, 0.5, 0])
        self.assertEqual([book["Проверка"][f"A{i}"].value for i in (4, 5)], ["001", "001"])
        self.assertTrue(s._charts)

    @unittest.skipUnless(openpyxl, "Requires Excel extras")
    def test_excel_holdout_missing_rates_are_not_zero(self):
        path = self.root / "empty.xlsx"
        export(path, self.report(order("X")))
        book = openpyxl.load_workbook(path)
        self.addCleanup(book.close)
        self.assertEqual(book["Обзор"]["A19"].value, 0)
        for key in ("E19", "I19", "M19"):
            self.assertEqual(book["Обзор"][key].value, "—")


if __name__ == "__main__":
    unittest.main(verbosity=2)
