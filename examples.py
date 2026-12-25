"""Offline, reproducible checks for the 14 bundled 1C examples. Python 3.10+."""
import argparse
from decimal import Decimal
import json
from pathlib import Path
import subprocess
import sys

ROOT = Path(__file__).resolve().parent
# Each case maps the name used by Codex to a fixed offline invocation and exact checks.
CASES = {'one-c-abc-xyz': (['scripts/abc_xyz.py',
                    'sample.csv',
                    '--start',
                    '2026-06',
                    '--end',
                    '2026-11',
                    '--metric',
                    'profit',
                    '--top',
                    '0'],
                   {'totals.classified': 9, 'totals.profit': 877600}),
 'one-c-cashflow-forecaster': (['scripts/cashflow.py',
                                'sample.csv',
                                '--start',
                                '2026-12-15',
                                '--opening',
                                '500000',
                                '--horizon',
                                '14',
                                '--reserve',
                                '100000',
                                '--delay',
                                '7',
                                '--top',
                                '0'],
                               {'scenarios.0.totals.peak_gap': 80000, 'scenarios.1.totals.peak_gap': 400000}),
 'one-c-customer-churn': (['scripts/churn.py',
                           'sample.csv',
                           '--as-of',
                           '2026-12-15',
                           '--horizon',
                           '30',
                           '--top',
                           '3'],
                          {'summary.at_risk': 3, 'summary.risk': 354000}),
 'one-c-customer-profitability': (['scripts/profitability.py',
                                   'sample.csv',
                                   '--start',
                                   '2026-12-01',
                                   '--end',
                                   '2026-12-15',
                                   '--target',
                                   '10',
                                   '--top',
                                   '0'],
                                  {'totals.contribution': 172500, 'totals.gross': 550000}),
 'one-c-demand-planner': (['scripts/demand.py',
                           'sample.csv',
                           '--as-of',
                           '2026-12-14',
                           '--review',
                           '7',
                           '--top',
                           '0'],
                          {'totals.budget': 474498, 'totals.orders': 4}),
 'one-c-discount-analyst': (['scripts/discounts.py',
                             'sample.csv',
                             '--from-date',
                             '2026-11-01',
                             '--as-of',
                             '2026-11-30',
                             '--volume-drop',
                             '10',
                             '--top',
                             '0'],
                            {'totals.excess': 20500,
                             'totals.profit': 182000,
                             'totals.target_profit': 202500}),
 'one-c-financial-analyst': (['scripts/analyze.py',
                              'sample.csv',
                              '--period',
                              '2026-12',
                              '--compare',
                              '2026-10',
                              '--by',
                              'item'],
                             {'change.gross_profit': -4000,
                              'current.gross_profit': 24000,
                              'current.margin_pct': 30}),
 'one-c-market-basket': (['scripts/basket.py',
                          'sample.csv',
                          '--as-of',
                          '2026-12-15',
                          '--horizon',
                          '30',
                          '--limit',
                          '1',
                          '--top',
                          '10'],
                         {'summary.baskets': 53, 'summary.rules': 6}),
 'one-c-procurement-analyst': (['scripts/procurement.py',
                                'sample.csv',
                                '--start',
                                '2026-12-01',
                                '--end',
                                '2026-12-15',
                                '--top',
                                '0'],
                               {'totals.contract_gap': 18000, 'totals.peer_gap': 14000}),
 'one-c-receivables-analyst': (['scripts/receivables.py',
                                'sample.csv',
                                '--as-of',
                                '2026-12-15',
                                '--top',
                                '0'],
                               {'totals.overdue': 600000,
                                'totals.overdue_disputed': 120000,
                                'totals.unknown': 50000}),
 'one-c-sales-decline': (['scripts/sales_decline.py',
                          'sample.csv',
                          '--base-start',
                          '2026-10-05',
                          '--base-end',
                          '2026-11-01',
                          '--start',
                          '2026-11-02',
                          '--end',
                          '2026-11-29',
                          '--top',
                          '0'],
                         {'totals.delta': -250000, 'totals.lost_customer': -200000}),
 'one-c-sales-plan-fact': (['scripts/plan_fact.py', 'sample.csv', '--as-of', '2026-11-30', '--top', '0'],
                           {'totals.actual_profit': 240000, 'totals.profit_delta': -60000}),
 'one-c-stock-analyst': (['scripts/inventory.py', 'sample.csv', '--top', '0'],
                         {'totals.excess_value': 180000, 'totals.review_value': 280000}),
 'one-c-supplier-performance': (['scripts/suppliers.py',
                                 'sample.csv',
                                 '--as-of',
                                 '2026-12-16',
                                 '--min-orders',
                                 '3',
                                 '--top',
                                 '0'],
                                {'totals.due': 12, 'totals.otif': '0.75', 'totals.success': 9})}


def verify(name):
    command, expected = CASES[name]
    result = subprocess.run(
        [sys.executable, "-X", "utf8", "-B", *command],
        cwd=ROOT / "skills" / name,
        capture_output=True, encoding="utf-8", timeout=45, check=True,
    )
    data = json.loads(result.stdout, parse_float=Decimal)
    for path, target in expected.items():
        value = data
        for key in path.split("."):
            value = value[int(key)] if isinstance(value, list) else value[key]
        if Decimal(str(value)) != Decimal(str(target)):
            raise ValueError(f"{path} expected {target}, got {value}")
    if name == "one-c-market-basket":
        match = next((r for r in data["rules"] if r["source"] == "C01" and r["target"] == "D01"), None)
        if match is None or [match["orders"], match["source_count"], match["target_count"]] != [5, 10, 7]:
            raise ValueError("Expected five baskets containing both a drill and bits")
    return result.stdout


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    group = parser.add_mutually_exclusive_group()
    group.add_argument("skill", nargs="?", choices=sorted(CASES))
    group.add_argument("--all", action="store_true", help="Run every sample and verify its totals")
    parser.add_argument("--json", action="store_true", help="Print the full report for one skill")
    args = parser.parse_args()
    if args.json and not args.skill:
        parser.error("--json requires a single skill")
    if not args.skill and not args.all:
        print("\n".join(sorted(CASES)))
        return 0
    failed = False
    for name in (sorted(CASES) if args.all else [args.skill]):
        try:
            report = verify(name)
            if args.json:
                sys.stdout.buffer.write(report.encode("utf-8"))
            else:
                print("OK", name, *[f"{k}={v}" for k, v in CASES[name][1].items()])
        except (ValueError, LookupError, ArithmeticError, OSError, subprocess.SubprocessError) as exc:
            print("ERROR", name, str(exc), file=sys.stderr)
            if isinstance(exc, subprocess.CalledProcessError):
                print(exc.stderr, file=sys.stderr)
            failed = True
    return int(failed)


if __name__ == "__main__":
    raise SystemExit(main())
