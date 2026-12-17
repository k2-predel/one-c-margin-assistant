"""Run the repository's Python and Node.js tests without installing packages."""
from pathlib import Path
import re
import shutil
import subprocess
import sys

ROOT = Path(__file__).resolve().parent


def main() -> int:
    skills = sorted(p for p in (ROOT / "skills").glob("one-c-*") if p.is_dir())
    failures = []
    total = skipped = 0
    if len(skills) != 14:
        failures.append(f"expected 14 skill folders, found {len(skills)}")

    # Several skills have unrelated modules named formats and workbook.
    # A fresh interpreter per script keeps imports local to its own skill.
    for skill in skills:
        tests = sorted((skill / "scripts").glob("test_*.py"))
        if not tests:
            failures.append(f"{skill.name}: no Python tests")
        for test in tests:
            path = test.relative_to(ROOT)
            result = subprocess.run(
                [sys.executable, "-B", "-X", "utf8", str(path)],
                cwd=ROOT, stdout=subprocess.PIPE, stderr=subprocess.STDOUT,
                text=True, encoding="utf-8", errors="replace",
            )
            count = re.search(r"^Ran (\d+) tests? in ", result.stdout, re.M)
            ignored = re.search(r"skipped=(\d+)", result.stdout)
            if result.returncode or not count or int(count[1]) == 0:
                failures.append(str(path))
                print(result.stdout, flush=True)
                continue
            total += int(count[1])
            skipped += int(ignored[1]) if ignored else 0
            print(f"{path}  {count[1]} tests  {result.stdout.strip().splitlines()[-1]}", flush=True)

    print(f"Python: {total} tests in successful suites, {skipped} skipped.", flush=True)
    if skipped:
        print("Check optional Excel dependencies in scripts/requirements.txt.", flush=True)

    node = shutil.which("node")
    scripts = sorted(ROOT.glob("*.test.js")) + sorted((ROOT / "tests").glob("*.test.js"))
    if not node:
        failures.append("Node.js was not found on PATH")
    elif not (ROOT / "checks.test.js").is_file():
        failures.append("missing checks.test.js")
    else:
        args = [node, "--test", *(str(p.relative_to(ROOT)) for p in scripts)]
        if subprocess.run(args, cwd=ROOT).returncode:
            failures.append("Node.js tests")

    if failures:
        print("Failed:", *failures, sep="\n  ", file=sys.stderr)
        return 1
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
