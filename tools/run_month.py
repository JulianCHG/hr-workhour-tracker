"""One-click monthly working-hours report.

    python tools/run_month.py 2026-03                      (reads sample-data/, writes output/)
    python tools/run_month.py 2026-03 --data my-data --out my-output

Finds the month's six input files, checks they belong to that month, reads copies (the
originals are never opened for writing), moves any earlier report for the same month into
'_previous runs', then builds the report, runs the independent check and writes the Run check.
"""
import argparse
import datetime as dt
import shutil
import sys
import tempfile
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
import build_report  # noqa: E402
import compute  # noqa: E402
import extract  # noqa: E402
import run_check  # noqa: E402
import verify  # noqa: E402

ROOT = Path(__file__).resolve().parent.parent


def parse_month(text):
    text = text.strip()
    for fmt in ("%Y-%m", "%B %Y", "%b %Y", "%Y%m"):
        try:
            d = dt.datetime.strptime(text, fmt)
            return d.year, d.month
        except ValueError:
            pass
    raise SystemExit(f"Could not read the month '{text}'. Use e.g. 2026-03 or March 2026.")


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("month", help="e.g. 2026-03 or 'March 2026'")
    ap.add_argument("--data", default=str(ROOT / "sample-data"), help="folder that holds one sub-folder per month")
    ap.add_argument("--out", default=str(ROOT / "output"), help="where the report goes")
    args = ap.parse_args()

    year, month = parse_month(args.month)
    first = dt.date(year, month, 1)
    long_name, short = f"{first:%B %Y}", f"{first:%b %Y}"
    data_root = Path(args.data)
    folder = next((data_root / n for n in (long_name, f"{year}-{month:02d}") if (data_root / n).is_dir()), None)
    if folder is None:
        raise SystemExit(f"No folder '{long_name}' or '{year}-{month:02d}' in {data_root}")

    print(f"[1/6] Finding and checking the input files for {long_name}")
    found = extract.find_files(folder)
    with tempfile.TemporaryDirectory() as tmp:
        files = {}
        for k, f in found.items():
            files[k] = Path(tmp) / f.name
            shutil.copy2(f, files[k])
        data, source_checks = extract.load(files, year, month)
        roster, notes = extract.build_roster(data, year, month)

        print(f"[2/6] Working out weekly hours for {len(roster)} people")
        wks, res, leave_rows, notes2, _ = compute.compute(data, roster, year, month)
        notes += notes2

        out = Path(args.out) / long_name
        out.mkdir(parents=True, exist_ok=True)
        old = [f for f in out.glob("*.xlsx")]
        if old:
            dest = out / "_previous runs" / dt.datetime.now().strftime("%Y-%m-%d %H%M")
            dest.mkdir(parents=True, exist_ok=True)
            for f in old:
                shutil.move(str(f), dest / f.name)
            print(f"      moved {len(old)} earlier file(s) to {dest.relative_to(out)}")

        title = f"Northwind Assembly - Employee Work Hour Report - {long_name}"
        report = out / f"Employee Work Hour Report {short}.xlsx"
        print(f"[3/6] Building {report.name}")
        info = build_report.build(report, title, wks, roster, res, leave_rows, notes)

        print("[4/6] Independent recalculation and formula check (LibreOffice)")
        result = verify.check(report, files, year, month, info["layout"], info["last_row"])

        print("[5/6] Writing the Run check")
        prev = first - dt.timedelta(days=1)
        prev_check = next((Path(args.out) / f"{prev:%B %Y}").glob("Run check*.xlsx"), None) \
            if (Path(args.out) / f"{prev:%B %Y}").is_dir() else None
        check_path = out / f"Run check {short}.xlsx"
        tot = run_check.build(check_path, long_name, source_checks, result, roster, notes, prev_check, report.name)

    print("[6/6] Done")
    print(f"      Report    : {report}")
    print(f"      Run check : {check_path}")
    print(f"      People {tot['Headcount']}, work {tot['Work hours (actual)']:,.2f} h, OT {tot['OT hours']:,.2f} h, "
          f"over 60 h: {tot['People with a week over 60 h']}, 55-60 h: {tot['People with a week of 55-60 h']}")
    print(f"      Independent check: {'PASS' if result['passed'] else 'FAIL'} "
          f"({result['cells']} cells, {len(result['mismatches'])} differences, "
          f"{result['formula_errors']} formula errors; filters {result['filter_test']})")
    for m in result["mismatches"][:10]:
        print("      -", m)
    return 0 if result["passed"] else 1


if __name__ == "__main__":
    sys.exit(main())
