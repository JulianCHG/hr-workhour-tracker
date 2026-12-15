# HR Work Hour Tracker (sample)

A one-click monthly working-hours report: clocking, leave and OT files in, a weekly hours report with flags and built-in checks out.

> **Data notice:** All names, IDs, hours and company details in this repo are fictional sample data created for this demo. No real employee, candidate or company data is included. The tool was rebuilt from scratch to show the method, in line with data-protection practice (e.g. PDPA).

> **All data in this repository is invented sample data.** Northwind Assembly, the people (Employee A, Employee B, ...), the IDs (E001, E002, ...), the shifts, the leave requests and the OT hours are fictional.

## Problem

Monthly working hours were pieced together by hand from clocking, leave and OT exports. That took time each month and made it hard to monitor weekly hour limits consistently.

## What was built

One run per month (`Run work hour report.bat` on Windows, `run_month.sh` on Mac/Linux):

1. **Finds and checks the inputs.** It looks for the month's six files (attendance clocking, annual leave, MC/other leave, OT hours, payroll list, decisions register), checks every dated file really belongs to that month, and reads copies so the originals are never changed. An earlier report for the same month is moved to `_previous runs/`.
2. **Works out weekly hours per person** (weeks run Sunday to Saturday): work, annual leave, MC/other leave and OT. Work is the clocked time minus lunch, rounded to 0.25 h. OT comes only from the OT file, and OT that is already inside the clocked time is not counted twice. Joiners and leavers stay on the list with a Status.
3. **Builds the report in two views.** *Actual* uses the real clock times. *Scheduled* clips clock times to the scheduled shift first.
4. **Dashboard** with Department and DL/IDL filters: headline tiles, weekly trend, department breakdown (OT participation and average OT per OT person), and the Top 15 by peak week. Weeks over **60** combined hours turn **red**; weeks of **55-60** hours turn **orange**.
5. **Detail sheets:** annual leave and MC/other leave requests (how many hours each one counted, and in which week), Data Notes and Methodology.
6. **Independent recalculation.** Separate code recalculates every number from the input files, LibreOffice calculates the report's formulas, and the two are compared cell by cell. It also checks for formula errors and that the Dashboard filters react.
7. **Run check workbook:** PASS/CHECK per source file and per check, totals against last month, and a "Needs a decision" list (missing clock times, days with no clock and no leave, people not on the payroll list).

The report's weekly numbers are plain values; every total, the combined week, the peak week, the flag and the whole dashboard are live Excel formulas. No macros.

## Try it

You need Python 3.9+ and [LibreOffice](https://www.libreoffice.org/) (used for the formula check; if it is not on the PATH, set `LIBREOFFICE` to the `soffice` program).

```
pip install -r requirements.txt
python demo/make_demo.py                 # makes the fictional inputs in sample-data/March 2026/
./run_month.sh 2026-03                   # or double-click "Run work hour report.bat" and type 2026-03
```

The report and the Run check appear in `output/March 2026/`. Open the **Run check** first: when the Overall line says PASS, the report matches the independent check. To use your own files, put them in a folder per month (e.g. `input/April 2026/`) and run `python tools/run_month.py 2026-04 --data input`.

## Files

| Path | What it is |
|---|---|
| `Run work hour report.bat` | Windows one-click run: asks for the month, then runs the pipeline. |
| `run_month.sh` | The same run for Mac/Linux. |
| `tools/run_month.py` | Finds the inputs, checks the month, runs the steps in order. |
| `tools/extract.py` | Reads the files, month check, roster, applies the decisions register. |
| `tools/compute.py` | Weekly work / leave / OT hours, both views. |
| `tools/build_report.py` | Writes the report workbook (dashboard, general sheets, detail sheets). |
| `tools/verify.py` | Independent recalculation, formula-error check and filter test. |
| `tools/run_check.py` | Writes the Run check workbook. |
| `tools/xlsx_util.py` | Small shared helpers (file properties, header style, reading tables). |
| `demo/make_demo.py` | Generates the fictional inputs (40 people, March 2026, fixed random seed). |
| `sample-data/March 2026/` | The fictional inputs. |
| `sample-output/March 2026/` | The report and Run check produced from them. |
| `screenshots/` | Pictures of the sample output. |

## How AI was used

Julian designed and built the original tool. He uses Grok Bot and Claude Code in his daily HR work to improve tools like this one. This public sample was rebuilt with AI (Claude) from synthetic data only.

## Result

Julian built and owns this monthly run. It replaced the manual monthly assembly with automated monthly working-hours monitoring: every month the same rules, the same 55/60-hour weekly flags, and a built-in check that the numbers add up before the report is used.

## Screenshots

Dashboard (sample month, no filter):

![Dashboard](screenshots/1-dashboard.png)

General sheet - summary columns with the red and orange weekly flags:

![General sheet](screenshots/2-general-sheet.png)

Run check:

![Run check](screenshots/3-run-check.png)

Needs a decision:

![Needs a decision](screenshots/4-needs-a-decision.png)

Previews were rendered with LibreOffice, so fonts may look slightly different from Excel.

## License

MIT - see [LICENSE](LICENSE).
