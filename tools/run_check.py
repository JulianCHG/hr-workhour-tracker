"""Step 9 - the Run check workbook: one page to read before using the report.

Sheets: Summary (PASS/CHECK per source and per check), Totals (vs last month),
Needs a decision (people or days a person has to look at).
"""
from openpyxl import load_workbook
from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import Alignment, Font, PatternFill

from xlsx_util import header, new_workbook, page_fit, save

GREEN = PatternFill("solid", start_color="C6EFCE", end_color="C6EFCE")
AMBER = PatternFill("solid", start_color="FFEB9C", end_color="FFEB9C")
RED = PatternFill("solid", start_color="FFC7CE", end_color="FFC7CE")
LABELS = {"attendance": "Attendance", "annual leave": "Annual leave", "mc and other leave": "MC / other leave",
          "ot hours": "OT hours", "payroll list": "Payroll list", "decisions register": "Decisions register"}


def previous_totals(prev_check):
    if not prev_check:
        return {}
    ws = load_workbook(prev_check, data_only=True)["Totals"]
    return {r[0]: r[1] for r in ws.iter_rows(min_row=2, values_only=True) if r[0]}


def totals(roster, exp):
    a = {p: exp[p]["Actual"] for p in exp}
    return {
        "Headcount": len(roster),
        "Work hours (actual)": round(sum(sum(x["work"]) for x in a.values()), 2),
        "Annual leave hours": round(sum(sum(x["al"]) for x in a.values()), 2),
        "MC / other leave hours": round(sum(sum(x["mc"]) for x in a.values()), 2),
        "OT hours": round(sum(sum(x["ot"]) for x in a.values()), 2),
        "People with a week over 60 h": sum(1 for x in a.values() if x["peak"] > 60),
        "People with a week of 55-60 h": sum(1 for x in a.values() if 55 <= x["peak"] <= 60),
    }


def build(path, title, source_checks, result, roster, notes, prev_check, report_name):
    wb = new_workbook()
    ws = wb.active
    ws.title = "Summary"
    ws["A1"] = f"Run check - {title}"
    ws["A1"].font = Font(bold=True, size=14)
    ws["A2"] = f"Report checked: {report_name}"
    header(ws, 4, ["Source / check", "File or detail", "Rows", "Month check", "Result"])
    r = 5
    for c in source_checks:
        for j, v in enumerate([LABELS.get(c["source"], c["source"]), c["file"], c["rows"], c["month_check"],
                               c["result"]], 1):
            ws.cell(row=r, column=j, value=v).alignment = Alignment(horizontal="center" if j == 3 else "left")
        r += 1
    checks = [
        ("Independent recalculation", f"{result['cells']} cells compared, {len(result['mismatches'])} differences",
         "PASS" if not result["mismatches"] else "CHECK"),
        ("Formula errors", f"{result['formula_errors']} found ({result['formulas']})",
         "PASS" if result["formula_errors"] == 0 else "CHECK"),
        ("Dashboard filters react", result["filter_test"],
         "PASS" if result.get("filter_ok") else "CHECK"),
        ("Items that need a decision", f"{sum(1 for n in notes if n['decision'])} - see 'Needs a decision'",
         "CHECK" if any(n["decision"] for n in notes) else "PASS"),
        ("Overall", "Report numbers match the independent check" if result["passed"] else "Do not use the report yet",
         "PASS" if result["passed"] else "FAIL"),
    ]
    for name, detail, res in checks:
        ws.cell(row=r, column=1, value=name)
        ws.cell(row=r, column=2, value=detail)
        ws.cell(row=r, column=5, value=res)
        r += 1
    ws.cell(row=r - 1, column=1).font = Font(bold=True)
    rng = f"E5:E{r - 1}"
    ws.conditional_formatting.add(rng, CellIsRule(operator="equal", formula=['"PASS"'], fill=GREEN))
    ws.conditional_formatting.add(rng, CellIsRule(operator="equal", formula=['"CHECK"'], fill=AMBER))
    ws.conditional_formatting.add(rng, CellIsRule(operator="equal", formula=['"FAIL"'], fill=RED))
    if result["mismatches"]:
        ws.cell(row=r + 1, column=1, value="First differences").font = Font(bold=True)
        for k, m in enumerate(result["mismatches"][:30]):
            ws.cell(row=r + 2 + k, column=1, value=m)
    for letter, w in {"A": 30, "B": 62, "C": 8, "D": 40, "E": 10}.items():
        ws.column_dimensions[letter].width = w
    page_fit(ws)

    tw = wb.create_sheet("Totals")
    header(tw, 1, ["Measure", "This month", "Last month", "Change"])
    now, prev = totals(roster, result["expected"]), previous_totals(prev_check)
    for k, (name, v) in enumerate(now.items(), start=2):
        tw.cell(row=k, column=1, value=name)
        tw.cell(row=k, column=2, value=v)
        tw.cell(row=k, column=3, value=prev.get(name, "no earlier run"))
        tw.cell(row=k, column=4, value=round(v - prev[name], 2) if name in prev else "")
    for letter, w in {"A": 32, "B": 14, "C": 16, "D": 12}.items():
        tw.column_dimensions[letter].width = w
    page_fit(tw)

    nw = wb.create_sheet("Needs a decision")
    header(nw, 1, ["Type", "Employee ID", "Name", "Date", "Detail", "Decision (fill in)"])
    k = 2
    for n in notes:
        if n["decision"]:
            for j, v in enumerate([n["kind"], n["id"], n["name"], n["date"], n["detail"], ""], 1):
                cell = nw.cell(row=k, column=j, value=v)
                if j == 4:
                    cell.number_format = "yyyy-mm-dd"
            k += 1
    for letter, w in {"A": 22, "B": 12, "C": 16, "D": 12, "E": 62, "F": 22}.items():
        nw.column_dimensions[letter].width = w
    page_fit(nw)
    save(wb, path)
    return now
