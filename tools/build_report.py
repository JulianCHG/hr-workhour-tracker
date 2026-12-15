"""Step 3-5 - write the report workbook.

Sheets: Dashboard, General (Actual), General (Scheduled), Annual Leave Detail,
MC-OL Leave Detail, Data Notes, Methodology.
Weekly hours are values; every total, the combined week, the peak week, the flag and the
whole dashboard are live formulas, so the Department and DL/IDL filters react in Excel.
"""
from openpyxl.chart import BarChart, Reference
from openpyxl.formatting.rule import CellIsRule, FormulaRule
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter as L
from openpyxl.worksheet.datavalidation import DataValidation

from xlsx_util import header, new_workbook, page_fit, save

COMPANY = "Northwind Assembly"
DEPTS = ["Production", "Quality", "Warehouse", "Engineering", "HR"]
RED = PatternFill("solid", start_color="F8696B", end_color="F8696B")
ORANGE = PatternFill("solid", start_color="FFB347", end_color="FFB347")
TILE = PatternFill("solid", start_color="DDEBF7", end_color="DDEBF7")
BLOCKS = [("work", "Work"), ("al", "Annual Leave"), ("mc", "MC-OL"), ("ot", "OT")]


def layout(n):
    """Column numbers on a General sheet for n weeks."""
    c = dict(comb=6, peak=6 + n, flag=7 + n)
    col = 8 + n
    for key, _ in BLOCKS:
        c[key] = col
        c[key + "_total"] = col + n
        col += n + 1
    c["infilter"], c["rank"] = col, col + 1
    return c


def write_general(ws, wks, roster, res, view):
    n = len(wks)
    c = layout(n)
    heads = ["Employee ID", "Name", "Department", "Category", "Status"]
    heads += [f"Combined {w[0]}" for w in wks] + ["Peak Week (h)", "Flag"]
    for _, label in BLOCKS:
        heads += [f"{label} {w[0]}" for w in wks] + [f"{label} Month Total"]
    heads += ["In dashboard filter", "Rank key"]
    header(ws, 1, heads)
    last = len(roster) + 1
    for r, p in enumerate(roster, start=2):
        ws.cell(row=r, column=1, value=p["id"])
        ws.cell(row=r, column=2, value=p["name"])
        ws.cell(row=r, column=3, value=p["dept"])
        ws.cell(row=r, column=4, value=p["category"])
        ws.cell(row=r, column=5, value=p["status"])
        for key, _ in BLOCKS:
            for i in range(n):
                ws.cell(row=r, column=c[key] + i, value=res[p["id"]][key][i])
            ws.cell(row=r, column=c[key + "_total"],
                    value=f"=SUM({L(c[key])}{r}:{L(c[key] + n - 1)}{r})")
        for i in range(n):
            parts = "+".join(f"{L(c[key] + i)}{r}" for key, _ in BLOCKS)
            ws.cell(row=r, column=c["comb"] + i, value=f"={parts}")
        pk = f"{L(c['peak'])}{r}"
        ws.cell(row=r, column=c["peak"], value=f"=MAX({L(c['comb'])}{r}:{L(c['comb'] + n - 1)}{r})")
        ws.cell(row=r, column=c["flag"], value=f'=IF({pk}>60,"Over 60",IF({pk}>=55,"55-60",""))')
        ws.cell(row=r, column=c["infilter"],
                value=f'=IF(AND(OR(Dashboard!$C$4="All",Dashboard!$C$4=C{r}),'
                      f'OR(Dashboard!$C$5="All",Dashboard!$C$5=D{r})),1,0)')
        ws.cell(row=r, column=c["rank"], value=f"=IF({L(c['infilter'])}{r}=1,{pk}-ROW()/100000,-1)")
    for col in range(c["comb"], c["rank"] + 1):
        for row in range(2, last + 1):
            ws.cell(row=row, column=col).number_format = "0.00"
    rng = f"{L(c['comb'])}2:{L(c['peak'])}{last}"
    ws.conditional_formatting.add(rng, CellIsRule(operator="greaterThan", formula=["60"], fill=RED, stopIfTrue=True))
    ws.conditional_formatting.add(rng, CellIsRule(operator="between", formula=["55", "60"], fill=ORANGE))
    fl = f"{L(c['flag'])}2:{L(c['flag'])}{last}"
    ws.conditional_formatting.add(fl, FormulaRule(formula=[f'{L(c["flag"])}2="Over 60"'], fill=RED))
    ws.conditional_formatting.add(fl, FormulaRule(formula=[f'{L(c["flag"])}2="55-60"'], fill=ORANGE))
    ws.freeze_panes = "F2"
    ws.row_dimensions[1].height = 45
    for col in range(1, c["rank"] + 2):
        ws.column_dimensions[L(col)].width = 11
    ws.column_dimensions["B"].width = 16
    ws.column_dimensions["C"].width = 13
    ws.column_dimensions["E"].width = 14
    page_fit(ws, f"A1:{L(c['flag'])}{last}")
    return c, last


def write_dashboard(ws, wks, roster, gen, c, last, title):
    n = len(wks)
    g = f"'{gen}'!"

    def col(key, i=0):
        return f"{g}${L(c[key] + i)}$2:${L(c[key] + i)}${last}"

    inf, dept, peak = col("infilter"), f"{g}$C$2:$C${last}", col("peak")
    ws["B2"] = title
    ws["B2"].font = Font(bold=True, size=16, color="1F4E78")
    ws["B4"], ws["C4"] = "Department", "All"
    ws["B5"], ws["C5"] = "Category (DL/IDL)", "All"
    for a in ("C4", "C5"):
        ws[a].fill = PatternFill("solid", start_color="FFF2CC", end_color="FFF2CC")
        ws[a].font = Font(bold=True)
    dv1 = DataValidation(type="list", formula1='"All,' + ",".join(DEPTS) + '"', allow_blank=False)
    dv2 = DataValidation(type="list", formula1='"All,DL,IDL"', allow_blank=False)
    ws.add_data_validation(dv1)
    ws.add_data_validation(dv2)
    dv1.add("C4")
    dv2.add("C5")
    ws["E4"] = "Pick a department and a category - every number below follows the filter."
    ws["E5"] = "Red = a week over 60 combined hours. Orange = a week of 55-60 hours."
    tiles = [("Headcount", f"=SUMPRODUCT({inf})"),
             ("Work hours", f"=SUMPRODUCT({inf},{col('work_total')})"),
             ("Annual leave hours", f"=SUMPRODUCT({inf},{col('al_total')})"),
             ("MC / other leave hours", f"=SUMPRODUCT({inf},{col('mc_total')})"),
             ("OT hours", f"=SUMPRODUCT({inf},{col('ot_total')})"),
             ("People with a week over 60 h", f"=SUMPRODUCT({inf}*({peak}>60))"),
             ("People with a week of 55-60 h", f"=SUMPRODUCT({inf}*({peak}>=55)*({peak}<=60))")]
    for i, (label, f) in enumerate(tiles):
        a, b = ws.cell(row=7, column=2 + i, value=label), ws.cell(row=8, column=2 + i, value=f)
        a.fill = b.fill = TILE
        a.alignment = Alignment(wrap_text=True, horizontal="center")
        b.font = Font(bold=True, size=14)
        b.alignment = Alignment(horizontal="center")
        b.number_format = "#,##0" if i in (0, 5, 6) else "#,##0.00"
    ws.cell(row=8, column=7).fill = RED
    ws.cell(row=8, column=8).fill = ORANGE

    r0 = 11
    ws.cell(row=r0, column=2, value="Weekly trend (hours)").font = Font(bold=True, size=12)
    header(ws, r0 + 1, ["Week", "Work", "Annual leave", "MC / other leave", "OT", "Combined", "Over 60 h (people)"], col=2)
    for i, w in enumerate(wks):
        r = r0 + 2 + i
        ws.cell(row=r, column=2, value=w[0])
        for j, key in enumerate(("work", "al", "mc", "ot")):
            ws.cell(row=r, column=3 + j, value=f"=SUMPRODUCT({inf},{col(key, i)})").number_format = "#,##0.00"
        ws.cell(row=r, column=7, value=f"=SUM(C{r}:F{r})").number_format = "#,##0.00"
        ws.cell(row=r, column=8, value=f"=SUMPRODUCT({inf}*({col('comb', i)}>60))")
    ch = BarChart()
    ch.type, ch.grouping, ch.overlap = "col", "stacked", 100
    ch.title, ch.y_axis.title = "Hours by week", "Hours"
    ch.add_data(Reference(ws, min_col=3, max_col=6, min_row=r0 + 1, max_row=r0 + 1 + n), titles_from_data=True)
    ch.set_categories(Reference(ws, min_col=2, min_row=r0 + 2, max_row=r0 + 1 + n))
    ch.height, ch.width = 7.5, 15
    ws.add_chart(ch, "J11")

    r1 = r0 + 3 + n
    ws.cell(row=r1, column=2, value="Department breakdown").font = Font(bold=True, size=12)
    header(ws, r1 + 1, ["Department", "Headcount", "Work hours", "OT hours", "OT participation",
                        "Avg OT hours (OT people)", "Over 60 h", "55-60 h"], col=2)
    for k, d in enumerate(DEPTS + ["Total"]):
        r = r1 + 2 + k
        sel = f"{inf}" if d == "Total" else f"({dept}=$B{r})*{inf}"
        ws.cell(row=r, column=2, value=d)
        ws.cell(row=r, column=3, value=f"=SUMPRODUCT({sel})")
        ws.cell(row=r, column=4, value=f"=SUMPRODUCT({sel}*{col('work_total')})").number_format = "#,##0.00"
        ws.cell(row=r, column=5, value=f"=SUMPRODUCT({sel}*{col('ot_total')})").number_format = "#,##0.00"
        x = f"SUMPRODUCT({sel}*({col('ot_total')}>0))"
        ws.cell(row=r, column=6, value=f'=IF(C{r}=0,"-",TEXT({x}/C{r},"0%")&" ("&{x}&"/"&C{r}&")")')
        ws.cell(row=r, column=6).alignment = Alignment(horizontal="center")
        ws.cell(row=r, column=7, value=f"=IF({x}=0,0,E{r}/{x})").number_format = "0.00"
        ws.cell(row=r, column=8, value=f"=SUMPRODUCT({sel}*({peak}>60))")
        ws.cell(row=r, column=9, value=f"=SUMPRODUCT({sel}*({peak}>=55)*({peak}<=60))")
        if d == "Total":
            for cc in range(2, 10):
                ws.cell(row=r, column=cc).font = Font(bold=True)

    r2 = r1 + 4 + len(DEPTS)
    ws.cell(row=r2, column=2, value="Top 15 by peak week (combined hours)").font = Font(bold=True, size=12)
    header(ws, r2 + 1, ["Rank", "Employee ID", "Name", "Department", "Category", "Peak week (h)", "Flag"], col=2)
    rk = col("rank")
    for k in range(1, 16):
        r = r2 + 1 + k
        big = f"LARGE({rk},{k})"
        pos = f"MATCH({big},{rk},0)"
        ws.cell(row=r, column=2, value=k)
        for j, src in enumerate(("A", "B", "C", "D")):
            ws.cell(row=r, column=3 + j,
                    value=f'=IF({big}<0,"",INDEX({g}${src}$2:${src}${last},{pos}))')
        ws.cell(row=r, column=7, value=f'=IF({big}<0,"",INDEX({peak},{pos}))').number_format = "0.00"
        ws.cell(row=r, column=8, value=f'=IF({big}<0,"",INDEX({col("flag")},{pos}))')
    top = f"G{r2 + 2}:G{r2 + 16}"
    ws.conditional_formatting.add(top, CellIsRule(operator="greaterThan", formula=["60"], fill=RED, stopIfTrue=True))
    ws.conditional_formatting.add(top, CellIsRule(operator="between", formula=["55", "60"], fill=ORANGE))
    for letter, w in {"A": 2, "B": 22, "C": 13, "D": 16, "E": 15, "F": 16, "G": 15, "H": 15, "I": 12}.items():
        ws.column_dimensions[letter].width = w
    ws.row_dimensions[7].height = 32
    return r2 + 16


def write_compare(ws, row, c_act, c_sch, last):
    ws.cell(row=row, column=10, value="Actual vs scheduled view (whole site, no filter)").font = Font(bold=True, size=12)
    header(ws, row + 1, ["Measure", "Actual", "Scheduled"], col=10)
    items = [("Work hours", "work_total", "SUM"), ("OT hours", "ot_total", "SUM"),
             ("People with a week over 60 h", "peak", ">60"), ("People with a week of 55-60 h", "peak", "55")]
    for k, (label, key, how) in enumerate(items):
        r = row + 2 + k
        ws.cell(row=r, column=10, value=label)
        for j, (sheet, c) in enumerate((("General (Actual)", c_act), ("General (Scheduled)", c_sch))):
            rng = f"'{sheet}'!${L(c[key])}$2:${L(c[key])}${last}"
            f = {"SUM": f"=SUM({rng})", ">60": f'=COUNTIF({rng},">60")',
                 "55": f'=COUNTIFS({rng},">=55",{rng},"<=60")'}[how]
            ws.cell(row=r, column=11 + j, value=f).number_format = "#,##0.00" if how == "SUM" else "0"
    ws.column_dimensions["J"].width = 30
    ws.column_dimensions["K"].width = 12
    ws.column_dimensions["L"].width = 12


def write_leave(ws, wks, rows, kind):
    n = len(wks)
    mc = kind == "MC/other leave"
    heads = ["Request ID", "Employee ID", "Name"] + (["Leave Type"] if mc else []) + \
            ["Start", "End", "Total Hours in file" if mc else "Days", "Status", "Hours counted"] + \
            [w[0] for w in wks] + ["Note"]
    header(ws, 1, heads)
    r = 2
    for row in rows:
        if row["kind"] != kind:
            continue
        s = row["src"]
        vals = [s["req"], s["id"], s["name"]] + ([s["type"]] if mc else []) + \
               [s["start"], s["end"], s["hours"] if mc else s["days"], s["status"], row["counted"]] + \
               row["per_week"] + [row["reason"]]
        for j, v in enumerate(vals, start=1):
            cell = ws.cell(row=r, column=j, value=v)
            if j in ((5, 6) if mc else (4, 5)):
                cell.number_format = "yyyy-mm-dd hh:mm"
        r += 1
    for j in range(1, len(heads) + 1):
        ws.column_dimensions[L(j)].width = 15
    ws.column_dimensions[L(len(heads))].width = 45
    ws.freeze_panes = "A2"
    page_fit(ws)
    return r - 2


def write_notes(ws, notes):
    header(ws, 1, ["Type", "Employee ID", "Name", "Date", "Detail", "Needs a decision?"])
    for r, nt in enumerate(notes, start=2):
        for j, v in enumerate([nt["kind"], nt["id"], nt["name"], nt["date"], nt["detail"],
                               "Yes" if nt["decision"] else ""], start=1):
            cell = ws.cell(row=r, column=j, value=v)
            if j == 4:
                cell.number_format = "yyyy-mm-dd"
    for letter, w in {"A": 24, "B": 12, "C": 16, "D": 12, "E": 70, "F": 16}.items():
        ws.column_dimensions[letter].width = w
    ws.freeze_panes = "A2"
    page_fit(ws)


METHOD = [
    ("What this report is", "Weekly working hours per person for one month: work, annual leave, MC/other leave and OT, "
                            "added up per week so long weeks stand out."),
    ("Who is included", "Everyone in the month's attendance file. Joiners and leavers stay on the list with a Status. "
                        "The decisions register wins over the payroll list (category, last day, never started)."),
    ("Weeks", "Sunday to Saturday. The first and last week of the month can be short."),
    ("Work hours", "First clock-in to last clock-out, minus 1 hour lunch, when both halves of the day are clocked. "
                   "If only one half is complete, only that half counts (no lunch). Rounded to the nearest 0.25 hour."),
    ("Actual vs Scheduled", "General (Actual) uses the real clock times. General (Scheduled) first clips each clock time "
                            "to the scheduled shift, so early arrival or late leaving does not add hours."),
    ("OT hours", "Only from the OT file. When the OT is already inside the clocked time (clock-out later than "
                 "scheduled, or OT at least half of the clocked time) it is taken out of Work so it is not counted twice."),
    ("Annual leave", "Days x the person's standard daily hours (the usual scheduled shift minus lunch), spread evenly "
                     "over the scheduled days the request covers. Rejected requests are ignored."),
    ("MC / other leave", "The total hours in the leave file, spread evenly over the scheduled days. If the total is "
                         "blank, it is worked out from the start and end time. Rejected requests are ignored."),
    ("Night shift", "A shift that starts in the evening belongs to the date it starts, also for leave."),
    ("Combined week", "Work + Annual leave + MC/other leave + OT for that week."),
    ("Flags", "Red: a week over 60 combined hours. Orange: a week of 55 to 60 hours."),
    ("Filters", "Department and Category on the Dashboard drive every table and tile through the "
                "'In dashboard filter' column on General (Actual)."),
    ("Printing", "The General sheets print the summary columns (ID to Flag); the weekly detail is to the right."),
    ("Checks", "Every run recalculates all numbers with separate code and compares them cell by cell. "
               "See the Run check workbook."),
]


def build(path, title, wks, roster, res, leave_rows, notes):
    wb = new_workbook()
    dash = wb.active
    dash.title = "Dashboard"
    ga, gs = wb.create_sheet("General (Actual)"), wb.create_sheet("General (Scheduled)")
    c_act, last = write_general(ga, wks, roster, res["Actual"], "Actual")
    c_sch, _ = write_general(gs, wks, roster, res["Scheduled"], "Scheduled")
    end = write_dashboard(dash, wks, roster, "General (Actual)", c_act, last, title)
    write_compare(dash, 28, c_act, c_sch, last)
    page_fit(dash, f"A1:R{end}")
    n_al = write_leave(wb.create_sheet("Annual Leave Detail"), wks, leave_rows, "Annual leave")
    n_mc = write_leave(wb.create_sheet("MC-OL Leave Detail"), wks, leave_rows, "MC/other leave")
    write_notes(wb.create_sheet("Data Notes"), notes)
    ws = wb.create_sheet("Methodology")
    ws["A1"] = f"{title} - how the numbers are made"
    ws["A1"].font = Font(bold=True, size=13)
    for r, (k, v) in enumerate(METHOD, start=3):
        ws.cell(row=r, column=1, value=k).font = Font(bold=True)
        ws.cell(row=r, column=2, value=v).alignment = Alignment(wrap_text=True, vertical="top")
    ws.column_dimensions["A"].width = 24
    ws.column_dimensions["B"].width = 110
    page_fit(ws)
    wb.calculation.fullCalcOnLoad = True
    save(wb, path)
    return dict(sheets=wb.sheetnames, people=len(roster), al_rows=n_al, mc_rows=n_mc, notes=len(notes),
                layout=c_act, last_row=last)
