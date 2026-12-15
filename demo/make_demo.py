"""Make the fictional input files for one month (Northwind Assembly, March 2026).

Everything here is invented: 40 people (Employee A ... , IDs E001 ...), five departments,
a fixed random seed so every run gives the same files.

    python demo/make_demo.py            -> sample-data/March 2026/
"""
import datetime as dt
import random
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT / "tools"))
from xlsx_util import header, new_workbook, save  # noqa: E402

YEAR, MONTH = 2026, 3
OUT = ROOT / "sample-data" / "March 2026"
rng = random.Random(20260301)

DEPTS = [("Production", 16), ("Quality", 7), ("Warehouse", 8), ("Engineering", 5), ("HR", 4)]


def letters(i):
    s, i = "", i + 1
    while i:
        i, r = divmod(i - 1, 26)
        s = chr(65 + r) + s
    return s


people = []
n = 0
for dept, count in DEPTS:
    for k in range(count):
        n += 1
        if dept in ("Engineering", "HR"):
            cat = "IDL"
        elif dept == "Quality":
            cat = "DL" if k < 4 else "IDL"
        else:
            cat = "IDL" if k == 0 else "DL"  # first person in the team = supervisor
        night = (dept in ("Production", "Warehouse") and k % 3 == 2) or (dept == "Quality" and k == 1)
        people.append(dict(id=f"E{n:03d}", name=f"Employee {letters(n - 1)}", dept=dept, cat=cat,
                           shift="Night" if night else "Day"))
P = {p["id"]: p for p in people}

# Story cases
RED, ORANGE = "E002", "E025"          # a week over 60 h / a week of 55-60 h
LEAVER, LEAVER_DAY = "E014", dt.date(2026, 3, 20)
JOINER, JOIN_DAY = "E031", dt.date(2026, 3, 16)
NOT_ON_PAYROLL = "E036"
CATEGORY_CHANGE = "E004"
NEVER_STARTED = dict(id="E041", name="Employee AO", dept="Production", cat="DL")
NO_SHOW = ("E009", dt.date(2026, 3, 11))

D = lambda d: dt.date(YEAR, MONTH, d)  # noqa: E731
T = lambda d, h, m=0: dt.datetime(d.year, d.month, d.day) + dt.timedelta(hours=h, minutes=m)  # noqa: E731

al = [  # request, id, start, end, days, status
    ("AL001", "E010", T(D(4), 8), T(D(4), 12), 0.5, "Approved"),     # half day (morning)
    ("AL002", "E013", T(D(12), 8), T(D(16), 17, 30), 3, "Approved"),  # Thu-Mon, crosses a week
    ("AL003", "E016", T(D(25), 8), T(D(25), 17, 30), 1, "Rejected"),
    ("AL004", "E020", T(D(26), 8), T(D(27), 17, 30), 2, "Approved"),
    ("AL005", "E006", T(D(18), 20), T(D(19), 5, 30), 1, "Approved"),  # night shift
]
mc = [  # request, id, type, start, end, total hours, status
    ("MC001", "E008", "Medical", T(D(10), 8), T(D(10), 17, 30), 8.5, "Approved"),
    ("MC002", "E018", "Medical", T(D(24), 20), T(D(25), 5, 30), 8.5, "Approved"),  # night shift
    ("MC003", "E027", "Childcare", T(D(30), 8), T(D(31), 17, 30), 17, "Approved"),
    ("MC004", "E033", "Medical", T(D(6), 8), T(D(6), 17, 30), None, "Approved"),   # total missing
    ("MC005", "E011", "Compassionate", T(D(2), 8), T(D(3), 17, 30), 17, "Rejected"),
]
leave_days = set()
for r in al:
    if r[5] == "Approved":
        d = r[2].date()
        while d <= r[3].date():
            if (r[3] - r[2]) > dt.timedelta(hours=16) or d == r[2].date():
                leave_days.add((r[1], d))
            d += dt.timedelta(days=1)
for r in mc:
    if r[6] == "Approved":
        d = r[3].date()
        while d <= r[4].date():
            if (r[4] - r[3]) > dt.timedelta(hours=16) or d == r[3].date():
                leave_days.add((r[1], d))
            d += dt.timedelta(days=1)

days = [D(d) for d in range(1, 32)]
weekdays = [d for d in days if d.weekday() < 5]
ot = {}
att = []


def sched(p, d):
    if p["shift"] == "Day":
        return T(d, 8), T(d, 12), T(d, 13), T(d, 17, 30)
    return T(d, 20), T(d, 24), T(d, 25), T(d, 29, 30)


# random OT for production / warehouse operators (at most 2 days a week)
for p in people:
    if p["dept"] in ("Production", "Warehouse") and p["cat"] == "DL" and p["id"] not in (RED, ORANGE):
        per_week = {}
        for d in weekdays:
            wk = (d.day + 0) // 7
            if (p["id"] == JOINER and d < JOIN_DAY) or (p["id"] == LEAVER and d > LEAVER_DAY):
                continue
            if rng.random() < 0.2 and per_week.get(wk, 0) < 2:
                per_week[wk] = per_week.get(wk, 0) + 1
                ot[(p["id"], d)] = rng.choice([1.0, 1.5, 2.0])
for d in range(9, 14):
    ot[(RED, D(d))] = 3.0
for d in range(16, 21):
    ot[(ORANGE, D(d))] = 2.0
ot[(RED, D(14))] = 8.0      # Saturday worked as OT
ot[(ORANGE, D(21))] = 5.0   # Saturday worked as OT

candidates = [(p["id"], d) for p in people for d in weekdays
              if p["shift"] == "Day" and (p["id"], d) not in leave_days and (p["id"], d) not in ot
              and p["id"] not in (LEAVER, JOINER)]
picks = rng.sample(candidates, 10)
missing_pm, missing_am, late, early = picks[:3], picks[3:4], picks[4:8], picks[8:10]

for p in people:
    for d in weekdays:
        if p["id"] == JOINER and d < JOIN_DAY:
            continue
        s_ai, s_ao, s_pi, s_po = sched(p, d)
        key = (p["id"], d)
        a = [None, None, None, None]
        worked = key not in leave_days and key != NO_SHOW and not (p["id"] == LEAVER and d > LEAVER_DAY)
        half_am_leave = p["id"] == "E010" and d == D(4)
        if worked or half_am_leave:
            a = [s_ai + dt.timedelta(minutes=rng.randint(-10, 4)),
                 s_ao + dt.timedelta(minutes=rng.randint(0, 6)),
                 s_pi - dt.timedelta(minutes=rng.randint(0, 6)),
                 s_po + dt.timedelta(minutes=rng.randint(0, 12))]
            if key in ot:
                a[3] = s_po + dt.timedelta(hours=ot[key], minutes=rng.randint(0, 10))
            if key in late:
                a[0] = s_ai + dt.timedelta(minutes=rng.randint(35, 55))
            if key in early:
                a[3] = s_po - dt.timedelta(minutes=rng.randint(60, 90))
            if key in missing_pm:
                a[3] = None
            if key in missing_am:
                a[0] = None
            if half_am_leave:
                a[0] = a[1] = None
        att.append([p["id"], p["name"], p["dept"], d, p["shift"], s_ai, s_ao, s_pi, s_po, *a])

# off days worked as OT (no schedule)
att.append([RED, P[RED]["name"], P[RED]["dept"], D(14), "Off", None, None, None, None,
            T(D(14), 7, 56), T(D(14), 12, 2), T(D(14), 12, 58), T(D(14), 17, 4)])
att.append([ORANGE, P[ORANGE]["name"], P[ORANGE]["dept"], D(21), "Off", None, None, None, None,
            T(D(21), 7, 58), T(D(21), 12, 1), T(D(21), 12, 59), T(D(21), 14, 3)])
att.sort(key=lambda r: (r[0], r[3]))

OUT.mkdir(parents=True, exist_ok=True)
TIME_FMT = "yyyy-mm-dd hh:mm"


def write(name, heads, rows, date_cols=(), time_cols=(), widths=None):
    wb = new_workbook()
    ws = wb.active
    ws.title = "Data"
    header(ws, 1, heads)
    for r in rows:
        ws.append(list(r))
    for col in date_cols:
        for c in ws.iter_rows(min_row=2, min_col=col, max_col=col):
            c[0].number_format = "yyyy-mm-dd"
    for col in time_cols:
        for c in ws.iter_rows(min_row=2, min_col=col, max_col=col):
            c[0].number_format = TIME_FMT
    for i in range(1, len(heads) + 1):
        ws.column_dimensions[ws.cell(row=1, column=i).column_letter].width = (widths or {}).get(i, 16)
    ws.freeze_panes = "A2"
    save(wb, OUT / name)
    return len(rows)


counts = {}
counts["attendance"] = write(
    "Attendance Mar 2026.xlsx",
    ["Employee ID", "Name", "Department", "Date", "Shift", "Sched AM In", "Sched AM Out", "Sched PM In",
     "Sched PM Out", "Actual AM In", "Actual AM Out", "Actual PM In", "Actual PM Out"],
    att, date_cols=[4], time_cols=range(6, 14))
counts["annual leave"] = write(
    "Annual leave Mar 2026.xlsx",
    ["Request ID", "Employee ID", "Name", "Start", "End", "Days", "Status"],
    [(r[0], r[1], P[r[1]]["name"], r[2], r[3], r[4], r[5]) for r in al], time_cols=[4, 5])
counts["mc and other leave"] = write(
    "MC and other leave Mar 2026.xlsx",
    ["Request ID", "Employee ID", "Name", "Leave Type", "Start", "End", "Total Hours", "Status"],
    [(r[0], r[1], P[r[1]]["name"], r[2], r[3], r[4], r[5], r[6]) for r in mc], time_cols=[5, 6])
ot_people = sorted({k[0] for k in ot})
counts["ot hours"] = write(
    "OT hours Mar 2026.xlsx",
    ["Employee ID", "Name"] + [d.strftime("%Y-%m-%d") for d in days],
    [[i, P[i]["name"]] + [ot.get((i, d)) for d in days] for i in ot_people],
    widths={1: 12, 2: 16, **{c: 11 for c in range(3, 34)}})
payroll = [(p["id"], p["name"], p["dept"], p["cat"]) for p in people if p["id"] != NOT_ON_PAYROLL]
payroll.append((NEVER_STARTED["id"], NEVER_STARTED["name"], NEVER_STARTED["dept"], NEVER_STARTED["cat"]))
counts["payroll list"] = write("Payroll list Mar 2026.xlsx",
                               ["Employee ID", "Name", "Department", "Category"], payroll)
counts["decisions register"] = write(
    "Decisions register.xlsx",
    ["Employee ID", "Name", "Decision", "Value", "Note", "Confirmed on"],
    [(LEAVER, P[LEAVER]["name"], "Last day", LEAVER_DAY, "Resigned", D(23)),
     (NEVER_STARTED["id"], NEVER_STARTED["name"], "Never started", None, "Offer withdrawn", D(2)),
     (CATEGORY_CHANGE, P[CATEGORY_CHANGE]["name"], "Category", "IDL", "Acting supervisor", D(1))],
    date_cols=[4, 6])
for k, v in counts.items():
    print(f"{k:20s} {v:4d} rows")
print("Written to", OUT)
