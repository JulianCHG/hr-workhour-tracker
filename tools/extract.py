"""Step 1 - read the month's files, check they belong to the month, build the roster.

The roster is everyone in the attendance file. The decisions register wins over the
payroll list (category, last day, never started).
"""
import datetime as dt

from xlsx_util import as_date, as_dt, read_table

SOURCES = {  # key -> words that must appear in the file name
    "attendance": ["attendance"],
    "annual leave": ["annual leave"],
    "mc and other leave": ["mc"],
    "ot hours": ["ot hours"],
    "payroll list": ["payroll"],
    "decisions register": ["register"],
}


def find_files(folder):
    found = {}
    files = [f for f in folder.iterdir() if f.suffix.lower() == ".xlsx" and not f.name.startswith("~$")]
    for key, words in SOURCES.items():
        hits = [f for f in files if all(w in f.name.lower() for w in words)]
        if len(hits) == 1:
            found[key] = hits[0]
        elif len(hits) > 1:
            raise SystemExit(f"More than one '{key}' file in {folder.name}: {[h.name for h in hits]}")
    missing = [k for k in SOURCES if k not in found]
    if missing:
        raise SystemExit(f"Missing input file(s) in {folder.name}: {', '.join(missing)}")
    return found


def in_month(d, year, month):
    return d is not None and d.year == year and d.month == month


def load(files, year, month):
    """Read every source. Rows dated outside the month are dropped and counted."""
    data, checks = {}, []

    def check(key, rows, dates):
        inside = sum(1 for d in dates if in_month(d, year, month))
        outside = len(dates) - inside
        if dates and inside < len(dates) / 2:
            raise SystemExit(f"'{files[key].name}' does not look like {year}-{month:02d}: "
                             f"only {inside} of {len(dates)} dates are in that month. Stopped.")
        checks.append(dict(source=key, file=files[key].name, rows=rows,
                           month_check="n/a (no dates)" if not dates else
                           ("PASS" if outside == 0 else f"CHECK - {outside} row(s) outside the month ignored"),
                           result="PASS" if outside == 0 else "CHECK"))

    _, rows = read_table(files["attendance"])
    att = []
    for r in rows:
        att.append(dict(id=str(r["Employee ID"]).strip(), name=r["Name"], dept=r["Department"],
                        date=as_date(r["Date"]), shift=r["Shift"],
                        s=[as_dt(r[c]) for c in ("Sched AM In", "Sched AM Out", "Sched PM In", "Sched PM Out")],
                        a=[as_dt(r[c]) for c in ("Actual AM In", "Actual AM Out", "Actual PM In", "Actual PM Out")]))
    check("attendance", len(att), [r["date"] for r in att])
    data["attendance"] = [r for r in att if in_month(r["date"], year, month)]

    _, rows = read_table(files["annual leave"])
    data["al"] = [dict(req=r["Request ID"], id=str(r["Employee ID"]).strip(), name=r["Name"],
                       start=as_dt(r["Start"]), end=as_dt(r["End"]), days=float(r["Days"] or 0),
                       status=str(r["Status"]).strip()) for r in rows]
    check("annual leave", len(data["al"]), [r["start"].date() for r in data["al"]])

    _, rows = read_table(files["mc and other leave"])
    data["mc"] = [dict(req=r["Request ID"], id=str(r["Employee ID"]).strip(), name=r["Name"],
                       type=r["Leave Type"], start=as_dt(r["Start"]), end=as_dt(r["End"]),
                       hours=None if r["Total Hours"] in (None, "", 0) else float(r["Total Hours"]),
                       status=str(r["Status"]).strip()) for r in rows]
    check("mc and other leave", len(data["mc"]), [r["start"].date() for r in data["mc"]])

    head, rows = read_table(files["ot hours"])
    date_cols = [(h, as_date(h)) for h in head[2:] if h]
    data["ot"] = {}
    for r in rows:
        for h, d in date_cols:
            v = r.get(h)
            if v not in (None, "") and float(v) > 0 and in_month(d, year, month):
                data["ot"][(str(r["Employee ID"]).strip(), d)] = float(v)
    check("ot hours", len(rows), [d for _, d in date_cols])

    _, rows = read_table(files["payroll list"])
    data["payroll"] = {str(r["Employee ID"]).strip(): dict(name=r["Name"], dept=r["Department"],
                                                           category=str(r["Category"]).strip()) for r in rows}
    check("payroll list", len(rows), [])

    _, rows = read_table(files["decisions register"])
    data["register"] = [dict(id=str(r["Employee ID"]).strip(), name=r["Name"], decision=str(r["Decision"]).strip(),
                             value=r["Value"], note=r.get("Note")) for r in rows]
    check("decisions register", len(rows), [])
    return data, checks


def note(notes, kind, pid, name, date, detail, decision=False):
    notes.append(dict(kind=kind, id=pid, name=name, date=date, detail=detail, decision=decision))


def build_roster(data, year, month):
    """Roster = everyone in the attendance file, with category and status."""
    notes = []
    first = dt.date(year, month, 1)
    last = (dt.date(year + month // 12, month % 12 + 1, 1) - dt.timedelta(days=1))
    reg = {}
    for r in data["register"]:
        reg.setdefault(r["id"], []).append(r)

    people = {}
    for r in data["attendance"]:
        p = people.setdefault(r["id"], dict(id=r["id"], name=r["name"], dept=r["dept"], dates=[]))
        p["dates"].append(r["date"])

    for pid, rows in reg.items():
        for r in rows:
            if r["decision"] == "Never started":
                note(notes, "Register", pid, r["name"], None, "Never started - left out of the report")
                people.pop(pid, None)

    first_day = min((r["date"] for r in data["attendance"]), default=first)  # first working day in the file
    roster = []
    for pid in sorted(people):
        p = people[pid]
        pay = data["payroll"].get(pid)
        if pay:
            cat = pay["category"]
        else:
            cat = "IDL"
            note(notes, "Not on payroll list", pid, p["name"], None,
                 "Not on the payroll list - shown as IDL until confirmed", decision=True)
        last_day = None
        for r in reg.get(pid, []):
            if r["decision"] == "Category":
                note(notes, "Register", pid, p["name"], None, f"Category {cat} -> {r['value']} ({r['note']})")
                cat = str(r["value"]).strip()
            elif r["decision"] == "Last day":
                last_day = as_date(r["value"])
                note(notes, "Register", pid, p["name"], last_day, f"Last day {last_day:%d %b} ({r['note']})")
        start = min(p["dates"])
        status = []
        if start > first_day:
            status.append(f"Joined {start:%d %b}")
        if last_day and last_day < last:
            status.append(f"Left {last_day:%d %b}")
        roster.append(dict(id=pid, name=p["name"], dept=p["dept"], category=cat,
                           status=", ".join(status) or "Full month", last_day=last_day))
    for pid in sorted(set(data["payroll"]) - set(people) - {r["id"] for r in data["register"]
                                                            if r["decision"] == "Never started"}):
        note(notes, "On payroll, no attendance", pid, data["payroll"][pid]["name"], None,
             "On the payroll list but not in the attendance file", decision=True)
    keep = {r["id"]: r for r in roster}
    data["attendance"] = [r for r in data["attendance"] if r["id"] in keep and
                          not (keep[r["id"]]["last_day"] and r["date"] > keep[r["id"]]["last_day"])]
    return roster, notes
