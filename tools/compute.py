"""Step 2 - weekly Work / Annual leave / MC-other leave / OT hours per person.

Rules (see the Methodology sheet for the plain-English version):
* Weeks run Sunday to Saturday inside the month.
* Work = first clock-in to last clock-out minus 1 h lunch when both halves of the day
  (AM and PM) are complete. If only one half is complete, that half counts, no lunch.
  Rounded to the nearest 0.25 h.
* OT comes only from the OT file. If the OT is already inside the clocked time (clock-out
  later than scheduled, or OT at least half of the clocked time) it is taken out of Work,
  so nothing is counted twice.
* "Scheduled" view: clock times are clipped to the scheduled window first.
* Leave hours are spread evenly over the scheduled days the request covers.
  Annual leave = days x the person's standard daily hours. MC/other leave = the file's
  total hours. Rejected requests are ignored.
"""
import datetime as dt
import math
from collections import Counter

from extract import note


def weeks(year, month):
    first = dt.date(year, month, 1)
    last = dt.date(year + month // 12, month % 12 + 1, 1) - dt.timedelta(days=1)
    out, start = [], first
    while start <= last:
        end = min(start + dt.timedelta(days=(5 - start.weekday()) % 7), last)  # Saturday
        label = f"Wk{len(out) + 1} {start.day}-{end.day} {end:%b}" if start != end else f"Wk{len(out) + 1} {end.day} {end:%b}"
        out.append((label, start, end))
        start = end + dt.timedelta(days=1)
    return out


def week_index(wks, d):
    for i, (_, s, e) in enumerate(wks):
        if s <= d <= e:
            return i
    return None


def q(x):
    return math.floor(x * 4 + 0.5) / 4


def hours(a, b):
    return (b - a).total_seconds() / 3600


def day_work(s, a, view):
    ai, ao, pi, po = a
    if view == "Scheduled":
        if s[0] is None:
            return 0.0, None
        ai = max(ai, s[0]) if ai else None
        ao = min(ao, s[1]) if ao else None
        pi = max(pi, s[2]) if pi else None
        po = min(po, s[3]) if po else None
    am = ai is not None and ao is not None and ao > ai
    pm = pi is not None and po is not None and po > pi
    if am and pm:
        return max(hours(ai, po) - 1, 0), po
    if am:
        return hours(ai, ao), ao
    if pm:
        return hours(pi, po), po
    return 0.0, None


def standard_hours(rows):
    spans = [round(hours(r["s"][0], r["s"][3]) - 1, 2) for r in rows if r["s"][0] and r["s"][3]]
    return Counter(spans).most_common(1)[0][0] if spans else 8.0


def leave_dates(start, end, scheduled):
    if end - start <= dt.timedelta(hours=16):   # one shift, also a night shift crossing midnight
        return [start.date()]
    span = [start.date() + dt.timedelta(days=i) for i in range((end.date() - start.date()).days + 1)]
    return [d for d in span if d in scheduled] or span


def compute(data, roster, year, month):
    wks = weeks(year, month)
    n = len(wks)
    ids = {p["id"]: p for p in roster}
    rows_by = {}
    for r in data["attendance"]:
        rows_by.setdefault(r["id"], []).append(r)
    std = {pid: standard_hours(rows_by.get(pid, [])) for pid in ids}
    notes, leave_rows = [], []
    leave_day = {}  # (id, date) -> leave hours that day

    def blank():
        return dict(work=[0.0] * n, al=[0.0] * n, mc=[0.0] * n, ot=[0.0] * n)

    res = {v: {pid: blank() for pid in ids} for v in ("Actual", "Scheduled")}

    for kind, key in (("al", "Annual leave"), ("mc", "MC/other leave")):
        for r in data[kind]:
            row = dict(kind=key, src=r, per_week=[0.0] * n, counted=0.0, reason="")
            leave_rows.append(row)
            if r["id"] not in ids:
                row["reason"] = "Not on the roster - ignored"
                continue
            if r["status"].lower() != "approved":
                row["reason"] = f"{r['status']} - ignored"
                continue
            sched = {x["date"] for x in rows_by.get(r["id"], []) if x["s"][0]}
            ds = leave_dates(r["start"], r["end"], sched)
            if kind == "al":
                total = r["days"] * std[r["id"]]
            elif r["hours"]:
                total = r["hours"]
            else:
                span = hours(r["start"], r["end"])
                total = (span - 1 if span > 5 else span) if len(ds) == 1 else len(ds) * std[r["id"]]
                row["reason"] = "Total hours missing - worked out from start/end time"
                note(notes, "Leave", r["id"], r["name"], r["start"].date(),
                     f"{r['req']}: total hours blank, used {total:g} h from start/end time")
            for d in ds:
                i = week_index(wks, d)
                if i is None:
                    continue
                share = total / len(ds)
                row["per_week"][i] += share
                row["counted"] += share
                leave_day[(r["id"], d)] = leave_day.get((r["id"], d), 0) + share
                for v in res:
                    res[v][r["id"]]["al" if kind == "al" else "mc"][i] += share

    for (pid, d), h in data["ot"].items():
        i = week_index(wks, d)
        if pid in ids and i is not None:
            for v in res:
                res[v][pid]["ot"][i] += h

    for pid, rows in rows_by.items():
        for r in rows:
            i = week_index(wks, r["date"])
            a = r["a"]
            if r["s"][0] and not any(a) and (pid, r["date"]) not in leave_day:
                note(notes, "No clock, no leave", pid, r["name"], r["date"],
                     "Scheduled day with no clock times and no leave", decision=True)
            elif any(a) and not all(a):
                halves = [n_ for n_, ok in (("AM", a[0] and a[1]), ("PM", a[2] and a[3])) if ok]
                if not (pid, r["date"]) in leave_day:
                    note(notes, "Missing punch", pid, r["name"], r["date"],
                         f"Missing clock time - counted the complete half only ({', '.join(halves) or 'none'})",
                         decision=True)
            for v in res:
                h, last_out = day_work(r["s"], a, v)
                ot = data["ot"].get((pid, r["date"]), 0)
                if ot and h:
                    later = r["s"][3] is None or (last_out is not None and last_out > r["s"][3])
                    if later or ot >= 0.5 * h:
                        h = max(0.0, h - ot)
                if leave_day.get((pid, r["date"]), 0) >= std[pid] and h:
                    if v == "Actual":
                        note(notes, "Leave and clock", pid, r["name"], r["date"],
                             "Full-day leave and clock times on the same day - counted as leave")
                    h = 0.0
                res[v][pid]["work"][i] += q(h)
    for v in res:
        for pid in res[v]:
            for k in res[v][pid]:
                res[v][pid][k] = [round(x, 2) for x in res[v][pid][k]]
    for row in leave_rows:
        row["per_week"] = [round(x, 2) for x in row["per_week"]]
        row["counted"] = round(row["counted"], 2)
    return wks, res, leave_rows, notes, std
