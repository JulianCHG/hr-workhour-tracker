"""Step 7-8 - independent check.

1. Recalculate every person's weekly hours straight from the input files with separate code
   (whole minutes, its own file reading - nothing imported from extract.py or compute.py).
2. Let LibreOffice calculate the report's formulas, then compare every number cell by cell.
3. Look for formula errors, and test that the Dashboard filters react.
"""
import datetime as dt
import os
import shutil
import subprocess
import tempfile
from pathlib import Path

from openpyxl import load_workbook

EPOCH = dt.datetime(2000, 1, 1)
ERRORS = ("#VALUE!", "#REF!", "#NAME?", "#DIV/0!", "#N/A", "#NUM!", "#NULL!", "Err:")


def _sheet(path):
    ws = load_workbook(path, data_only=True).worksheets[0]
    rows = [list(r) for r in ws.iter_rows(values_only=True)]
    col = {h: i for i, h in enumerate(rows[0]) if h is not None}
    return col, [r for r in rows[1:] if any(v is not None for v in r)]


def _mins(v):
    if v is None:
        return None
    if not isinstance(v, dt.datetime):
        v = dt.datetime.strptime(str(v)[:16], "%Y-%m-%d %H:%M")
    return int((v - EPOCH).total_seconds() // 60)


def _day(v):
    return v.date() if isinstance(v, dt.datetime) else (v if isinstance(v, dt.date) else
                                                        dt.date.fromisoformat(str(v)[:10]))


def independent(files, year, month):
    """Returns {id: {'Actual': {...}, 'Scheduled': {...}}, '_meta': {...}}."""
    nxt = dt.date(year + month // 12, month % 12 + 1, 1)
    days = [dt.date(year, month, 1) + dt.timedelta(d) for d in range((nxt - dt.date(year, month, 1)).days)]
    wk_of, w = {}, 0
    for d in days:
        if d.weekday() == 6 and d.day != 1:   # a new week starts every Sunday
            w += 1
        wk_of[d] = w
    nw = w + 1

    reg_c, reg = _sheet(files["decisions register"])
    never = {r[reg_c["Employee ID"]] for r in reg if r[reg_c["Decision"]] == "Never started"}
    lastday = {r[reg_c["Employee ID"]]: _day(r[reg_c["Value"]]) for r in reg if r[reg_c["Decision"]] == "Last day"}
    catfix = {r[reg_c["Employee ID"]]: r[reg_c["Value"]] for r in reg if r[reg_c["Decision"]] == "Category"}
    pc, pay = _sheet(files["payroll list"])
    cat = {r[pc["Employee ID"]]: r[pc["Category"]] for r in pay}

    ac, att = _sheet(files["attendance"])
    S = ["Sched AM In", "Sched AM Out", "Sched PM In", "Sched PM Out"]
    A = ["Actual AM In", "Actual AM Out", "Actual PM In", "Actual PM Out"]
    rows = []
    for r in att:
        pid, d = r[ac["Employee ID"]], _day(r[ac["Date"]])
        if pid in never or d not in wk_of or (pid in lastday and d > lastday[pid]):
            continue
        rows.append((pid, r[ac["Department"]], d, [_mins(r[ac[k]]) for k in S], [_mins(r[ac[k]]) for k in A]))

    oc, otr = _sheet(files["ot hours"])
    ot = {}
    for r in otr:
        for h, i in oc.items():
            if h in ("Employee ID", "Name") or not r[i]:
                continue
            d = _day(h)
            if d in wk_of:
                ot[(r[oc["Employee ID"]], d)] = round(float(r[i]) * 60)

    people = sorted({x[0] for x in rows})
    out = {p: {v: dict(work=[0] * nw, al=[0] * nw, mc=[0] * nw, ot=[0] * nw) for v in ("Actual", "Scheduled")}
           for p in people}
    meta = {p: dict(dept=None, category=catfix.get(p, cat.get(p, "IDL"))) for p in people}
    std, sched_days = {}, {}
    for pid, dept, d, s, a in rows:
        meta[pid]["dept"] = dept
        if s[0] is not None:
            std.setdefault(pid, []).append(s[3] - s[0] - 60)
            sched_days.setdefault(pid, set()).add(d)
    std = {p: max(set(v), key=v.count) if v else 480 for p, v in std.items()}

    leave_min = {}

    def spread(pid, start, end, total_min, key):
        if end - start <= 16 * 60:
            ds = [(EPOCH + dt.timedelta(minutes=start)).date()]
        else:
            d0, d1 = (EPOCH + dt.timedelta(minutes=start)).date(), (EPOCH + dt.timedelta(minutes=end)).date()
            span = [d0 + dt.timedelta(i) for i in range((d1 - d0).days + 1)]
            ds = [d for d in span if d in sched_days.get(pid, ())] or span
        for d in ds:
            if d in wk_of:
                for v in ("Actual", "Scheduled"):
                    out[pid][v][key][wk_of[d]] += total_min / len(ds)
                leave_min[(pid, d)] = leave_min.get((pid, d), 0) + total_min / len(ds)

    lc, lv = _sheet(files["annual leave"])
    for r in lv:
        pid = r[lc["Employee ID"]]
        if pid in out and str(r[lc["Status"]]).lower() == "approved":
            spread(pid, _mins(r[lc["Start"]]), _mins(r[lc["End"]]), float(r[lc["Days"]]) * std.get(pid, 480), "al")
    mcc, mc = _sheet(files["mc and other leave"])
    for r in mc:
        pid = r[mcc["Employee ID"]]
        if pid in out and str(r[mcc["Status"]]).lower() == "approved":
            s, e = _mins(r[mcc["Start"]]), _mins(r[mcc["End"]])
            tot = r[mcc["Total Hours"]]
            if tot:
                m = float(tot) * 60
            elif e - s <= 16 * 60:
                m = (e - s - 60) if e - s > 300 else (e - s)
            else:
                m = None
            if m is None:   # several days with no total: standard hours per scheduled day
                d0, d1 = (EPOCH + dt.timedelta(minutes=s)).date(), (EPOCH + dt.timedelta(minutes=e)).date()
                span = [d0 + dt.timedelta(i) for i in range((d1 - d0).days + 1)]
                m = len([d for d in span if d in sched_days.get(pid, ())] or span) * std.get(pid, 480)
            spread(pid, s, e, m, "mc")
    for (pid, d), m in ot.items():
        if pid in out:
            for v in ("Actual", "Scheduled"):
                out[pid][v]["ot"][wk_of[d]] += m

    for pid, dept, d, s, a in rows:
        for v in ("Actual", "Scheduled"):
            t = list(a)
            if v == "Scheduled":
                if s[0] is None:
                    continue
                t = [None if x is None else (max if k in (0, 2) else min)(x, s[k]) for k, x in enumerate(t)]
            am = t[0] is not None and t[1] is not None and t[1] > t[0]
            pm = t[2] is not None and t[3] is not None and t[3] > t[2]
            m, out_t = 0, None
            if am and pm:
                m, out_t = max(t[3] - t[0] - 60, 0), t[3]
            elif am:
                m, out_t = t[1] - t[0], t[1]
            elif pm:
                m, out_t = t[3] - t[2], t[3]
            o = ot.get((pid, d), 0)
            if o and m and (s[3] is None or (out_t is not None and out_t > s[3]) or 2 * o >= m):
                m = max(0, m - o)
            if leave_min.get((pid, d), 0) >= std.get(pid, 480):
                m = 0
            out[pid][v]["work"][wk_of[d]] += int(m // 15 + (1 if m % 15 >= 7.5 else 0)) * 15
    for pid in out:
        for v in out[pid]:
            for k in out[pid][v]:
                out[pid][v][k] = [round(x / 60, 2) for x in out[pid][v][k]]
            comb = [sum(out[pid][v][k][i] for k in ("work", "al", "mc", "ot")) for i in range(nw)]
            out[pid][v]["comb"] = comb
            out[pid][v]["peak"] = max(comb)
            out[pid][v]["flag"] = "Over 60" if max(comb) > 60 else ("55-60" if max(comb) >= 55 else "")
    return out, meta, nw


def find_soffice():
    for name in (os.environ.get("LIBREOFFICE"), "soffice", "libreoffice"):
        if name and (shutil.which(name) or Path(name).exists()):
            return shutil.which(name) or name
    return None


def recalc(path, workdir, soffice):
    """Open the file in LibreOffice, let it calculate, save a copy with the results."""
    out = Path(workdir) / "recalc"
    out.mkdir(exist_ok=True)
    profile = Path(workdir) / "lo-profile"
    subprocess.run([soffice, f"-env:UserInstallation=file://{profile.as_posix()}" if os.name != "nt"
                    else f"-env:UserInstallation=file:///{profile.as_posix()}",
                    "--headless", "--calc", "--convert-to", "xlsx", "--outdir", str(out), str(path)],
                   check=True, capture_output=True, timeout=180)
    return out / Path(path).name


def _close(a, b):
    try:
        return abs(float(a or 0) - float(b or 0)) < 0.005
    except (TypeError, ValueError):
        return (a or "") == (b or "")


def check(report, files, year, month, layout, last_row):
    exp, meta, nw = independent(files, year, month)
    res = dict(cells=0, mismatches=[], formula_errors=0, filter_test="not run", formulas="checked")
    soffice = find_soffice()
    with tempfile.TemporaryDirectory() as tmp:
        if soffice:
            calc = recalc(report, tmp, soffice)
        else:
            calc, res["formulas"] = report, "SKIPPED - LibreOffice not found (static cells only)"
        wb = load_workbook(calc, data_only=True)
        for ws in wb.worksheets:
            for row in ws.iter_rows(values_only=True):
                res["formula_errors"] += sum(1 for v in row if isinstance(v, str) and v.startswith(ERRORS))
        c = layout
        for view in ("Actual", "Scheduled"):
            ws = wb[f"General ({view})"]
            seen = set()
            for r in range(2, last_row + 1):
                pid = ws.cell(row=r, column=1).value
                seen.add(pid)
                if pid not in exp:
                    res["mismatches"].append(f"{view}: {pid} is not in the independent roster")
                    continue
                e = exp[pid][view]
                pairs = [(ws.cell(row=r, column=4).value, meta[pid]["category"], "Category")]
                for key in ("work", "al", "mc", "ot"):
                    for i in range(nw):
                        pairs.append((ws.cell(row=r, column=c[key] + i).value, e[key][i], f"{key} week {i + 1}"))
                    if soffice:
                        pairs.append((ws.cell(row=r, column=c[key + "_total"]).value, sum(e[key]), f"{key} total"))
                if soffice:
                    for i in range(nw):
                        pairs.append((ws.cell(row=r, column=c["comb"] + i).value, e["comb"][i], f"combined week {i + 1}"))
                    pairs.append((ws.cell(row=r, column=c["peak"]).value, e["peak"], "peak"))
                    pairs.append((ws.cell(row=r, column=c["flag"]).value, e["flag"], "flag"))
                for got, want, what in pairs:
                    res["cells"] += 1
                    if not _close(got, want):
                        res["mismatches"].append(f"{view} {pid} {what}: report {got} vs check {want}")
            for pid in set(exp) - seen:
                res["mismatches"].append(f"{view}: {pid} missing from the report")
        if soffice:
            dash = wb["Dashboard"]
            want = [len(exp), sum(sum(x["Actual"]["work"]) for x in exp.values()),
                    sum(sum(x["Actual"]["al"]) for x in exp.values()),
                    sum(sum(x["Actual"]["mc"]) for x in exp.values()),
                    sum(sum(x["Actual"]["ot"]) for x in exp.values()),
                    sum(1 for x in exp.values() if x["Actual"]["peak"] > 60),
                    sum(1 for x in exp.values() if 55 <= x["Actual"]["peak"] <= 60)]
            for i, wv in enumerate(want):
                res["cells"] += 1
                got = dash.cell(row=8, column=2 + i).value
                if not _close(got, wv):
                    res["mismatches"].append(f"Dashboard tile {dash.cell(row=7, column=2 + i).value}: {got} vs {wv}")
            # filter test: Production + DL
            t = load_workbook(report)
            t["Dashboard"]["C4"], t["Dashboard"]["C5"] = "Production", "DL"
            fpath = Path(tmp) / "filter" / Path(report).name
            fpath.parent.mkdir()
            t.save(fpath)
            fw = load_workbook(recalc(fpath, tmp, soffice), data_only=True)["Dashboard"]
            sel = [p for p in exp if meta[p]["dept"] == "Production" and meta[p]["category"] == "DL"]
            fw_want = [len(sel), sum(sum(exp[p]["Actual"]["ot"]) for p in sel),
                       sum(1 for p in sel if exp[p]["Actual"]["peak"] > 60)]
            fw_got = [fw["B8"].value, fw["F8"].value, fw["G8"].value]
            ok = all(_close(a, b) for a, b in zip(fw_got, fw_want))
            res["filter_test"] = ("PASS" if ok else "FAIL") + \
                f" (Production + DL: {fw_got[0]} people, {fw_got[1]:.2f} OT h, {fw_got[2]} over 60)"
            res["filter_ok"] = ok
    res["passed"] = not res["mismatches"] and res["formula_errors"] == 0 and res.get("filter_ok", True)
    res["expected"] = exp
    return res
