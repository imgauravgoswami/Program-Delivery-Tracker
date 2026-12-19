"""Test suite for the Program Delivery Tracker workbook.

1. Formula health: LibreOffice recalculation must report 0 errors.
2. Independent check: every learner metric, stage and risk flag, every calendar status and
   every dashboard KPI is recomputed in plain Python from data/cohort_data.json and compared
   with the values the spreadsheet formulas produce.
3. What-if scenarios: inputs are changed in a copy of the workbook, it is recalculated, and
   the flags must react correctly.

Writes results to output/test_results.json and exports sheet values for the Apps Script test.
Usage: python3 tests/verify_tracker.py
"""
import json
import shutil
import subprocess
import sys
from datetime import date, timedelta
from pathlib import Path

from openpyxl import load_workbook

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT / "src"))
import build_tracker  # noqa: E402

RECALC = Path("/Users/gauravgoswami/Library/Application Support/Claude/local-agent-mode-sessions/skills-plugin/"
              "c9c3dc0e-fa00-4e2e-a486-6d43b3f3d054/48a8eac2-4d08-4978-b02b-3f38c997ac7a/skills/xlsx/scripts/recalc.py")
WB_PATH = ROOT / "output" / "Program_Delivery_Tracker.xlsx"
SCRATCH = ROOT / "output" / "_scenarios"
TOL = 1e-9

results = []


def check(test_id, name, expected, actual, ok=None):
    if ok is None:
        if isinstance(expected, float) or isinstance(actual, float):
            ok = actual is not None and abs(float(expected) - float(actual)) < 1e-6
        else:
            ok = expected == actual
    results.append({"id": test_id, "test": name, "expected": expected, "actual": actual, "pass": bool(ok)})
    return ok


def recalc(path):
    out = subprocess.run([sys.executable, str(RECALC), str(path), "120"], capture_output=True, text=True)
    return json.loads(out.stdout)


def d(s):
    return date.fromisoformat(s) if s else None


# ---------------------------------------------------------------- independent model (plain Python)
def model(data):
    P = data["program"]
    as_of, start = d(P["as_of_date"]), d(P["start_date"])
    end = start + timedelta(days=P["weeks"] * 7 - 1)
    thr, lim, lead, tol = P["attendance_threshold"], P["missed_assignment_limit"], P["faculty_confirm_lead_days"], P["slip_tolerance_days"]
    cal = {}
    for e in data["calendar"]:
        pl, ac = d(e["planned"]), d(e["actual"])
        if ac:
            status = "Slipped" if (ac - pl).days > tol else "On Time"
        else:
            status = "Overdue" if pl <= as_of else "Upcoming"
        flag = ""
        if status == "Overdue":
            flag = "Reschedule needed"
        elif status == "Upcoming" and e["faculty_confirmed"] != "Yes" and (pl - as_of).days <= lead:
            flag = "Faculty unconfirmed"
        cal[e["id"]] = {"status": status, "flag": flag, "type": e["type"], "week": e["week"], "planned": pl}
    due_ids = [e["id"] for e in data["calendar"] if e["type"] == "Assignment Due" and d(e["planned"]) <= as_of]
    learners = {}
    for l in data["learners"]:
        vals = list(l["attendance"].values())
        att_p, held = vals.count("P"), vals.count("P") + vals.count("A")
        pct = att_p / held if held else 0
        subs = [v for v in l["submissions"].values() if isinstance(v, (int, float))]
        due = len(due_ids)
        missed = due - len(subs)
        dropped, onboarded = l["status_override"] == "Dropped", l["onboarded"] == "Yes"
        at_risk = (not dropped and onboarded) and (pct < thr or missed >= lim)
        if dropped:
            stage = "Dropped"
        elif not onboarded:
            stage = "Enrolled (not onboarded)"
        elif at_risk:
            stage = "At-Risk"
        elif as_of >= end and pct >= thr and missed < lim:
            stage = "Certified"
        else:
            stage = "Active"
        learners[l["id"]] = {"attended": att_p, "held": held, "pct": pct, "due": due, "submitted": len(subs),
                             "missed": missed, "at_risk": "Yes" if at_risk else "No", "stage": stage,
                             "onboarded": onboarded, "dropped": dropped}
    L = list(learners.values())
    elig = [x for x in L if x["onboarded"] and not x["dropped"]]
    st = [c["status"] for c in cal.values()]
    conducted = st.count("On Time") + st.count("Slipped")
    open_issues = [r for r in data["risk_log"] if r["status"] == "Open"]
    n = len(L)
    k = {
        "Total enrolled learners": n,
        "Onboarding completion": sum(x["onboarded"] for x in L) / n,
        "Active (on track)": sum(x["stage"] == "Active" for x in L),
        "At-Risk learners": sum(x["stage"] == "At-Risk" for x in L),
        "Not onboarded": sum(x["stage"] == "Enrolled (not onboarded)" for x in L),
        "Dropped": sum(x["stage"] == "Dropped" for x in L),
        "Certified": sum(x["stage"] == "Certified" for x in L),
        "Avg attendance (onboarded, not dropped)": sum(x["pct"] for x in elig) / len(elig),
        "Assignment submission rate": sum(x["submitted"] for x in elig) / sum(x["due"] for x in elig),
        "Sessions conducted (all event types)": conducted,
        "Calendar adherence (on time)": st.count("On Time") / (conducted + st.count("Overdue")),
        "Slipped sessions": st.count("Slipped"),
        "Overdue sessions": st.count("Overdue"),
        "Faculty unconfirmed (lead window)": sum(c["flag"] == "Faculty unconfirmed" for c in cal.values()),
        "Open issues (Risk Log)": len(open_issues),
        "Open issues escalated to Delivery Head": sum(r["escalated"] == "Yes" for r in open_issues),
        "Program week (as of)": max(1, min(P["weeks"], (as_of - start).days // 7 + 1)),
    }
    at_risk_n = k["At-Risk learners"]
    if k["Overdue sessions"] > 0 or at_risk_n / n > 0.15:
        rag = "Red"
    elif k["Slipped sessions"] > 0 or k["Faculty unconfirmed (lead window)"] > 0 or at_risk_n > 0:
        rag = "Amber"
    else:
        rag = "Green"
    k["Overall delivery status (RAG)"] = rag
    return {"cal": cal, "learners": learners, "kpis": k}


# ---------------------------------------------------------------- read workbook values
def read_values(path):
    wb = load_workbook(path, data_only=True)
    lr = wb["Learners"]
    learners = {}
    for r in range(2, lr.max_row + 1):
        lid = lr[f"A{r}"].value
        if not lid:
            continue
        learners[lid] = {"attended": lr[f"H{r}"].value, "held": lr[f"I{r}"].value, "pct": lr[f"J{r}"].value,
                         "due": lr[f"K{r}"].value, "submitted": lr[f"L{r}"].value, "missed": lr[f"M{r}"].value,
                         "at_risk": lr[f"O{r}"].value, "stage": lr[f"Q{r}"].value, "reason": lr[f"P{r}"].value}
    cs = wb["Calendar"]
    cal = {cs[f"A{r}"].value: {"status": cs[f"I{r}"].value, "flag": cs[f"K{r}"].value or ""}
           for r in range(2, cs.max_row + 1) if cs[f"A{r}"].value}
    ds = wb["Dashboard"]
    kpis = {}
    for r in range(5, 40):
        if ds[f"A{r}"].value:
            kpis[ds[f"A{r}"].value] = ds[f"B{r}"].value
    return {"learners": learners, "cal": cal, "kpis": kpis}


def compare(prefix, data, path):
    m, w = model(data), read_values(path)
    lm = sum(all((abs(m["learners"][i][f] - w["learners"][i][f]) < TOL) if isinstance(m["learners"][i][f], float)
                 else m["learners"][i][f] == w["learners"][i][f]
                 for f in ("attended", "held", "pct", "due", "submitted", "missed", "at_risk", "stage"))
             for i in m["learners"])
    check(f"{prefix}-L", "Learner metrics, risk flag and stage match independent model (learners)",
          len(m["learners"]), lm)
    cm = sum(m["cal"][i]["status"] == w["cal"][i]["status"] and m["cal"][i]["flag"] == w["cal"][i]["flag"] for i in m["cal"])
    check(f"{prefix}-C", "Calendar status and risk flag match independent model (events)", len(m["cal"]), cm)
    for name, exp in m["kpis"].items():
        check(f"{prefix}-K", f"KPI: {name}", exp, w["kpis"].get(name))
    return m, w


def scenario(sid, name, mutate, data):
    """Copy the base data, mutate it, rebuild + recalc a scenario workbook, and compare to the model."""
    sdata = json.loads(json.dumps(data))
    mutate(sdata)
    path = SCRATCH / f"{sid}.xlsx"
    build_tracker.build(sdata).save(path)
    rc = recalc(path)
    check(sid, f"{name}: recalculates with 0 formula errors", 0, rc.get("total_errors"))
    return sdata, path


def main():
    data = json.loads((ROOT / "data" / "cohort_data.json").read_text())
    SCRATCH.mkdir(parents=True, exist_ok=True)

    # T1: build + formula health
    build_tracker.build(data).save(WB_PATH)
    rc = recalc(WB_PATH)
    check("T1", "Base workbook recalculates with 0 formula errors", 0, rc.get("total_errors"))
    results[-1]["detail"] = f"{rc.get('total_formulas')} formulas evaluated"
    total_formulas = rc.get("total_formulas")

    # T2-T4: independent model vs workbook
    m, w = compare("T2", data, WB_PATH)

    # T5: risk reason text is present for every At-Risk learner and empty otherwise
    ok = all((v["stage"] == "At-Risk") == bool(v["reason"]) for v in w["learners"].values())
    check("T5", "Risk reason filled for every At-Risk learner and only for them", True, ok)

    # Scenario S1: one steady learner stops attending (attendance -> A for weeks 6-11) => becomes At-Risk
    base = m["learners"]
    steady = next(i for i, v in base.items() if v["stage"] == "Active" and v["pct"] >= 0.9)

    def s1(sd):
        for l in sd["learners"]:
            if l["id"] == steady:
                for e in sd["calendar"]:
                    if e["id"] in l["attendance"] and e["week"] >= 5:
                        l["attendance"][e["id"]] = "A"
    sd, p = scenario("S1", f"Learner {steady} stops attending from week 5", s1, data)
    check("S1", f"{steady} moves Active -> At-Risk", "At-Risk", read_values(p)["learners"][steady]["stage"])
    compare("S1", sd, p)

    # Scenario S2: overdue session L22 gets conducted => no overdue sessions, adherence improves
    def s2(sd):
        for e in sd["calendar"]:
            if e["id"] == "L22":
                e["actual"] = e["planned"]
    sd, p = scenario("S2", "Overdue session L22 is conducted", s2, data)
    wv = read_values(p)
    check("S2", "Overdue sessions drop to 0", 0, wv["kpis"]["Overdue sessions"])
    check("S2", "Calendar adherence improves vs base", True,
          wv["kpis"]["Calendar adherence (on time)"] > w["kpis"]["Calendar adherence (on time)"])
    compare("S2", sd, p)

    # Scenario S3: stricter attendance threshold (75% -> 85%) => more learners At-Risk
    def s3(sd):
        sd["program"]["attendance_threshold"] = 0.85
    sd, p = scenario("S3", "Attendance threshold raised to 85%", s3, data)
    wv = read_values(p)
    check("S3", "At-Risk count increases vs base", True, wv["kpis"]["At-Risk learners"] > w["kpis"]["At-Risk learners"])
    compare("S3", sd, p)

    # Scenario S4: faculty confirms L24 => faculty-unconfirmed flag clears
    def s4(sd):
        for e in sd["calendar"]:
            if e["id"] == "L24":
                e["faculty_confirmed"] = "Yes"
    sd, p = scenario("S4", "Faculty confirms L24", s4, data)
    check("S4", "Faculty unconfirmed count drops to 0", 0, read_values(p)["kpis"]["Faculty unconfirmed (lead window)"])
    compare("S4", sd, p)

    # Scenario S5: program completed (as-of after end date, all sessions held) => Certified stage appears
    def s5(sd):
        sd["program"]["as_of_date"] = "2027-01-20"
        new = [e for e in sd["calendar"] if not e["actual"]]
        for e in new:
            e["actual"] = e["planned"]
            e["faculty_confirmed"] = "Yes"
        # learners keep their own pattern for the remaining weeks: present / submitted when active
        for l in sd["learners"]:
            active = l["onboarded"] == "Yes" and l["status_override"] != "Dropped"
            for e in new:
                if e["type"] == "Live Lecture" and l["onboarded"] == "Yes":
                    l["attendance"][e["id"]] = "P" if active else "D"
                if e["type"] == "Assignment Due":
                    l["submissions"][e["id"]] = 80 if active else "NS"
    sd, p = scenario("S5", "Program completed (as-of after end date)", s5, data)
    wv = read_values(p)
    check("S5", "Certified learners > 0 after program end", True, (wv["kpis"]["Certified"] or 0) > 0)
    compare("S5", sd, p)

    # Scenario S6: clean week (no slips/overdue/unconfirmed, nobody at risk) => RAG Green
    def s6(sd):
        for e in sd["calendar"]:
            if e["actual"]:
                e["actual"] = e["planned"]
            if e["id"] == "L22":
                e["actual"] = e["planned"]
            e["faculty_confirmed"] = "Yes"
        for l in sd["learners"]:
            l["attendance"] = {k: ("P" if v == "A" else v) for k, v in l["attendance"].items()}
            l["submissions"] = {k: (75 if v == "NS" else v) for k, v in l["submissions"].items()}
    sd, p = scenario("S6", "Clean week: everything on track", s6, data)
    check("S6", "Overall RAG status = Green", "Green", read_values(p)["kpis"]["Overall delivery status (RAG)"])
    compare("S6", sd, p)

    # Export base workbook values for the Apps Script test
    export_values(WB_PATH, ROOT / "output" / "sheet_values.json")

    passed = sum(r["pass"] for r in results)
    summary = {"total_checks": len(results), "passed": passed, "failed": len(results) - passed,
               "formulas_in_workbook": total_formulas, "base_kpis": w["kpis"]}
    (ROOT / "output" / "test_results.json").write_text(json.dumps({"summary": summary, "results": results},
                                                                    indent=1, default=str))
    for r in results:
        if not r["pass"]:
            print("FAIL", r)
    print(json.dumps(summary, indent=1, default=str))
    shutil.rmtree(SCRATCH, ignore_errors=True)
    sys.exit(0 if passed == len(results) else 1)


def export_values(path, out):
    """Export every sheet's cell values (as Google Sheets' getDataRange().getValues() would return)."""
    wb = load_workbook(path, data_only=True)
    sheets = {}
    for ws in wb.worksheets:
        rows = []
        for row in ws.iter_rows(min_row=1, max_row=ws.max_row, max_col=ws.max_column, values_only=True):
            rows.append([{"__date": v.isoformat()} if hasattr(v, "isoformat") else ("" if v is None else v) for v in row])
        sheets[ws.title] = rows
    out.write_text(json.dumps(sheets))


if __name__ == "__main__":
    main()
