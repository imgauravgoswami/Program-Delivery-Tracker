"""Generate a simulated cohort for the Program Delivery Tracker.

All data is synthetic (fixed random seed, so every run gives the same cohort).
Output: data/cohort_data.json, the single input used by build_tracker.py and verify_tracker.py.
"""
import json
import random
from datetime import date, timedelta
from pathlib import Path

SEED = 2027
ROOT = Path(__file__).resolve().parent.parent

PROGRAM = {
    "program_name": "PG Certificate in Product Management (Online)",
    "partner_university": "Partner University (simulated)",
    "cohort": "Cohort 1",
    "start_date": date(2026, 8, 3),   # Monday of week 1
    "weeks": 24,
    "as_of_date": date(2026, 10, 18),  # Sunday, end of week 11
    "delivery_head_email": "delivery.head@example.com",
    "program_manager": "Gaurav Goswami",
    "attendance_threshold": 0.75,
    "missed_assignment_limit": 2,
    "faculty_confirm_lead_days": 7,
    "slip_tolerance_days": 0,
}

FIRST = ["Aarav", "Ananya", "Rohan", "Isha", "Kabir", "Meera", "Arjun", "Diya", "Vivaan", "Sara",
         "Aditi", "Karan", "Nisha", "Rahul", "Priya", "Siddharth", "Tanvi", "Yash", "Zoya", "Neha",
         "Varun", "Pooja", "Manav", "Riya", "Dev", "Kavya", "Nikhil", "Sneha", "Harsh", "Ira"]
LAST = ["Sharma", "Iyer", "Reddy", "Nair", "Gupta", "Mehta", "Rao", "Kulkarni", "Das", "Singh",
        "Patel", "Menon", "Joshi", "Bose", "Verma"]
CITIES = ["Bengaluru", "Hyderabad", "Pune", "Delhi", "Mumbai", "Chennai", "Kolkata", "Jaipur"]
MODULES = ["Foundations of PM", "User Research", "Product Strategy", "Metrics & Analytics",
           "Roadmapping", "Go-To-Market", "AI for Products", "Capstone"]
FACULTY = ["Prof. A. Rao", "Prof. S. Menon", "Dr. K. Iyer", "Dr. P. Bose"]


def build_calendar(rng):
    """24-week calendar: 2 live lectures/week (Wed, Sat), assignment due every 2 weeks (Sun),
    mid-term (week 12) and final exam (week 24)."""
    start, as_of = PROGRAM["start_date"], PROGRAM["as_of_date"]
    events = []
    lec = asg = 0
    for week in range(1, PROGRAM["weeks"] + 1):
        monday = start + timedelta(weeks=week - 1)
        module = MODULES[min((week - 1) // 3, len(MODULES) - 1)]
        for offset in (2, 5):  # Wed, Sat
            lec += 1
            events.append({"id": f"L{lec:02d}", "week": week, "module": module, "type": "Live Lecture",
                           "faculty": FACULTY[(week - 1) % len(FACULTY)],
                           "planned": monday + timedelta(days=offset)})
        if week % 2 == 0:
            asg += 1
            events.append({"id": f"A{asg:02d}", "week": week, "module": module, "type": "Assignment Due",
                           "faculty": FACULTY[(week - 1) % len(FACULTY)],
                           "planned": monday + timedelta(days=6)})
        if week in (12, 24):
            events.append({"id": "EX1" if week == 12 else "EX2", "week": week, "module": module,
                           "type": "Exam", "faculty": FACULTY[(week - 1) % len(FACULTY)],
                           "planned": monday + timedelta(days=6)})

    # Delivery reality: past events happened (some late), one is overdue, future ones are pending.
    slipped = {"L05": 2, "L14": 1, "L19": 3}   # postponed by N days
    overdue = {"L22"}                            # planned before as-of, not yet conducted
    unconfirmed_future = {"L24"}                 # next week, faculty has not confirmed
    for e in events:
        if e["planned"] <= as_of and e["id"] not in overdue:
            e["actual"] = e["planned"] + timedelta(days=slipped.get(e["id"], 0))
            e["faculty_confirmed"] = "Yes"
        else:
            e["actual"] = None
            in_next_week = 0 < (e["planned"] - as_of).days <= PROGRAM["faculty_confirm_lead_days"]
            if e["id"] in overdue:
                e["faculty_confirmed"] = "Yes"
            elif e["id"] in unconfirmed_future:
                e["faculty_confirmed"] = "No"
            else:
                e["faculty_confirmed"] = "Yes" if in_next_week else "No"
    return events


def build_learners(rng, events):
    as_of = PROGRAM["as_of_date"]
    conducted_lectures = [e for e in events if e["type"] == "Live Lecture" and e["actual"]]
    due_assignments = [e for e in events if e["type"] == "Assignment Due" and e["planned"] <= as_of]

    # Fixed cohort mix (shuffled): 44 steady, 10 struggling, 3 never onboarded, 3 drop out
    mix = ["steady"] * 44 + ["struggling"] * 10 + ["not_onboarded"] * 3 + ["dropped"] * 3
    rng.shuffle(mix)
    names = set()
    learners = []
    for i in range(1, 61):
        while True:
            name = f"{rng.choice(FIRST)} {rng.choice(LAST)}"
            if name not in names:
                names.add(name)
                break
        profile = mix[i - 1]
        if profile == "steady":
            p_attend, p_submit = rng.uniform(0.85, 1.0), rng.uniform(0.9, 1.0)
        elif profile == "struggling":
            p_attend, p_submit = rng.uniform(0.45, 0.78), rng.uniform(0.45, 0.8)
        elif profile == "not_onboarded":
            p_attend, p_submit = 0.0, 0.0
        else:
            p_attend, p_submit = rng.uniform(0.6, 0.9), rng.uniform(0.6, 0.9)

        drop_week = rng.randint(4, 8) if profile == "dropped" else None
        attendance = {}
        for e in conducted_lectures:
            if profile == "not_onboarded":
                continue            # never joined: no attendance recorded
            elif drop_week and e["week"] > drop_week:
                attendance[e["id"]] = "D"   # dropped: not counted
            else:
                attendance[e["id"]] = "P" if rng.random() < p_attend else "A"
        submissions = {}
        for e in due_assignments:
            if profile == "not_onboarded" or (drop_week and e["week"] > drop_week):
                submissions[e["id"]] = "NS"
            elif rng.random() < p_submit:
                base = 82 if profile == "steady" else 64
                submissions[e["id"]] = max(35, min(100, round(rng.gauss(base, 9))))
            else:
                submissions[e["id"]] = "NS"
        learners.append({
            "id": f"LRN{i:03d}",
            "name": name,
            "email": f"learner{i:03d}@example.com",
            "city": rng.choice(CITIES),
            "enrolment_date": PROGRAM["start_date"] - timedelta(days=rng.randint(7, 30)),
            "onboarded": "No" if profile == "not_onboarded" else "Yes",
            "status_override": "Dropped" if profile == "dropped" else "",
            "attendance": attendance,
            "submissions": submissions,
            "profile": profile,
        })
    return learners


RISK_LOG = [
    {"id": "R01", "raised": date(2026, 8, 13), "area": "Calendar", "description": "L05 postponed 2 days: faculty travel clash",
     "owner": "Gaurav", "severity": "Low", "escalated": "No", "status": "Closed", "resolution": "Rescheduled to Mon; learners notified"},
    {"id": "R02", "raised": date(2026, 8, 24), "area": "Learner", "description": "3 learners have not completed LMS onboarding",
     "owner": "Gaurav", "severity": "Medium", "escalated": "No", "status": "Open", "resolution": ""},
    {"id": "R03", "raised": date(2026, 9, 12), "area": "University", "description": "Partner university yet to share mid-term question paper format",
     "owner": "Gaurav", "severity": "High", "escalated": "Yes", "status": "Open", "resolution": ""},
    {"id": "R04", "raised": date(2026, 9, 17), "area": "LMS", "description": "Recording upload delayed >24h for 2 sessions",
     "owner": "Vipin", "severity": "Medium", "escalated": "No", "status": "Closed", "resolution": "Upload checklist added to SOP"},
    {"id": "R05", "raised": date(2026, 10, 17), "area": "Calendar", "description": "L22 not conducted: faculty unavailable, new date pending",
     "owner": "Gaurav", "severity": "High", "escalated": "Yes", "status": "Open", "resolution": ""},
    {"id": "R06", "raised": date(2026, 10, 18), "area": "Faculty", "description": "Faculty not yet confirmed for L24 (next week)",
     "owner": "Aditya", "severity": "Medium", "escalated": "No", "status": "Open", "resolution": ""},
]


def to_jsonable(obj):
    if isinstance(obj, date):
        return obj.isoformat()
    if isinstance(obj, dict):
        return {k: to_jsonable(v) for k, v in obj.items()}
    if isinstance(obj, list):
        return [to_jsonable(v) for v in obj]
    return obj


def main():
    rng = random.Random(SEED)
    events = build_calendar(rng)
    learners = build_learners(rng, events)
    out = {"program": PROGRAM, "calendar": events, "learners": learners, "risk_log": RISK_LOG}
    path = ROOT / "data" / "cohort_data.json"
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(json.dumps(to_jsonable(out), indent=1))
    profiles = {}
    for l in learners:
        profiles[l["profile"]] = profiles.get(l["profile"], 0) + 1
    print(f"Wrote {path}: {len(events)} calendar events, {len(learners)} learners, profiles={profiles}")


if __name__ == "__main__":
    main()
