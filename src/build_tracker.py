"""Build the Program Delivery Tracker workbook from data/cohort_data.json.

Every metric, flag and stage in the workbook is a live formula, so the tracker recalculates
when attendance, dates or thresholds change. Only Excel-2007-era functions are used so the
file works the same in Excel, Google Sheets and LibreOffice.

Output: output/Program_Delivery_Tracker.xlsx
"""
import json
import sys
from datetime import date
from pathlib import Path

from openpyxl import Workbook
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.comments import Comment
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

ROOT = Path(__file__).resolve().parent.parent
DATA = ROOT / "data" / "cohort_data.json"
OUT = ROOT / "output" / "Program_Delivery_Tracker.xlsx"

FONT = "Arial"
F_BASE = Font(name=FONT, size=10)
F_INPUT = Font(name=FONT, size=10, color="0000FF")
F_HEAD = Font(name=FONT, size=10, bold=True, color="FFFFFF")
F_TITLE = Font(name=FONT, size=14, bold=True, color="1F3864")
F_BOLD = Font(name=FONT, size=10, bold=True)
F_NOTE = Font(name=FONT, size=9, italic=True, color="595959")
FILL_HEAD = PatternFill("solid", fgColor="1F3864")
FILL_SUB = PatternFill("solid", fgColor="D9E1F2")
FILL_INPUT = PatternFill("solid", fgColor="FFF2CC")
FILL_RED = PatternFill("solid", fgColor="F8CBAD")
FILL_AMBER = PatternFill("solid", fgColor="FFE699")
FILL_GREEN = PatternFill("solid", fgColor="C6EFCE")
FILL_GREY = PatternFill("solid", fgColor="D9D9D9")
THIN = Side(style="thin", color="BFBFBF")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
DATE_FMT = "dd-mmm-yyyy"
PCT_FMT = "0.0%"

# Settings cell addresses (referenced absolutely everywhere)
S = {
    "program": "Settings!$B$2", "start": "Settings!$B$7", "weeks": "Settings!$B$8",
    "end": "Settings!$B$9", "asof": "Settings!$B$10", "att_thr": "Settings!$B$11",
    "miss_lim": "Settings!$B$12", "lead": "Settings!$B$13", "tol": "Settings!$B$14",
}


def d(s):
    return date.fromisoformat(s) if s else None


def header(ws, row, labels, widths=None):
    for c, label in enumerate(labels, start=1):
        cell = ws.cell(row=row, column=c, value=label)
        cell.font, cell.fill, cell.border = F_HEAD, FILL_HEAD, BORDER
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    if widths:
        for c, w in enumerate(widths, start=1):
            ws.column_dimensions[get_column_letter(c)].width = w


def style_range(ws, min_row, max_row, min_col, max_col, font=F_BASE):
    for row in ws.iter_rows(min_row=min_row, max_row=max_row, min_col=min_col, max_col=max_col):
        for cell in row:
            cell.font = font
            cell.border = BORDER


def build(data):
    P = data["program"]
    cal = data["calendar"]
    learners = data["learners"]
    n_l = len(learners)
    n_c = len(cal)
    lectures = [e for e in cal if e["type"] == "Live Lecture"]
    assignments = [e for e in cal if e["type"] == "Assignment Due"]

    wb = Workbook()
    readme = wb.active
    readme.title = "Read Me"
    ws_set = wb.create_sheet("Settings")
    ws_dash = wb.create_sheet("Dashboard")
    ws_cal = wb.create_sheet("Calendar")
    ws_lrn = wb.create_sheet("Learners")
    ws_att = wb.create_sheet("Attendance")
    ws_asg = wb.create_sheet("Assignments")
    ws_risk = wb.create_sheet("Risk Log")
    ws_trend = wb.create_sheet("Weekly Trend")

    # ------------------------------------------------------------------ Settings
    header(ws_set, 1, ["Setting", "Value", "Notes"], [34, 44, 70])
    settings_rows = [
        ("Program name", P["program_name"], "Input"),
        ("Partner university", P["partner_university"], "Input"),
        ("Cohort", P["cohort"], "Input"),
        ("Program manager", P["program_manager"], "Input"),
        ("Delivery Head email", P["delivery_head_email"], "Input: receives the weekly status report (Apps Script)"),
        ("Program start date", d(P["start_date"]), "Input: Monday of week 1"),
        ("Program length (weeks)", P["weeks"], "Input"),
        ("Program end date", "=B7+B8*7-1", "Formula: start + weeks"),
        ("As-of date (report date)", d(P["as_of_date"]), "Input: change this each week; every flag recalculates"),
        ("Attendance threshold", P["attendance_threshold"], "Input: below this, a learner is At-Risk"),
        ("Missed assignment limit", P["missed_assignment_limit"], "Input: this many missed or more, a learner is At-Risk"),
        ("Faculty confirmation lead time (days)", P["faculty_confirm_lead_days"], "Input: upcoming sessions within this window need confirmed faculty"),
        ("Slip tolerance (days)", P["slip_tolerance_days"], "Input: a session held later than planned + tolerance counts as Slipped"),
    ]
    for i, (k, v, note) in enumerate(settings_rows, start=2):
        ws_set.cell(row=i, column=1, value=k).font = F_BOLD
        c = ws_set.cell(row=i, column=2, value=v)
        is_input = note.startswith("Input")
        c.font = F_INPUT if is_input else F_BASE
        if is_input:
            c.fill = FILL_INPUT
        ws_set.cell(row=i, column=3, value=note).font = F_NOTE
        for col in (1, 2, 3):
            ws_set.cell(row=i, column=col).border = BORDER
    for r in (7, 9, 10):
        ws_set.cell(row=r, column=2).number_format = DATE_FMT
    ws_set["B11"].number_format = "0%"
    ws_set["B2"].alignment = Alignment(horizontal="left")
    for r in range(2, 15):
        ws_set.cell(row=r, column=2).alignment = Alignment(horizontal="left")

    # ------------------------------------------------------------------ Calendar
    cal_last = n_c + 1
    header(ws_cal, 1, ["Session ID", "Week", "Module", "Type", "Faculty", "Planned Date", "Actual Date",
                       "Faculty Confirmed", "Status", "Slip (days)", "Risk Flag", "Attendance %"],
           [11, 7, 22, 15, 16, 13, 13, 11, 11, 9, 19, 12])
    att_col_of = {}  # lecture id -> column letter in Attendance
    for j, e in enumerate(lectures):
        att_col_of[e["id"]] = get_column_letter(3 + j)
    for i, e in enumerate(cal, start=2):
        vals = [e["id"], e["week"], e["module"], e["type"], e["faculty"], d(e["planned"]), d(e["actual"]),
                e["faculty_confirmed"]]
        for c, v in enumerate(vals, start=1):
            ws_cal.cell(row=i, column=c, value=v)
        ws_cal[f"I{i}"] = (f'=IF(G{i}<>"",IF(G{i}-F{i}>{S["tol"]},"Slipped","On Time"),'
                           f'IF(F{i}<={S["asof"]},"Overdue","Upcoming"))')
        ws_cal[f"J{i}"] = f'=IF(G{i}<>"",G{i}-F{i},"")'
        ws_cal[f"K{i}"] = (f'=IF(I{i}="Overdue","Reschedule needed",IF(AND(I{i}="Upcoming",H{i}<>"Yes",'
                           f'F{i}-{S["asof"]}<={S["lead"]}),"Faculty unconfirmed",""))')
        if e["type"] == "Live Lecture":
            col = att_col_of[e["id"]]
            rng = f"Attendance!{col}$3:{col}${n_l + 2}"
            ws_cal[f"L{i}"] = (f'=IF(OR(I{i}="On Time",I{i}="Slipped"),IFERROR(COUNTIF({rng},"P")/'
                               f'(COUNTIF({rng},"P")+COUNTIF({rng},"A")),0),"")')
        else:
            ws_cal[f"L{i}"] = '=""'
    style_range(ws_cal, 2, cal_last, 1, 12)
    for i in range(2, cal_last + 1):
        for col in "ABCDEFGH":
            ws_cal[f"{col}{i}"].font = F_INPUT
        ws_cal[f"F{i}"].number_format = DATE_FMT
        ws_cal[f"G{i}"].number_format = DATE_FMT
        ws_cal[f"L{i}"].number_format = PCT_FMT
    ws_cal.freeze_panes = "B2"
    ws_cal.auto_filter.ref = f"A1:L{cal_last}"
    dv = DataValidation(type="list", formula1='"Yes,No"', allow_blank=True)
    ws_cal.add_data_validation(dv)
    dv.add(f"H2:H{cal_last}")
    dv2 = DataValidation(type="list", formula1='"Live Lecture,Assignment Due,Exam"', allow_blank=False)
    ws_cal.add_data_validation(dv2)
    dv2.add(f"D2:D{cal_last}")
    ws_cal.conditional_formatting.add(f"I2:I{cal_last}", FormulaRule(formula=['I2="Overdue"'], fill=FILL_RED))
    ws_cal.conditional_formatting.add(f"I2:I{cal_last}", FormulaRule(formula=['I2="Slipped"'], fill=FILL_AMBER))
    ws_cal.conditional_formatting.add(f"I2:I{cal_last}", FormulaRule(formula=['I2="On Time"'], fill=FILL_GREEN))
    ws_cal.conditional_formatting.add(f"K2:K{cal_last}", FormulaRule(formula=['K2<>""'], fill=FILL_AMBER))

    # ------------------------------------------------------------------ Attendance
    att_last_col = get_column_letter(2 + len(lectures))
    header(ws_att, 1, ["Learner ID", "Name"] + [e["id"] for e in lectures], [11, 20] + [5] * len(lectures))
    ws_att["A2"], ws_att["B2"] = "", "Conducted? (formula)"
    for j, e in enumerate(lectures):
        col = get_column_letter(3 + j)
        st = f"INDEX(Calendar!$I$2:$I${cal_last},MATCH({col}$1,Calendar!$A$2:$A${cal_last},0))"
        ws_att[f"{col}2"] = f'=IF(OR({st}="On Time",{st}="Slipped"),"Yes","No")'
    for r in range(1, 3):
        for c in range(1, 3 + len(lectures)):
            ws_att.cell(row=r, column=c).border = BORDER
    for c in range(1, 3 + len(lectures)):
        ws_att.cell(row=2, column=c).font = F_BOLD
        ws_att.cell(row=2, column=c).fill = FILL_SUB
    for i, l in enumerate(learners, start=3):
        ws_att.cell(row=i, column=1, value=l["id"])
        ws_att.cell(row=i, column=2, value=l["name"])
        for j, e in enumerate(lectures):
            v = l["attendance"].get(e["id"])
            if v:
                ws_att.cell(row=i, column=3 + j, value=v)
    style_range(ws_att, 3, n_l + 2, 1, 2 + len(lectures), font=F_INPUT)
    for row in ws_att.iter_rows(min_row=1, max_row=n_l + 2, min_col=3, max_col=2 + len(lectures)):
        for cell in row:
            cell.alignment = Alignment(horizontal="center")
    ws_att.freeze_panes = "C3"
    dva = DataValidation(type="list", formula1='"P,A,D"', allow_blank=True)
    ws_att.add_data_validation(dva)
    dva.add(f"C3:{att_last_col}{n_l + 2}")
    ws_att.conditional_formatting.add(f"C3:{att_last_col}{n_l + 2}", FormulaRule(formula=['C3="A"'], fill=FILL_RED))
    ws_att.conditional_formatting.add(f"C3:{att_last_col}{n_l + 2}", FormulaRule(formula=['C3="D"'], fill=FILL_GREY))
    ws_att["A2"].comment = Comment("P = Present, A = Absent, D = Dropped (not counted). "
                                   "Leave blank for sessions not yet held.", "Gaurav")

    # ------------------------------------------------------------------ Assignments
    asg_last_col = get_column_letter(2 + len(assignments))
    header(ws_asg, 1, ["Learner ID", "Name"] + [e["id"] for e in assignments], [11, 20] + [7] * len(assignments))
    ws_asg["B2"] = "Due by as-of date? (formula)"
    for j, e in enumerate(assignments):
        col = get_column_letter(3 + j)
        pdate = f"INDEX(Calendar!$F$2:$F${cal_last},MATCH({col}$1,Calendar!$A$2:$A${cal_last},0))"
        ws_asg[f"{col}2"] = f'=IF({pdate}<={S["asof"]},"Yes","No")'
    for c in range(1, 3 + len(assignments)):
        cell = ws_asg.cell(row=2, column=c)
        cell.font, cell.fill, cell.border = F_BOLD, FILL_SUB, BORDER
    for i, l in enumerate(learners, start=3):
        ws_asg.cell(row=i, column=1, value=l["id"])
        ws_asg.cell(row=i, column=2, value=l["name"])
        for j, e in enumerate(assignments):
            v = l["submissions"].get(e["id"])
            if v is not None:
                ws_asg.cell(row=i, column=3 + j, value=v)
    style_range(ws_asg, 3, n_l + 2, 1, 2 + len(assignments), font=F_INPUT)
    for row in ws_asg.iter_rows(min_row=1, max_row=n_l + 2, min_col=3, max_col=2 + len(assignments)):
        for cell in row:
            cell.alignment = Alignment(horizontal="center")
    ws_asg.freeze_panes = "C3"
    ws_asg.conditional_formatting.add(f"C3:{asg_last_col}{n_l + 2}", FormulaRule(formula=['C3="NS"'], fill=FILL_RED))
    ws_asg["B2"].comment = Comment("Enter the score (0-100) or NS = not submitted. Leave blank if not yet due.", "Gaurav")

    # ------------------------------------------------------------------ Learners
    lrn_last = n_l + 1
    header(ws_lrn, 1, ["Learner ID", "Name", "Email", "City", "Enrolment Date", "Onboarded", "Status Override",
                       "Sessions Attended", "Sessions Held", "Attendance %", "Assignments Due", "Submitted",
                       "Missed", "Avg Score", "At-Risk?", "Risk Reason", "Lifecycle Stage"],
           [11, 20, 26, 12, 13, 10, 11, 10, 9, 11, 11, 10, 8, 9, 9, 30, 22])
    for i, l in enumerate(learners, start=2):
        a = i + 1  # matching row in Attendance / Assignments
        for c, v in enumerate([l["id"], l["name"], l["email"], l["city"], d(l["enrolment_date"]),
                               l["onboarded"], l["status_override"] or None], start=1):
            ws_lrn.cell(row=i, column=c, value=v)
        arng = f"Attendance!$C{a}:${att_last_col}{a}"
        srng = f"Assignments!$C{a}:${asg_last_col}{a}"
        ws_lrn[f"H{i}"] = f'=COUNTIF({arng},"P")'
        ws_lrn[f"I{i}"] = f'=COUNTIF({arng},"P")+COUNTIF({arng},"A")'
        ws_lrn[f"J{i}"] = f"=IF(I{i}=0,0,H{i}/I{i})"
        ws_lrn[f"K{i}"] = f'=COUNTIF(Assignments!$C$2:${asg_last_col}$2,"Yes")'
        ws_lrn[f"L{i}"] = f"=COUNT({srng})"
        ws_lrn[f"M{i}"] = f"=K{i}-L{i}"
        ws_lrn[f"N{i}"] = f'=IF(L{i}=0,"",AVERAGE({srng}))'
        ws_lrn[f"O{i}"] = (f'=IF(OR(G{i}="Dropped",F{i}="No"),"No",'
                           f'IF(OR(J{i}<{S["att_thr"]},M{i}>={S["miss_lim"]}),"Yes","No"))')
        low_att, many_miss = f'J{i}<{S["att_thr"]}', f'M{i}>={S["miss_lim"]}'
        ws_lrn[f"P{i}"] = (f'=IF(O{i}="Yes",IF({low_att},"Attendance "&TEXT(J{i},"0%")&IF({many_miss},"; ",""),"")'
                           f'&IF({many_miss},M{i}&" assignments missed",""),"")')
        ws_lrn[f"Q{i}"] = (f'=IF(G{i}="Dropped","Dropped",IF(F{i}="No","Enrolled (not onboarded)",'
                           f'IF(O{i}="Yes","At-Risk",IF(AND({S["asof"]}>={S["end"]},J{i}>={S["att_thr"]},'
                           f'M{i}<{S["miss_lim"]}),"Certified","Active"))))')
    style_range(ws_lrn, 2, lrn_last, 1, 17)
    for i in range(2, lrn_last + 1):
        for col in "ABCDEFG":
            ws_lrn[f"{col}{i}"].font = F_INPUT
        ws_lrn[f"E{i}"].number_format = DATE_FMT
        ws_lrn[f"J{i}"].number_format = PCT_FMT
        ws_lrn[f"N{i}"].number_format = "0.0"
    ws_lrn.freeze_panes = "C2"
    ws_lrn.auto_filter.ref = f"A1:Q{lrn_last}"
    dvy = DataValidation(type="list", formula1='"Yes,No"', allow_blank=False)
    ws_lrn.add_data_validation(dvy)
    dvy.add(f"F2:F{lrn_last}")
    dvd = DataValidation(type="list", formula1='"Dropped"', allow_blank=True)
    ws_lrn.add_data_validation(dvd)
    dvd.add(f"G2:G{lrn_last}")
    ws_lrn.conditional_formatting.add(f"A2:Q{lrn_last}", FormulaRule(formula=['$Q2="At-Risk"'], fill=FILL_RED))
    ws_lrn.conditional_formatting.add(f"A2:Q{lrn_last}", FormulaRule(formula=['$Q2="Dropped"'], fill=FILL_GREY))
    ws_lrn.conditional_formatting.add(f"A2:Q{lrn_last}", FormulaRule(formula=['$Q2="Enrolled (not onboarded)"'], fill=FILL_AMBER))

    # ------------------------------------------------------------------ Risk Log
    risk_last = 40
    header(ws_risk, 1, ["Issue ID", "Date Raised", "Area", "Description", "Owner", "Severity",
                        "Escalated to Delivery Head", "Status", "Resolution"], [9, 13, 12, 52, 10, 10, 13, 10, 40])
    for i, r in enumerate(data["risk_log"], start=2):
        for c, v in enumerate([r["id"], d(r["raised"]), r["area"], r["description"], r["owner"], r["severity"],
                               r["escalated"], r["status"], r["resolution"] or None], start=1):
            ws_risk.cell(row=i, column=c, value=v)
    style_range(ws_risk, 2, risk_last, 1, 9, font=F_INPUT)
    for i in range(2, risk_last + 1):
        ws_risk[f"B{i}"].number_format = DATE_FMT
        ws_risk[f"D{i}"].alignment = Alignment(wrap_text=True, vertical="top")
    for rng_, f1 in [(f"C2:C{risk_last}", '"Calendar,Learner,Faculty,University,LMS,Other"'),
                     (f"F2:F{risk_last}", '"Low,Medium,High"'),
                     (f"G2:G{risk_last}", '"Yes,No"'),
                     (f"H2:H{risk_last}", '"Open,Closed"')]:
        v = DataValidation(type="list", formula1=f1, allow_blank=True)
        ws_risk.add_data_validation(v)
        v.add(rng_)
    ws_risk.conditional_formatting.add(f"A2:I{risk_last}", FormulaRule(formula=['AND($H2="Open",$F2="High")'], fill=FILL_RED))
    ws_risk.conditional_formatting.add(f"A2:I{risk_last}", FormulaRule(formula=['$H2="Closed"'], fill=FILL_GREEN))
    ws_risk.freeze_panes = "A2"

    # ------------------------------------------------------------------ Weekly Trend
    header(ws_trend, 1, ["Week", "Lectures Conducted", "Avg Attendance %"], [8, 12, 14])
    for w in range(1, P["weeks"] + 1):
        r = w + 1
        ws_trend[f"A{r}"] = w
        crit = f'Calendar!$B$2:$B${cal_last},A{r},Calendar!$D$2:$D${cal_last},"Live Lecture"'
        ws_trend[f"B{r}"] = (f'=COUNTIFS({crit},Calendar!$I$2:$I${cal_last},"On Time")'
                             f'+COUNTIFS({crit},Calendar!$I$2:$I${cal_last},"Slipped")')
        ws_trend[f"C{r}"] = f'=IF(B{r}=0,"",AVERAGEIFS(Calendar!$L$2:$L${cal_last},{crit}))'
        ws_trend[f"C{r}"].number_format = PCT_FMT
    style_range(ws_trend, 2, P["weeks"] + 1, 1, 3)
    ws_trend["E1"] = "Blank = no lectures held yet that week. The dashboard chart shows weeks 1 to the current as-of week."
    ws_trend["E1"].font = F_NOTE

    # ------------------------------------------------------------------ Dashboard
    ws_dash["A1"] = "=\"Delivery Dashboard: \"&Settings!$B$2"
    ws_dash["A1"].font = F_TITLE
    ws_dash["A2"] = "=\"As of \"&TEXT(Settings!$B$10,\"dd-mmm-yyyy\")&\"  |  Week \"&B21&\" of \"&Settings!$B$8&\"  |  \"&Settings!$B$3"
    ws_dash["A2"].font = F_NOTE
    header_cells = [("A4", "KPI"), ("B4", "Value"), ("C4", "How it is calculated")]
    for addr, label in header_cells:
        ws_dash[addr] = label
        ws_dash[addr].font, ws_dash[addr].fill, ws_dash[addr].border = F_HEAD, FILL_HEAD, BORDER
    L = f"Learners!$Q$2:$Q${lrn_last}"
    CI = f"Calendar!$I$2:$I${cal_last}"
    kpis = [
        ("Total enrolled learners", f"=COUNTA(Learners!$A$2:$A${lrn_last})", "0", "Count of learners"),
        ("Onboarding completion", f'=COUNTIF(Learners!$F$2:$F${lrn_last},"Yes")/B5', PCT_FMT, "Onboarded / enrolled"),
        ("Active (on track)", f'=COUNTIF({L},"Active")', "0", "Stage = Active"),
        ("At-Risk learners", f'=COUNTIF({L},"At-Risk")', "0", "Attendance < threshold OR missed >= limit"),
        ("Not onboarded", f'=COUNTIF({L},"Enrolled (not onboarded)")', "0", "Enrolled but onboarding not done"),
        ("Dropped", f'=COUNTIF({L},"Dropped")', "0", "Status override = Dropped"),
        ("Certified", f'=COUNTIF({L},"Certified")', "0", "Only after program end date"),
        ("Avg attendance (onboarded, not dropped)",
         f'=AVERAGEIFS(Learners!$J$2:$J${lrn_last},Learners!$F$2:$F${lrn_last},"Yes",Learners!$G$2:$G${lrn_last},"<>Dropped")',
         PCT_FMT, "Mean of learner attendance %"),
        ("Assignment submission rate",
         f'=SUMIFS(Learners!$L$2:$L${lrn_last},Learners!$F$2:$F${lrn_last},"Yes",Learners!$G$2:$G${lrn_last},"<>Dropped")'
         f'/SUMIFS(Learners!$K$2:$K${lrn_last},Learners!$F$2:$F${lrn_last},"Yes",Learners!$G$2:$G${lrn_last},"<>Dropped")',
         PCT_FMT, "Submitted / due (onboarded, not dropped)"),
        ("Sessions conducted (all event types)", f'=COUNTIF({CI},"On Time")+COUNTIF({CI},"Slipped")', "0", "On Time + Slipped"),
        ("Calendar adherence (on time)", f'=IFERROR(COUNTIF({CI},"On Time")/(B14+COUNTIF({CI},"Overdue")),0)', PCT_FMT,
         "On Time / (conducted + overdue)"),
        ("Slipped sessions", f'=COUNTIF({CI},"Slipped")', "0", "Held later than planned + tolerance"),
        ("Overdue sessions", f'=COUNTIF({CI},"Overdue")', "0", "Planned date passed, not held"),
        ("Faculty unconfirmed (lead window)", f'=COUNTIF(Calendar!$K$2:$K${cal_last},"Faculty unconfirmed")', "0",
         "Upcoming within lead days, faculty not confirmed"),
        ("Open issues (Risk Log)", f'=COUNTIF(\'Risk Log\'!$H$2:$H${risk_last},"Open")', "0", "Status = Open"),
        ("Open issues escalated to Delivery Head",
         f'=COUNTIFS(\'Risk Log\'!$H$2:$H${risk_last},"Open",\'Risk Log\'!$G$2:$G${risk_last},"Yes")', "0", "Open AND escalated"),
        ("Program week (as of)", f'=MAX(1,MIN(Settings!$B$8,INT((Settings!$B$10-Settings!$B$7)/7)+1))', "0", "From start and as-of date"),
        ("Overall delivery status (RAG)",
         '=IF(OR(B17>0,B8/B5>0.15),"Red",IF(OR(B16>0,B18>0,B8>0),"Amber","Green"))', "@",
         "Red: overdue session or >15% At-Risk. Amber: any slip, unconfirmed faculty or At-Risk"),
    ]
    for i, (label, formula, fmt, how) in enumerate(kpis, start=5):
        ws_dash[f"A{i}"] = label
        ws_dash[f"B{i}"] = formula
        ws_dash[f"B{i}"].number_format = fmt
        ws_dash[f"C{i}"] = how
        ws_dash[f"A{i}"].font = F_BOLD
        ws_dash[f"B{i}"].font = F_BOLD
        ws_dash[f"C{i}"].font = F_NOTE
        for col in "ABC":
            ws_dash[f"{col}{i}"].border = BORDER
        ws_dash[f"B{i}"].alignment = Alignment(horizontal="center")
    rag = f"B{4 + len(kpis)}"
    ws_dash.conditional_formatting.add(rag, FormulaRule(formula=[f'{rag}="Red"'], fill=FILL_RED))
    ws_dash.conditional_formatting.add(rag, FormulaRule(formula=[f'{rag}="Amber"'], fill=FILL_AMBER))
    ws_dash.conditional_formatting.add(rag, FormulaRule(formula=[f'{rag}="Green"'], fill=FILL_GREEN))
    ws_dash.column_dimensions["A"].width = 38
    ws_dash.column_dimensions["B"].width = 12
    ws_dash.column_dimensions["C"].width = 52

    # Stage distribution table (chart source)
    ws_dash["E4"], ws_dash["F4"] = "Lifecycle Stage", "Learners"
    for addr in ("E4", "F4"):
        ws_dash[addr].font, ws_dash[addr].fill, ws_dash[addr].border = F_HEAD, FILL_HEAD, BORDER
    stages = ["Active", "At-Risk", "Enrolled (not onboarded)", "Dropped", "Certified"]
    for i, stg in enumerate(stages, start=5):
        ws_dash[f"E{i}"] = stg
        ws_dash[f"F{i}"] = f'=COUNTIF({L},E{i})'
        for col in "EF":
            ws_dash[f"{col}{i}"].font = F_BASE
            ws_dash[f"{col}{i}"].border = BORDER
    ws_dash.column_dimensions["E"].width = 24
    ws_dash.column_dimensions["F"].width = 10

    bar = BarChart()
    bar.type = "bar"
    bar.title = "Learners by lifecycle stage"
    bar.add_data(Reference(ws_dash, min_col=6, min_row=4, max_row=4 + len(stages)), titles_from_data=True)
    bar.set_categories(Reference(ws_dash, min_col=5, min_row=5, max_row=4 + len(stages)))
    bar.legend = None
    bar.height, bar.width = 7, 13
    bar.roundedCorners = False
    bar.title.overlay = False
    bar.x_axis.delete = False
    bar.y_axis.delete = False
    ws_dash.add_chart(bar, "E12")

    as_of_week = (d(P["as_of_date"]) - d(P["start_date"])).days // 7 + 1
    line = LineChart()
    line.title = f"Average lecture attendance by week (weeks 1-{as_of_week})"
    line.add_data(Reference(ws_trend, min_col=3, min_row=1, max_row=1 + as_of_week), titles_from_data=True)
    line.set_categories(Reference(ws_trend, min_col=1, min_row=2, max_row=1 + as_of_week))
    line.series[0].smooth = False
    line.y_axis.number_format = "0%"
    line.y_axis.scaling.min = 0
    line.y_axis.scaling.max = 1
    line.legend = None
    line.height, line.width = 7, 13
    line.roundedCorners = False
    line.title.overlay = False
    line.x_axis.delete = False
    line.y_axis.delete = False
    line.x_axis.title = "Week"
    line.x_axis.title.overlay = False
    ws_dash.add_chart(line, "E27")

    # ------------------------------------------------------------------ Read Me
    readme.column_dimensions["A"].width = 24
    readme.column_dimensions["B"].width = 100
    rows = [
        ("Program Delivery Tracker", None),
        ("Purpose", "One source of truth for a live university-partnered cohort: academic calendar, learner lifecycle, "
                    "risk flags, issue log and a weekly dashboard for the Delivery Head."),
        ("Data", "SIMULATED cohort (60 learners, 24-week program, as of week 11). No real learner data."),
        ("Project lead", "Gaurav Goswami (design, build, automation, testing). Team: Vipin, Aditya."),
        ("", ""),
        ("How to use each week", "1) Settings: set the as-of date.  2) Calendar: enter actual dates and faculty confirmation.  "
                                 "3) Attendance: P/A for each session held.  4) Assignments: score or NS.  "
                                 "5) Risk Log: add or close issues.  6) Read the Dashboard and run Delivery Tools > Send weekly report."),
        ("", ""),
        ("Legend", "Blue text on yellow = settings input  |  Blue text = data you enter  |  Black text = formula (do not overwrite)"),
        ("Colours", "Red = At-Risk / Overdue / high-severity open issue  |  Amber = Slipped / needs action  |  "
                    "Green = on time / closed  |  Grey = dropped"),
        ("", ""),
        ("Sheets", ""),
        ("Settings", "Program details and adjustable thresholds"),
        ("Dashboard", "KPIs, RAG status and charts"),
        ("Calendar", "Planned vs actual sessions; Status, Slip and Risk Flag are formulas"),
        ("Learners", "Lifecycle stage and risk reason for each learner (formulas)"),
        ("Attendance", "P = Present, A = Absent, D = Dropped (not counted); blank = not held yet"),
        ("Assignments", "Score 0-100 or NS = not submitted; blank = not due yet"),
        ("Risk Log", "Issues, owner, severity and escalation to the Delivery Head"),
        ("Weekly Trend", "Lectures conducted and average attendance by week"),
        ("", ""),
        ("Risk rules", "At-Risk = onboarded, not dropped, AND (attendance < threshold OR missed assignments >= limit). "
                       "Thresholds live on the Settings sheet."),
        ("Automation", "apps_script/Code.gs adds a 'Delivery Tools' menu in Google Sheets: weekly status email to the "
                       "Delivery Head and reminders to At-Risk learners. DRY_RUN = true by default (logs, does not send)."),
    ]
    for i, (k, v) in enumerate(rows, start=1):
        readme.cell(row=i, column=1, value=k).font = F_BOLD
        if v is not None:
            c = readme.cell(row=i, column=2, value=v)
            c.font = F_BASE
            c.alignment = Alignment(wrap_text=True, vertical="top")
    readme["A1"].font = F_TITLE
    readme["B8"].font = F_INPUT
    readme["B8"].fill = FILL_INPUT

    wb.active = wb.sheetnames.index("Dashboard")
    for ws in wb.worksheets:
        ws.sheet_view.showGridLines = ws.title not in ("Dashboard", "Read Me")
        ws.page_setup.orientation = "landscape"
        ws.page_setup.fitToWidth = 1
        ws.page_setup.fitToHeight = 0
        ws.sheet_properties.pageSetUpPr.fitToPage = True
    return wb


def main():
    data = json.loads(DATA.read_text())
    wb = build(data)
    out = Path(sys.argv[1]) if len(sys.argv) > 1 else OUT
    out.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out)
    print(f"Saved {out}")


if __name__ == "__main__":
    main()
