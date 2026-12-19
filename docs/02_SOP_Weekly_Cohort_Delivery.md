# SOP: Running a Cohort Week

| | |
|---|---|
| **SOP owner** | Gaurav Goswami, Program Manager |
| **Applies to** | Every live university-partnered cohort tracked in the Program Delivery Tracker |
| **Frequency** | Weekly (Monday to Sunday). Report goes out every Monday by 10:00. |
| **Version** | 1.0 |

## 1. Purpose
To make sure every live session happens as planned, every learner who is falling behind is contacted within a week, and the Delivery Head gets an accurate status report every Monday.

## 2. Roles

| Role | Responsibility in this SOP |
|---|---|
| Program Manager | Owns the tracker, runs this SOP, sends the weekly report, escalates issues |
| Faculty coordinator | Confirms faculty for upcoming sessions |
| Learner support | Follows up with At-Risk and not-onboarded learners |
| Delivery Head | Receives the weekly report and decides on escalated issues |

## 3. Weekly checklist

### Monday: plan and report
1. Open the tracker. On **Settings**, set the **As-of date** to the previous Sunday.
2. Check that last week's data is complete (see Thursday and Sunday).
3. Read the **Dashboard**:
   - **RAG status.** Red means an overdue session or more than 15% of learners At-Risk. Amber means a slipped session, unconfirmed faculty or any At-Risk learner. Green means all clear.
   - If the status is Red, write one line on the cause and the fix in the Risk Log before sending.
4. Run **Delivery Tools > Preview weekly report**. Check it in the **Email Log** sheet.
5. Run **Delivery Tools > Send weekly report** to the Delivery Head.

### Tuesday: learners
6. Filter **Learners** by stage = **At-Risk**. Run **Delivery Tools > Send at-risk reminders**.
7. Call any learner who has been At-Risk for **2 weeks in a row**. Log the outcome in the Risk Log (Area = Learner).
8. Filter by stage = **Enrolled (not onboarded)**. Send the onboarding link again and call them.

### Wednesday: calendar
9. On **Calendar**, filter **Risk Flag** for non-blank values:
   - **Faculty unconfirmed:** get confirmation from the faculty coordinator within 24 hours. If it is still not confirmed 3 days before the session, escalate to the Delivery Head.
   - **Reschedule needed:** agree a new date with the university, enter it, and tell learners at least 48 hours ahead.
10. Check next week's sessions: faculty confirmed, LMS links created, materials shared.

### Thursday and Sunday: data entry
11. After each session: enter the **Actual Date** on the Calendar and mark **P / A** on Attendance within 24 hours. Upload the recording within 24 hours.
12. After each assignment deadline: enter scores or **NS** on Assignments within 48 hours.

### Any day: issues
13. Log every issue in the **Risk Log** with an owner and a severity.
14. **Escalate to the Delivery Head** (Escalated = Yes) when:
    - the issue affects more than one program, or it needs a decision by the university or the business
    - a High-severity issue is still open after 3 working days
    - a session has to be cancelled rather than moved

    Do not resolve issues outside your own programs on your own: flag them to the Delivery Head.

## 4. Data quality rules
- Never type over a black (formula) cell. Only blue cells are inputs.
- Attendance codes: **P** = Present, **A** = Absent, **D** = Dropped (not counted). Leave blank if the session has not happened yet.
- Mark a learner as Dropped only after written confirmation. Set Status Override = Dropped and log it in the Risk Log.
- Change thresholds on **Settings** only after agreeing them with the Delivery Head, and note the change in the Risk Log.

## 5. Service levels

| Activity | Target |
|---|---|
| Attendance entered after a session | within 24 h |
| Recording uploaded | within 24 h |
| Assignment scores entered | within 48 h of deadline |
| At-Risk learner contacted | within 1 week of being flagged |
| Faculty confirmed | at least 7 days before the session |
| Weekly report sent | Monday by 10:00 |
