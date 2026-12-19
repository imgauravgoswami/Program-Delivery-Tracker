# Program Delivery Tracker

A single source of truth for running a **university-partnered online program**: academic calendar, learner lifecycle, risk flags, issue log, a live delivery dashboard, and automated weekly reporting to the Delivery Head.

**Team:** Gaurav Goswami (project lead: design, build, automation, testing), Vipin, Aditya
**Built with:** Google Sheets / Excel formulas, Google Apps Script, Python (data generation and tests)
**Data:** a **simulated** cohort of 60 learners on a 24-week program. No real learner data.

## What it does

| Problem | How the tracker handles it |
|---|---|
| Sessions slip or faculty never confirm | Calendar compares planned and actual dates and flags **Slipped**, **Overdue** (reschedule needed) and **Faculty unconfirmed** in the next 7 days |
| At-risk learners spotted too late | Each learner gets an automatic **lifecycle stage** (Enrolled → Active / At-Risk → Certified / Dropped) and a **risk reason**, using thresholds you can change |
| Manual weekly reporting | Dashboard with 18 KPIs and an overall **RAG status**. Apps Script emails the weekly report to the Delivery Head and reminders to At-Risk learners. |
| Issues get lost in chat | A Risk Log with owner, severity and escalation to the Delivery Head |

## Results (simulated cohort, week 11 of 24)

| | |
|---|---|
| Learners tracked | 60 (44 active, **10 flagged At-Risk**, 3 not onboarded, 3 dropped) |
| Calendar events tracked | 62: **3 slipped, 1 overdue, 1 faculty unconfirmed** flagged automatically |
| Attendance / submissions / calendar adherence | 84.7% / 88.9% / 85.2% |
| Overall status | **Red**: 1 overdue session, and 16.7% At-Risk is above the 15% limit |
| Automation output | 1 weekly report + 10 personalised reminders generated in one click |
| Formulas | 982 live formulas, **0 errors** |
| Testing | **166 / 166 automated checks passed** (formula health, an independent Python model, 6 what-if scenarios, 11 automation tests) |

## Repository layout

```
Program-Delivery-Tracker/
├── output/Program_Delivery_Tracker.xlsx   ← the tracker (open in Excel or import into Google Sheets)
├── apps_script/Code.gs                     ← "Delivery Tools" menu: weekly report and reminders
├── docs/
│   ├── 01_Project_Charter.md               ← problem, scope, RACI, timeline, success criteria
│   ├── 02_SOP_Weekly_Cohort_Delivery.md    ← how to run a cohort week
│   ├── 03_Test_Report.md                   ← test cases, results, defects fixed
│   ├── sample_weekly_report.html / .txt    ← generated weekly report to the Delivery Head
│   └── sample_reminder_email.txt           ← generated At-Risk learner reminder
├── data/cohort_data.json                   ← simulated cohort (seeded, reproducible)
├── src/generate_data.py                    ← generates the simulated cohort
├── src/build_tracker.py                    ← builds the workbook
└── tests/
    ├── verify_tracker.py                   ← formula health + independent model + 6 scenarios
    └── test_apps_script.js                 ← Apps Script tests with mocked Google services
```

## Using it in Google Sheets

1. Upload `output/Program_Delivery_Tracker.xlsx` to Google Drive and open it with Google Sheets (File → Save as Google Sheets).
2. Go to Extensions → Apps Script, paste in `apps_script/Code.gs`, and save. Reload the sheet: a **Delivery Tools** menu appears.
3. Each week, follow the steps in `docs/02_SOP_Weekly_Cohort_Delivery.md`: set the as-of date, enter attendance and scores, then preview and send the report.
4. `DRY_RUN = true` by default, so emails are written to an **Email Log** sheet and nothing is sent. Set it to `false` only with real data.

## Rebuilding and testing

```bash
python3 src/generate_data.py      # simulated cohort -> data/cohort_data.json
python3 src/build_tracker.py      # workbook -> output/Program_Delivery_Tracker.xlsx
python3 tests/verify_tracker.py   # needs LibreOffice for recalculation
node tests/test_apps_script.js
```

## Risk rules (configurable on the Settings sheet)
- **At-Risk learner:** onboarded, not dropped, AND (attendance < 75% OR missed assignments ≥ 2)
- **Slipped session:** held later than planned + tolerance (0 days)
- **Faculty unconfirmed:** upcoming within 7 days and faculty not confirmed
- **RAG:** Red if any session is overdue or more than 15% of learners are At-Risk. Amber if any slip, unconfirmed faculty or At-Risk learner. Otherwise Green.

## Next (v2)
- Portfolio roll-up across several cohorts
- Connect to LMS exports (CSV import) in place of manual attendance entry
- Track each learner's At-Risk history week by week
