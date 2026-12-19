# Test Report: Program Delivery Tracker v1.0

| | |
|---|---|
| **Tested by** | Gaurav Goswami (test design and execution) |
| **Test data** | Simulated cohort: 60 learners, 24-week program, 62 calendar events (48 live lectures, 12 assignments, 2 exams), as of week 11 |
| **How to re-run** | `python3 tests/verify_tracker.py` then `node tests/test_apps_script.js` |
| **Result** | **166 / 166 checks passed** (155 workbook checks + 11 automation checks) |

## 1. Approach

1. **Formula health:** the workbook is recalculated in LibreOffice and must report **0 formula errors**.
2. **Independent check:** the same rules are written a second time in plain Python, without the spreadsheet. Each learner's attendance, missed assignments, risk flag and stage, each calendar status and each dashboard KPI must match the spreadsheet exactly.
3. **What-if scenarios:** inputs are changed, the workbook is rebuilt and recalculated, and the flags must react correctly. The independent check runs again in every scenario.
4. **Automation:** the Apps Script runs outside Google with mocked Sheets and Mail services. Its input is the real recalculated values from the workbook.

## 2. Results

| ID | Test | Expected | Actual | Result |
|---|---|---|---|---|
| T1 | Base workbook recalculates | 0 errors | 0 errors (982 formulas) | Pass |
| T2 | Learner metrics, risk flag and stage match independent model | 60 / 60 | 60 / 60 | Pass |
| T3 | Calendar status and risk flag match independent model | 62 / 62 | 62 / 62 | Pass |
| T4 | Dashboard KPIs match independent model | 18 / 18 | 18 / 18 | Pass |
| T5 | Risk reason filled for every At-Risk learner and only for them | True | True | Pass |
| S1 | A learner on track stops attending from week 5 | Moves Active → At-Risk | At-Risk | Pass |
| S2 | Overdue session L22 is conducted | Overdue = 0, adherence up | 0; 85.2% → 88.9% | Pass |
| S3 | Attendance threshold raised from 75% to 85% | More learners At-Risk | 10 → 14 | Pass |
| S4 | Faculty confirms L24 | Unconfirmed = 0 | 0 | Pass |
| S5 | Program completed (as-of after end date) | Certified > 0 | Certified > 0 | Pass |
| S6 | Clean week: everything on track | RAG = Green | Green | Pass |
| S1–S6 | Independent model re-check in each scenario (learners, calendar, KPIs) | All match | All match | Pass |
| A1 | Dry run: weekly report logged, not sent | 0 emails sent | 0 sent, 1 logged | Pass |
| A2 | Report addressed to the Delivery Head from Settings | Settings email | Match | Pass |
| A3 | Subject shows RAG, program week and as-of date | [Red] … week 11 … 18-Oct-2026 | Match | Pass |
| A4 | Report KPIs match the dashboard | 8 / 8 values | 8 / 8 | Pass |
| A5 | HTML version produced and text escaped | Yes | Yes | Pass |
| A6 | One reminder per At-Risk learner | 10 | 10 | Pass |
| A7 | Dry run: reminders logged, none sent | 0 sent | 0 sent | Pass |
| A8 | Reminder personalised (name, attendance, missed, threshold) | Yes | Yes | Pass |
| A9 | Live mode sends via MailApp | 11 emails | 11 | Pass |
| A10 | Weekly trigger installs once even if run twice | 1 trigger | 1 | Pass |
| A11 | Menu builds without error | No error | No error | Pass |

Coverage across the 7 workbook versions (base plus 6 scenarios): **420 learner records** and **434 calendar-event statuses** checked against the independent model.

## 3. Defects found and fixed during testing

| # | Defect | Fix |
|---|---|---|
| D1 | The risk reason ended with a stray "; " when only attendance was low | The separator is now added only when both reasons apply |
| D2 | Learners who never onboarded were counted as absent in session attendance, which pulled the weekly attendance trend down | No attendance is recorded for learners who never joined, so they're excluded from session attendance |
| D3 | Scenario S5 set up wrongly: assignments after week 11 had no data, so every learner looked At-Risk at program end (the tracker was correct) | The scenario now fills in weeks 12–24 for active learners |
| D4 | The test harness showed the report date as 17-Oct instead of 18-Oct because of a time-zone shift in the mock | Dates are pinned to UTC in the harness, and a check for the as-of date was added |

## 4. Base-case output (simulated cohort, as of week 11)

| KPI | Value |
|---|---|
| Enrolled learners | 60 |
| Onboarding completion | 95.0% |
| Active / At-Risk / Not onboarded / Dropped | 44 / 10 / 3 / 3 |
| Average attendance (onboarded, not dropped) | 84.7% |
| Assignment submission rate | 88.9% |
| Calendar adherence (on time) | 85.2% |
| Slipped / overdue sessions | 3 / 1 |
| Faculty unconfirmed (next 7 days) | 1 |
| Open issues (escalated to Delivery Head) | 4 (2) |
| Overall RAG | **Red**: 1 overdue session, and 16.7% of learners At-Risk is above the 15% limit |

## 5. Known limitations
- The data is simulated. Real cohorts will need the thresholds tuned.
- The Apps Script was tested with mocked Google services, not inside a live Google account. Run it once in Google Sheets in dry-run mode before switching `DRY_RUN` off.
- One workbook covers one cohort. A portfolio roll-up is planned for v2.
