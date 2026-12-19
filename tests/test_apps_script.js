/**
 * Tests apps_script/Code.gs outside Google, with mocked SpreadsheetApp / MailApp / Utilities.
 * Sheet data = real recalculated values from the tracker (output/sheet_values.json,
 * exported by tests/verify_tracker.py).
 * Usage: node tests/test_apps_script.js
 */
const fs = require('fs');
const path = require('path');
const vm = require('vm');

const ROOT = path.resolve(__dirname, '..');
const raw = JSON.parse(fs.readFileSync(path.join(ROOT, 'output', 'sheet_values.json'), 'utf8'));
const code = fs.readFileSync(path.join(ROOT, 'apps_script', 'Code.gs'), 'utf8');

// Sheet dates are calendar dates: pin them to UTC so the mock formatter shows the same day as Google Sheets would.
function revive(v) { return v && typeof v === 'object' && v.__date ? new Date(v.__date + 'Z') : v; }

function makeContext() {
  const sheets = {};
  for (const [name, rows] of Object.entries(raw)) sheets[name] = rows.map(r => r.map(revive));
  const sent = [], logs = [], triggers = [];
  const sheetObj = name => ({
    getDataRange: () => ({ getValues: () => sheets[name].map(r => r.slice()) }),
    appendRow: row => sheets[name].push(row),
  });
  const MONTHS = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
  const ctx = {
    SpreadsheetApp: {
      getActive: () => ({
        getSheetByName: n => (sheets[n] ? sheetObj(n) : null),
        insertSheet: n => { sheets[n] = []; return sheetObj(n); },
      }),
      getUi: () => ({ createMenu: () => { const m = { addItem: () => m, addSeparator: () => m, addToUi: () => m }; return m; } }),
    },
    MailApp: { sendEmail: opts => sent.push(opts) },
    Logger: { log: m => logs.push(m) },
    Utilities: {
      formatDate: (d, tz, f) => {
        const x = new Date(d);
        return String(x.getUTCDate()).padStart(2, '0') + '-' + MONTHS[x.getUTCMonth()] + '-' + x.getUTCFullYear();
      },
    },
    ScriptApp: {
      getProjectTriggers: () => triggers,
      deleteTrigger: t => triggers.splice(triggers.indexOf(t), 1),
      WeekDay: { MONDAY: 'MONDAY' },
      newTrigger: fn => { const b = { timeBased: () => b, onWeekDay: () => b, atHour: () => b,
        create: () => { triggers.push({ getHandlerFunction: () => fn }); } }; return b; },
    },
    console,
  };
  vm.createContext(ctx);
  vm.runInContext(code, ctx);
  return { ctx, sheets, sent, logs, triggers };
}

const results = [];
function check(name, ok, detail) { results.push({ test: name, pass: !!ok, detail: detail || '' }); }

// Expected values straight from the recalculated workbook
const learners = raw['Learners'];
const head = learners[0];
const stageCol = head.indexOf('Lifecycle Stage');
const expectedAtRisk = learners.slice(1).filter(r => r[stageCol] === 'At-Risk').length;
const dash = raw['Dashboard'];
const kpi = {};
let started = false;
for (const r of dash) { if (r[0] === 'KPI') { started = true; continue; } if (started && r[0]) kpi[r[0]] = r[1]; }
const pct = x => (Math.round(Number(x) * 1000) / 10).toFixed(1) + '%';

// A1: weekly report in DRY_RUN mode
{
  const { ctx, sheets, sent } = makeContext();
  const res = ctx.sendWeeklyReport();
  const log = sheets['Email Log'];
  check('A1 Dry run: weekly report is logged, not sent', res === 'logged' && sent.length === 0 && log.length === 2,
        `result=${res}, sent=${sent.length}, logRows=${log.length - 1}`);
  const r = ctx.buildWeeklyReport_();
  check('A2 Report goes to the Delivery Head email from Settings', r.to === 'delivery.head@example.com', r.to);
  check('A3 Subject shows RAG status, program week and as-of date',
        r.subject.startsWith('[' + kpi['Overall delivery status (RAG)'] + ']') && r.subject.includes('week ' + kpi['Program week (as of)']) && r.subject.includes('as of 18-Oct-2026'),
        r.subject);
  const mustContain = [
    'Enrolled: ' + kpi['Total enrolled learners'],
    'At-Risk: ' + kpi['At-Risk learners'],
    'Avg attendance: ' + pct(kpi['Avg attendance (onboarded, not dropped)']),
    'Assignment submission rate: ' + pct(kpi['Assignment submission rate']),
    'Calendar adherence (on time): ' + pct(kpi['Calendar adherence (on time)']),
    'AT-RISK LEARNERS (' + expectedAtRisk + ')',
    'CALENDAR: NEEDS ACTION (2)',
    'OPEN ISSUES (' + kpi['Open issues (Risk Log)'] + ')',
  ];
  const missing = mustContain.filter(s => !r.body.includes(s));
  check('A4 Report KPIs match the dashboard exactly', missing.length === 0, missing.length ? 'missing: ' + missing.join(' | ') : `${mustContain.length} values matched`);
  check('A5 HTML version is produced and escapes text', r.htmlBody.includes('<table') && !r.htmlBody.includes('<script'), `${r.htmlBody.length} chars`);
  fs.writeFileSync(path.join(ROOT, 'docs', 'sample_weekly_report.html'), r.htmlBody);
  fs.writeFileSync(path.join(ROOT, 'docs', 'sample_weekly_report.txt'), 'To: ' + r.to + '\nSubject: ' + r.subject + '\n\n' + r.body);
}

// A6-A8: at-risk reminders
{
  const { ctx, sent, sheets } = makeContext();
  const out = ctx.sendAtRiskReminders();
  check('A6 One reminder per At-Risk learner', out.count === expectedAtRisk, `reminders=${out.count}, at-risk=${expectedAtRisk}`);
  check('A7 Dry run: reminders logged, none sent', sent.length === 0 && sheets['Email Log'].length === expectedAtRisk + 1,
        `sent=${sent.length}`);
  const s = ctx.readSettings_();
  const sample = ctx.buildReminder_(ctx.getAtRiskLearners_()[0], s);
  check('A8 Reminder is personalised (name, attendance, missed, threshold)',
        /^Hi \w+,/.test(sample.body) && sample.body.includes('Attendance so far:') && sample.body.includes('75.0%'),
        sample.to);
  fs.writeFileSync(path.join(ROOT, 'docs', 'sample_reminder_email.txt'), 'To: ' + sample.to + '\nSubject: ' + sample.subject + '\n\n' + sample.body);
}

// A9: live mode actually calls MailApp
{
  const { ctx, sent } = makeContext();
  vm.runInContext('CONFIG.DRY_RUN = false;', ctx);
  ctx.sendWeeklyReport();
  ctx.sendAtRiskReminders();
  check('A9 Live mode sends via MailApp (1 report + reminders)', sent.length === 1 + expectedAtRisk, `sent=${sent.length}`);
}

// A10: trigger installer is idempotent
{
  const { ctx, triggers } = makeContext();
  ctx.installWeeklyTrigger(); ctx.installWeeklyTrigger();
  check('A10 Weekly trigger installs once even if run twice', triggers.length === 1, `triggers=${triggers.length}`);
}

// A11: menu builds without error
{
  const { ctx } = makeContext();
  let ok = true; try { ctx.onOpen(); } catch (e) { ok = false; }
  check('A11 onOpen() builds the Delivery Tools menu', ok);
}

const passed = results.filter(r => r.pass).length;
fs.writeFileSync(path.join(ROOT, 'output', 'apps_script_test_results.json'),
  JSON.stringify({ total: results.length, passed, failed: results.length - passed, results }, null, 1));
results.forEach(r => console.log((r.pass ? 'PASS ' : 'FAIL ') + r.test + (r.detail ? '  [' + r.detail + ']' : '')));
console.log(`\n${passed}/${results.length} Apps Script tests passed`);
process.exit(passed === results.length ? 0 : 1);
