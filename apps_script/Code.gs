/**
 * Program Delivery Tracker: Google Apps Script automation
 * Author: Gaurav Goswami (project lead)
 *
 * Adds a "Delivery Tools" menu to the tracker in Google Sheets:
 *   - Preview weekly report     (writes the report to the "Email Log" sheet, sends nothing)
 *   - Send weekly report        (status email to the Delivery Head)
 *   - Send at-risk reminders    (one email per At-Risk learner)
 *   - Install weekly trigger    (sends the weekly report every Monday, 9 am)
 *
 * SAFETY: DRY_RUN is true by default. In dry-run mode every email is written to the
 * "Email Log" sheet instead of being sent. Set DRY_RUN to false only when the data is real.
 *
 * Setup: open the tracker in Google Sheets > Extensions > Apps Script > paste this file > Save.
 */

var CONFIG = {
  DRY_RUN: true,
  SHEETS: {
    SETTINGS: 'Settings',
    DASHBOARD: 'Dashboard',
    CALENDAR: 'Calendar',
    LEARNERS: 'Learners',
    RISK_LOG: 'Risk Log',
    EMAIL_LOG: 'Email Log'
  },
  TIMEZONE: 'Asia/Kolkata'
};

// ---------------------------------------------------------------- menu & triggers

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('Delivery Tools')
    .addItem('Preview weekly report', 'previewWeeklyReport')
    .addItem('Send weekly report', 'sendWeeklyReport')
    .addItem('Send at-risk reminders', 'sendAtRiskReminders')
    .addSeparator()
    .addItem('Install weekly trigger (Mon 9 am)', 'installWeeklyTrigger')
    .addToUi();
}

function installWeeklyTrigger() {
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === 'sendWeeklyReport') ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('sendWeeklyReport')
    .timeBased().onWeekDay(ScriptApp.WeekDay.MONDAY).atHour(9).create();
  return 'Weekly trigger installed';
}

// ---------------------------------------------------------------- public actions

function previewWeeklyReport() {
  var report = buildWeeklyReport_();
  logEmail_(report, 'PREVIEW');
  return report;
}

function sendWeeklyReport() {
  var report = buildWeeklyReport_();
  return deliver_(report);
}

function sendAtRiskReminders() {
  var settings = readSettings_();
  var results = getAtRiskLearners_().map(function (l) {
    return deliver_(buildReminder_(l, settings));
  });
  return { count: results.length, results: results };
}

// ---------------------------------------------------------------- readers

function sheet_(name) {
  var sh = SpreadsheetApp.getActive().getSheetByName(name);
  if (!sh) throw new Error('Missing sheet: ' + name);
  return sh;
}

/** Settings sheet: column A = label, column B = value. */
function readSettings_() {
  var rows = sheet_(CONFIG.SHEETS.SETTINGS).getDataRange().getValues();
  var s = {};
  for (var i = 1; i < rows.length; i++) if (rows[i][0]) s[rows[i][0]] = rows[i][1];
  return s;
}

/** Dashboard KPI table: column A = KPI label, column B = value (rows under the "KPI" header). */
function readKpis_() {
  var rows = sheet_(CONFIG.SHEETS.DASHBOARD).getDataRange().getValues();
  var k = {}, started = false;
  for (var i = 0; i < rows.length; i++) {
    if (rows[i][0] === 'KPI') { started = true; continue; }
    if (started && rows[i][0] !== '' && rows[i][0] !== null) k[rows[i][0]] = rows[i][1];
  }
  return k;
}

/** Map each header of a sheet to its column index. */
function tableOf_(name) {
  var rows = sheet_(name).getDataRange().getValues();
  var head = {};
  rows[0].forEach(function (h, i) { head[h] = i; });
  return { head: head, rows: rows.slice(1) };
}

function getAtRiskLearners_() {
  var t = tableOf_(CONFIG.SHEETS.LEARNERS), h = t.head;
  return t.rows.filter(function (r) { return r[h['Lifecycle Stage']] === 'At-Risk'; })
    .map(function (r) {
      return {
        id: r[h['Learner ID']], name: r[h['Name']], email: r[h['Email']],
        attendance: r[h['Attendance %']], missed: r[h['Missed']], reason: r[h['Risk Reason']]
      };
    });
}

function getCalendarFlags_() {
  var t = tableOf_(CONFIG.SHEETS.CALENDAR), h = t.head;
  return t.rows.filter(function (r) {
    return r[h['Risk Flag']] !== '' && r[h['Risk Flag']] !== null;
  }).map(function (r) {
    return { id: r[h['Session ID']], module: r[h['Module']], planned: r[h['Planned Date']],
             faculty: r[h['Faculty']], flag: r[h['Risk Flag']] };
  });
}

function getOpenIssues_() {
  var t = tableOf_(CONFIG.SHEETS.RISK_LOG), h = t.head;
  return t.rows.filter(function (r) { return r[h['Status']] === 'Open'; })
    .map(function (r) {
      return { id: r[h['Issue ID']], area: r[h['Area']], description: r[h['Description']],
               owner: r[h['Owner']], severity: r[h['Severity']],
               escalated: r[h['Escalated to Delivery Head']] };
    });
}

// ---------------------------------------------------------------- builders

function pct_(x) { return (Math.round(Number(x) * 1000) / 10).toFixed(1) + '%'; }

function fmtDate_(d) {
  return Utilities.formatDate(new Date(d), CONFIG.TIMEZONE, 'dd-MMM-yyyy');
}

function esc_(s) {
  return String(s === null || s === undefined ? '' : s)
    .replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
}

function buildWeeklyReport_() {
  var s = readSettings_(), k = readKpis_();
  var atRisk = getAtRiskLearners_(), flags = getCalendarFlags_(), issues = getOpenIssues_();
  var rag = k['Overall delivery status (RAG)'];
  var week = k['Program week (as of)'];
  var subject = '[' + rag + '] Weekly delivery report: ' + s['Program name'] + ', week ' + week +
                ' (as of ' + fmtDate_(s['As-of date (report date)']) + ')';

  var kpiRows = [
    ['Enrolled', k['Total enrolled learners']],
    ['Onboarding completion', pct_(k['Onboarding completion'])],
    ['Active (on track)', k['Active (on track)']],
    ['At-Risk', k['At-Risk learners']],
    ['Not onboarded', k['Not onboarded']],
    ['Dropped', k['Dropped']],
    ['Avg attendance', pct_(k['Avg attendance (onboarded, not dropped)'])],
    ['Assignment submission rate', pct_(k['Assignment submission rate'])],
    ['Calendar adherence (on time)', pct_(k['Calendar adherence (on time)'])],
    ['Slipped / overdue sessions', k['Slipped sessions'] + ' / ' + k['Overdue sessions']],
    ['Faculty unconfirmed', k['Faculty unconfirmed (lead window)']],
    ['Open issues (escalated)', k['Open issues (Risk Log)'] + ' (' + k['Open issues escalated to Delivery Head'] + ')']
  ];

  var text = [];
  text.push('Hi,', '', 'Weekly delivery status for ' + s['Program name'] + ' (' + s['Partner university'] + ', ' +
            s['Cohort'] + '). Overall status: ' + rag + '.', '', 'KEY METRICS');
  kpiRows.forEach(function (r) { text.push('- ' + r[0] + ': ' + r[1]); });
  text.push('', 'CALENDAR: NEEDS ACTION (' + flags.length + ')');
  flags.forEach(function (f) { text.push('- ' + f.id + ' (' + f.module + ', planned ' + fmtDate_(f.planned) + '): ' + f.flag); });
  text.push('', 'AT-RISK LEARNERS (' + atRisk.length + ')');
  atRisk.forEach(function (l) { text.push('- ' + l.id + ' ' + l.name + ': ' + l.reason); });
  text.push('', 'OPEN ISSUES (' + issues.length + ')');
  issues.forEach(function (i) {
    text.push('- ' + i.id + ' [' + i.severity + (i.escalated === 'Yes' ? ', ESCALATED' : '') + '] ' +
              i.description + ' (owner: ' + i.owner + ')');
  });
  text.push('', 'Reminder emails to At-Risk learners: ' + atRisk.length + ' queued.', '',
            s['Program manager'] + ', Program Manager');

  var html = '<div style="font-family:Arial,sans-serif;font-size:13px;color:#222">' +
    '<h2 style="color:#1F3864;margin-bottom:4px">Weekly delivery report: ' + esc_(s['Program name']) + '</h2>' +
    '<div style="color:#666">' + esc_(s['Partner university']) + ' | ' + esc_(s['Cohort']) + ' | Week ' + esc_(week) +
    ' | As of ' + esc_(fmtDate_(s['As-of date (report date)'])) + '</div>' +
    '<p>Overall status: <b style="padding:2px 8px;background:' +
    (rag === 'Red' ? '#F8CBAD' : rag === 'Amber' ? '#FFE699' : '#C6EFCE') + '">' + esc_(rag) + '</b></p>' +
    '<table cellpadding="6" style="border-collapse:collapse">' +
    kpiRows.map(function (r) {
      return '<tr><td style="border:1px solid #ddd">' + esc_(r[0]) + '</td><td style="border:1px solid #ddd"><b>' +
             esc_(r[1]) + '</b></td></tr>';
    }).join('') + '</table>' +
    section_('Calendar: needs action', flags.map(function (f) {
      return esc_(f.id) + ' (' + esc_(f.module) + ', planned ' + esc_(fmtDate_(f.planned)) + '): <b>' + esc_(f.flag) + '</b>';
    })) +
    section_('At-Risk learners', atRisk.map(function (l) {
      return esc_(l.id) + ' ' + esc_(l.name) + ': ' + esc_(l.reason);
    })) +
    section_('Open issues', issues.map(function (i) {
      return esc_(i.id) + ' [' + esc_(i.severity) + (i.escalated === 'Yes' ? ', <b>escalated</b>' : '') + '] ' +
             esc_(i.description) + ' (owner: ' + esc_(i.owner) + ')';
    })) +
    '<p>' + esc_(s['Program manager']) + ', Program Manager</p></div>';

  return { to: s['Delivery Head email'], subject: subject, body: text.join('\n'), htmlBody: html, type: 'weekly_report' };
}

function section_(title, items) {
  return '<h3 style="color:#1F3864;margin:16px 0 4px">' + esc_(title) + ' (' + items.length + ')</h3>' +
    (items.length ? '<ul>' + items.map(function (x) { return '<li>' + x + '</li>'; }).join('') + '</ul>'
                  : '<p style="color:#666">None</p>');
}

function buildReminder_(l, s) {
  var first = String(l.name).split(' ')[0];
  var body = [
    'Hi ' + first + ',', '',
    'We noticed you may be falling behind in ' + s['Program name'] + ':',
    '- Attendance so far: ' + pct_(l.attendance),
    '- Assignments missed: ' + l.missed, '',
    'You need at least ' + pct_(s['Attendance threshold']) + ' attendance to be eligible for certification.',
    'Reply to this email if anything is getting in the way, and we will help you plan how to catch up.', '',
    s['Program manager'] + ', Program Manager'
  ].join('\n');
  return { to: l.email, subject: 'Checking in: your progress in ' + s['Program name'], body: body,
           type: 'reminder', learnerId: l.id };
}

// ---------------------------------------------------------------- delivery

function deliver_(msg) {
  if (CONFIG.DRY_RUN) {
    logEmail_(msg, 'DRY_RUN (not sent)');
    return 'logged';
  }
  var opts = { to: msg.to, subject: msg.subject, body: msg.body };
  if (msg.htmlBody) opts.htmlBody = msg.htmlBody;
  MailApp.sendEmail(opts);
  logEmail_(msg, 'SENT');
  return 'sent';
}

function logEmail_(msg, status) {
  var ss = SpreadsheetApp.getActive();
  var sh = ss.getSheetByName(CONFIG.SHEETS.EMAIL_LOG);
  if (!sh) {
    sh = ss.insertSheet(CONFIG.SHEETS.EMAIL_LOG);
    sh.appendRow(['Timestamp', 'Status', 'Type', 'To', 'Subject', 'Body']);
  }
  sh.appendRow([new Date(), status, msg.type, msg.to, msg.subject, msg.body]);
  Logger.log(status + ' | ' + msg.type + ' | ' + msg.to + ' | ' + msg.subject);
}
