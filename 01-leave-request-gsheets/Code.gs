/**
 * Leave Request Automation for Google Sheets (demo)
 *
 * Flow:
 *   Google Form -> "Requests" sheet -> manager sets Status (Approved/Rejected)
 *   -> employee gets an email, "Balance" sheet is updated, "Summary" is rebuilt.
 *
 * Sheets expected:
 *   Requests: Timestamp | Email | Name | Leave Type | Start Date | End Date | Reason | Working Days | Status | Processed
 *   Balance : Email | Name | Annual Quota | Used | Remaining
 *   Holidays: Date   (one public holiday per row)
 *
 * Setup: Extensions > Apps Script, paste this file, run setup() once and accept permissions.
 */

const SHEET_REQ = 'Requests';
const SHEET_BAL = 'Balance';
const SHEET_HOL = 'Holidays';
const SHEET_SUM = 'Summary';
const COL = { ts: 1, email: 2, name: 3, type: 4, start: 5, end: 6, reason: 7, days: 8, status: 9, processed: 10 };
const REQ_HEADERS = ['Timestamp', 'Email', 'Name', 'Leave Type', 'Start Date', 'End Date', 'Reason', 'Working Days', 'Status', 'Processed'];
const STATUSES = ['Pending', 'Approved', 'Rejected'];
const DECISIONS = ['Approved', 'Rejected'];
const ANNUAL_LEAVE = 'Annual Leave';
const DEFAULT_QUOTA = 12;
const TRIGGER_HANDLERS = ['onFormSubmit', 'onStatusEdit'];

function setup() {
  const ss = SpreadsheetApp.getActive();
  const req = ensureSheet_(ss, SHEET_REQ, REQ_HEADERS);
  ensureSheet_(ss, SHEET_BAL, ['Email', 'Name', 'Annual Quota', 'Used', 'Remaining']);
  ensureSheet_(ss, SHEET_HOL, ['Date']);
  ensureSheet_(ss, SHEET_SUM, ['Month', 'Leave Type', 'Requests', 'Working Days']);

  // A sheet created by Google Forms only has the form columns: add the missing helper headers.
  const header = req.getRange(1, 1, 1, REQ_HEADERS.length).getValues()[0];
  REQ_HEADERS.forEach((h, i) => { if (!header[i]) req.getRange(1, i + 1).setValue(h); });
  req.getRange(1, 1, 1, REQ_HEADERS.length).setFontWeight('bold');

  if (req.getMaxRows() > 1) req.getRange(2, COL.status, req.getMaxRows() - 1, 1).setDataValidation(statusRule_());

  // Replace only this script's own triggers, so other automations in the project keep working.
  ScriptApp.getProjectTriggers()
    .filter(t => TRIGGER_HANDLERS.includes(t.getHandlerFunction()))
    .forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('onFormSubmit').forSpreadsheet(ss).onFormSubmit().create();
  ScriptApp.newTrigger('onStatusEdit').forSpreadsheet(ss).onEdit().create();

  if (ss.getSpreadsheetTimeZone() !== Session.getScriptTimeZone()) {
    toast_('Time zone mismatch: spreadsheet is ' + ss.getSpreadsheetTimeZone() + ', script is ' +
      Session.getScriptTimeZone() + '. Set both to the same zone (Apps Script > Project Settings) or dates may shift by one day.');
  }
}

function ensureSheet_(ss, name, headers) {
  const sh = ss.getSheetByName(name) || ss.insertSheet(name);
  if (sh.getLastRow() === 0) {
    sh.appendRow(headers);
    sh.getRange(1, 1, 1, headers.length).setFontWeight('bold');
    sh.setFrozenRows(1);
  }
  return sh;
}

function statusRule_() {
  return SpreadsheetApp.newDataValidation().requireValueInList(STATUSES, true).build();
}

/** New form response: compute working days and mark as Pending, or reject an invalid date range. */
function onFormSubmit(e) {
  const sh = e.range.getSheet();
  if (sh.getName() !== SHEET_REQ) return;
  const row = e.range.getRow();
  const v = sh.getRange(row, 1, 1, COL.processed).getValues()[0];
  const days = workingDays_(new Date(v[COL.start - 1]), new Date(v[COL.end - 1]));
  sh.getRange(row, COL.days).setValue(days);
  const statusCell = sh.getRange(row, COL.status);
  statusCell.setDataValidation(statusRule_()); // rows added by the form may sit below the validated range

  if (days > 0) {
    statusCell.setValue('Pending');
    return;
  }
  statusCell.setValue('Rejected');
  sh.getRange(row, COL.reason).setNote('Auto-rejected: no working days in the requested date range');
  markProcessed_(sh, row, 'Rejected');
  safeNotify_(normEmail_(v[COL.email - 1]), v[COL.name - 1], 'Rejected', 0,
    'The dates contain no working days or the end date is before the start date. Please check the dates and submit again.');
}

/** Manager edits Status (one cell or a pasted block): process every affected row once. */
function onStatusEdit(e) {
  const r = e.range;
  const sh = r.getSheet();
  if (sh.getName() !== SHEET_REQ) return;
  if (r.getColumn() > COL.status || r.getLastColumn() < COL.status || r.getLastRow() < 2) return;
  processRows_(sh, Math.max(r.getRow(), 2), r.getLastRow());
}

/** Menu action: process every decided row that is not processed yet (e.g. after a busy lock or an email error). */
function processDecided() {
  const sh = SpreadsheetApp.getActive().getSheetByName(SHEET_REQ);
  if (sh && sh.getLastRow() >= 2) processRows_(sh, 2, sh.getLastRow());
}

function processRows_(sh, first, last) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(30000)) {
    toast_('Another approval is running. Wait a moment, then use HR Tools > Process decided requests.');
    return;
  }
  try {
    let changed = false;
    for (let row = first; row <= last; row++) changed = processRow_(sh, row) || changed;
    if (changed) rebuildSummary();
  } finally {
    lock.releaseLock();
  }
}

/** Returns true when the row was processed now. Runs inside the script lock. */
function processRow_(sh, row) {
  const v = sh.getRange(row, 1, 1, COL.processed).getValues()[0];
  const status = String(v[COL.status - 1]).trim();

  if (v[COL.processed - 1]) {
    // Already decided and emailed: a later change would leave the balance and the email out of step.
    const decided = sh.getRange(row, COL.processed).getNote();
    if (decided && status !== decided) {
      sh.getRange(row, COL.status).setValue(decided);
      toast_('Row ' + row + ' was already ' + decided.toLowerCase() + ' and the employee was emailed. Status restored. ' +
        'To reverse a decision, adjust the Balance sheet and inform the employee manually.');
    }
    return false;
  }
  if (!DECISIONS.includes(status)) return false;

  const email = normEmail_(v[COL.email - 1]);
  const name = v[COL.name - 1];
  const days = Number(v[COL.days - 1]) || 0;
  let decision = status;
  let extra = '';

  if (status === 'Approved' && String(v[COL.type - 1]).trim() === ANNUAL_LEAVE) {
    const result = applyAnnualLeave_(email, name, days);
    if (!result.ok) {
      decision = 'Rejected';
      extra = 'Insufficient annual leave balance (remaining: ' + result.remaining + ' day(s)).';
      sh.getRange(row, COL.status).setValue(decision);
    }
  }
  // Mark first, email second: a failed email must never cause a second balance deduction on retry.
  markProcessed_(sh, row, decision);
  safeNotify_(email, name, decision, days, extra);
  return true;
}

function markProcessed_(sh, row, decision) {
  sh.getRange(row, COL.processed).setValue(new Date()).setNote(decision);
}

/** Count Monday-Friday dates between start and end inclusive, excluding holidays. */
function workingDays_(start, end) {
  if (isNaN(start) || isNaN(end) || end < start) return 0;
  const holidays = new Set(getHolidays_());
  let count = 0;
  const d = new Date(start.getFullYear(), start.getMonth(), start.getDate());
  const last = new Date(end.getFullYear(), end.getMonth(), end.getDate());
  while (d <= last) {
    const dow = d.getDay();
    if (dow !== 0 && dow !== 6 && !holidays.has(key_(d))) count++;
    d.setDate(d.getDate() + 1);
  }
  return count;
}

function getHolidays_() {
  const sh = SpreadsheetApp.getActive().getSheetByName(SHEET_HOL);
  if (!sh || sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues()
    .map(r => r[0]).filter(x => x instanceof Date).map(x => key_(x));
}

function key_(d) {
  return Utilities.formatDate(d, Session.getScriptTimeZone(), 'yyyy-MM-dd');
}

function normEmail_(x) {
  return String(x || '').trim().toLowerCase();
}

/**
 * Deduct approved annual leave if the balance allows it. Creates the employee row if missing.
 * A blank quota means DEFAULT_QUOTA; a quota of 0 stays 0 (e.g. employees not yet entitled).
 */
function applyAnnualLeave_(email, name, days) {
  const sh = SpreadsheetApp.getActive().getSheetByName(SHEET_BAL);
  const data = sh.getDataRange().getValues();
  let i = data.findIndex((r, idx) => idx > 0 && normEmail_(r[0]) === email);
  if (i < 0) {
    sh.appendRow([email, name, DEFAULT_QUOTA, 0, DEFAULT_QUOTA]);
    data.push([email, name, DEFAULT_QUOTA, 0, DEFAULT_QUOTA]);
    i = data.length - 1;
  }
  const rawQuota = data[i][2];
  const quota = rawQuota === '' || !isFinite(Number(rawQuota)) ? DEFAULT_QUOTA : Number(rawQuota);
  const used = Number(data[i][3]) || 0;
  const remaining = quota - used;
  if (days > remaining) return { ok: false, remaining: remaining };
  sh.getRange(i + 1, 4, 1, 2).setValues([[used + days, remaining - days]]);
  return { ok: true, remaining: remaining - days };
}

function safeNotify_(email, name, status, days, extra) {
  try {
    notify_(email, name, status, days, extra);
  } catch (err) {
    toast_('Decision saved, but the email to ' + email + ' failed: ' + err.message);
  }
}

function notify_(email, name, status, days, extra) {
  if (!email || email.indexOf('@') < 0) return;
  const subject = 'Leave request ' + status;
  const body = 'Hi ' + (name || 'there') + ',\n\nYour leave request for ' + days + ' working day(s) has been ' +
    status.toLowerCase() + '.' + (extra ? '\n' + extra : '') + '\n\nHR Team';
  MailApp.sendEmail(email, subject, body);
}

function toast_(msg) {
  SpreadsheetApp.getActive().toast(msg, 'HR Tools', 10);
}

/** Rebuild monthly summary (by start date month) and leave type. Can also be run from the menu. */
function rebuildSummary() {
  const ss = SpreadsheetApp.getActive();
  const req = ss.getSheetByName(SHEET_REQ);
  const sum = ss.getSheetByName(SHEET_SUM);
  if (sum.getLastRow() > 1) sum.getRange(2, 1, sum.getLastRow() - 1, 4).clearContent();
  if (req.getLastRow() < 2) return;
  const rows = req.getRange(2, 1, req.getLastRow() - 1, COL.processed).getValues();
  const agg = {};
  rows.forEach(r => {
    if (r[COL.status - 1] !== 'Approved' || !(r[COL.start - 1] instanceof Date)) return;
    const k = Utilities.formatDate(r[COL.start - 1], Session.getScriptTimeZone(), 'yyyy-MM') + '|' + r[COL.type - 1];
    agg[k] = agg[k] || [0, 0];
    agg[k][0] += 1;
    agg[k][1] += Number(r[COL.days - 1]) || 0;
  });
  const out = Object.keys(agg).sort().map(k => { const [m, t] = k.split('|'); return [m, t, agg[k][0], agg[k][1]]; });
  if (out.length) sum.getRange(2, 1, out.length, 4).setValues(out);
}

function onOpen() {
  SpreadsheetApp.getUi().createMenu('HR Tools')
    .addItem('Process decided requests', 'processDecided')
    .addItem('Rebuild summary', 'rebuildSummary')
    .addItem('Run setup', 'setup')
    .addToUi();
}
