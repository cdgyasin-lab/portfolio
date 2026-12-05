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
const DEFAULT_QUOTA = 12;

function setup() {
  const ss = SpreadsheetApp.getActive();
  ensureSheet_(ss, SHEET_REQ, ['Timestamp', 'Email', 'Name', 'Leave Type', 'Start Date', 'End Date', 'Reason', 'Working Days', 'Status', 'Processed']);
  ensureSheet_(ss, SHEET_BAL, ['Email', 'Name', 'Annual Quota', 'Used', 'Remaining']);
  ensureSheet_(ss, SHEET_HOL, ['Date']);
  ensureSheet_(ss, SHEET_SUM, ['Month', 'Leave Type', 'Requests', 'Working Days']);

  const req = ss.getSheetByName(SHEET_REQ);
  const rule = SpreadsheetApp.newDataValidation().requireValueInList(['Pending', 'Approved', 'Rejected'], true).build();
  req.getRange(2, COL.status, req.getMaxRows() - 1, 1).setDataValidation(rule);

  ScriptApp.getProjectTriggers().forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('onFormSubmit').forSpreadsheet(ss).onFormSubmit().create();
  ScriptApp.newTrigger('onStatusEdit').forSpreadsheet(ss).onEdit().create();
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

/** New form response: compute working days and mark as Pending. */
function onFormSubmit(e) {
  const sh = e.range.getSheet();
  if (sh.getName() !== SHEET_REQ) return;
  const row = e.range.getRow();
  const start = sh.getRange(row, COL.start).getValue();
  const end = sh.getRange(row, COL.end).getValue();
  const days = workingDays_(new Date(start), new Date(end));
  sh.getRange(row, COL.days).setValue(days);
  sh.getRange(row, COL.status).setValue(days > 0 ? 'Pending' : 'Rejected');
  if (days <= 0) sh.getRange(row, COL.reason).setNote('Auto-rejected: invalid date range');
}

/** Manager changes Status: process once. */
function onStatusEdit(e) {
  const sh = e.range.getSheet();
  if (sh.getName() !== SHEET_REQ || e.range.getColumn() !== COL.status || e.range.getRow() < 2) return;
  const row = e.range.getRow();
  const status = String(e.value || '');
  const processedCell = sh.getRange(row, COL.processed);
  if (processedCell.getValue() || !['Approved', 'Rejected'].includes(status)) return;

  const lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) return;
  try {
    const v = sh.getRange(row, 1, 1, COL.processed).getValues()[0];
    const email = String(v[COL.email - 1]).trim().toLowerCase();
    const name = v[COL.name - 1];
    const days = Number(v[COL.days - 1]) || 0;

    if (status === 'Approved' && v[COL.type - 1] === 'Annual Leave') {
      const remaining = updateBalance_(email, name, days);
      if (remaining < 0) {
        sh.getRange(row, COL.status).setValue('Rejected');
        updateBalance_(email, name, -days); // roll back
        notify_(email, name, 'Rejected', days, 'Insufficient annual leave balance.');
        processedCell.setValue(new Date());
        return;
      }
    }
    notify_(email, name, status, days, '');
    processedCell.setValue(new Date());
    rebuildSummary();
  } finally {
    lock.releaseLock();
  }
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
    .map(r => r[0]).filter(x => x instanceof Date).map(key_);
}

function key_(d) {
  return Utilities.formatDate(d, Session.getScriptTimeZone(), 'yyyy-MM-dd');
}

/** Add days to Used; create the employee row if missing. Returns Remaining. */
function updateBalance_(email, name, days) {
  const sh = SpreadsheetApp.getActive().getSheetByName(SHEET_BAL);
  const data = sh.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][0]).trim().toLowerCase() === email) {
      const quota = Number(data[i][2]) || DEFAULT_QUOTA;
      const used = (Number(data[i][3]) || 0) + days;
      sh.getRange(i + 1, 4, 1, 2).setValues([[used, quota - used]]);
      return quota - used;
    }
  }
  sh.appendRow([email, name, DEFAULT_QUOTA, days, DEFAULT_QUOTA - days]);
  return DEFAULT_QUOTA - days;
}

function notify_(email, name, status, days, extra) {
  if (!email || email.indexOf('@') < 0) return;
  const subject = 'Leave request ' + status;
  const body = 'Hi ' + name + ',\n\nYour leave request for ' + days + ' working day(s) has been ' +
    status.toLowerCase() + '.' + (extra ? '\n' + extra : '') + '\n\nHR Team';
  MailApp.sendEmail(email, subject, body);
}

/** Rebuild monthly summary by leave type. Can also be run from the menu. */
function rebuildSummary() {
  const ss = SpreadsheetApp.getActive();
  const req = ss.getSheetByName(SHEET_REQ);
  const sum = ss.getSheetByName(SHEET_SUM);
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
  sum.getRange(2, 1, Math.max(sum.getLastRow() - 1, 1), 4).clearContent();
  if (out.length) sum.getRange(2, 1, out.length, 4).setValues(out);
}

function onOpen() {
  SpreadsheetApp.getUi().createMenu('HR Tools')
    .addItem('Rebuild summary', 'rebuildSummary')
    .addItem('Run setup', 'setup')
    .addToUi();
}
