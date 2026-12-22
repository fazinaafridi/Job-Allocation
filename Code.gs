/**
 * JOB ALLOCATION SYSTEM v2  -  Google Sheets + Apps Script
 * Sheets: Dashboard | Allocate Job | Job Log | Settings | Calc | Travel Payments | Rechedulling Feature and History| Overlapping Jobs email notification
 * Install: Extensions > Apps Script > paste this whole file > Save > reload the Sheet >
 *          menu "Job Allocation > Apply Reschedule update" to place the Submit / Reschedule / Clear buttons.
 */

const SH = { FORM: 'Allocate Job', LOG: 'Job Log', DASH: 'Dashboard', SET: 'Settings', CALC: 'Calc', PAY: 'Travel Payments' };
const BUFFER_MIN = 0;          // minutes needed between two jobs at DIFFERENT campuses (0 = none)
const DAY_START_HOUR = 7;      // day-schedule grid starts at 07:00 and shows 14 hours
const LIST_HEAD = 65;          // dashboard job-list header row
const TYPE_COLORS = ['#f4b400', '#7b61ff', '#1a9bd7', '#20c997', '#ef6c00', '#8d6e63', '#e64980', '#495057'];
const LOG_HEAD = ['Job ID','Assigned To','Job Type','Start','End','Description','Campus','Travel Required',
                  'Travel From','Travel To','Working Hours','Created At','Created By','Status','Type Code','PR #',
                  'Distance (KM)','Rate per KM','Travel Amount','Delay Minutes','Delay Reason','Revised End','Delay Reported At',
                  'Actual Start','Actual End','Work Completed','Completion Status','Completed By','Completed At','Campus Confirmation','Campus Confirmed By','Campus Confirmed At','Campus Remarks','B&M Confirmation','B&M Confirmed By','B&M Confirmed At','B&M Remarks'];
const LG = (col) => "'Job Log'!$" + col + '$2:$' + col + '$5000';   // bounded Job Log column reference
const FMT_DT = 'dd-mmm-yyyy hh:mm';
const MODE_RESCHEDULE = 'Reschedule Existing Job';
// Explicit fallback for email deep links if Apps Script does not return the deployment URL.
const WEB_APP_URL = 'https://script.google.com/a/macros/hhs.edu.pk/s/AKfycby-KLdYol_UeL_AYabNHZiRWRnuaeD2Mx7SYLquBqmm_WEou5KSuhxYzF3j0p0FCydHxg/exec';
const NAVY = '#14213d', BLUE = '#2a6fdb', SOFT = '#eef2f9';

const DEFAULTS = {
  staff: ['Naeem', 'Melvin', 'Imran', 'Hasan', 'Fazal'],
  types: [['Electrical Work','EL'], ['Generator Repair & Maintenance','GN'], ['Plumbing Work','PL'],
          ['AC Repair & Maintenance','AC'], ['Welding Work','WL'], ['Carpenter Work','CP']],
  campuses: ['GUL High School','GUL PP','GUL Preschool','Johar','OLC','OLG','OLN','Society Campus','IMC Jamshed',
             'IMC PECHS','TLC','OLS','OLS Snr School & College','Head Office','HDC','Fast Track','Scheme 33 Campus','Hansa'],
  emails: ['shahzeel.gohar@hhs.edu.pk', 'saad.maqsood@hhs.edu.pk']
};

const tz_ = () => SpreadsheetApp.getActive().getSpreadsheetTimeZone();
const fmt_ = (d) => Utilities.formatDate(new Date(d), tz_(), 'dd-MMM-yyyy HH:mm');
const esc_ = (s) => String(s == null ? '' : s).replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;');
const blob_ = (k) => Utilities.newBlob(Utilities.base64Decode(BTN[k]), 'image/png', k + '.png');

/* ============================== MENU ============================== */
function onOpen() {
  SpreadsheetApp.getUi().createMenu('Job Allocation')
    .addItem('Submit Job', 'submitJob')
    .addItem('Clear Form', 'clearForm')
    .addSeparator()
    .addItem('View Description of selected job', 'viewDescription')
    .addItem('Cancel selected job (in Job Log)', 'cancelSelectedJob')
    .addSeparator()
    .addItem('Reset Dashboard filters', 'resetFilters')
    .addItem('Refresh charts & lists', 'rebuildAnalytics')
    .addSeparator()
    .addItem('Apply PR # update (keeps existing jobs)', 'addPRSupport')
    .addItem('Apply Travel Payment update (keeps existing jobs)', 'addTravelSupport')
    .addItem('Apply Reschedule update (keeps existing jobs)', 'addRescheduleSupport')
    .addItem('Apply Completion & Confirmation update (keeps existing jobs)', 'addCompletionSupport')
    .addItem('Apply Office Hours update (recounts working hours)', 'addOfficeHoursSupport')
    .addItem('Refresh Travel Payments report', 'refreshTravelPayments')
    .addItem('Setup (first time only)', 'setup')
    .addItem('Install daily 7am email digest', 'installDigestTrigger')
    .addItem('Restore buttons', 'ensureButtons')
    .addToUi();
  ensureButtons();
}

/* ============================== SETUP ============================== */
function setup() {
  const ss = SpreadsheetApp.getActive();
  const get = (n) => ss.getSheetByName(n) || ss.insertSheet(n);
  const settings = get(SH.SET), log = get(SH.LOG), form = get(SH.FORM), dash = get(SH.DASH), calc = get(SH.CALC), pay = get(SH.PAY);
  buildSettings_(settings);
  buildLog_(log);
  buildForm_(form);
  buildDashboard_(dash);
  buildTravelPayments_();
  rebuildAnalytics();
  [SH.DASH, SH.FORM, SH.LOG, SH.SET, SH.CALC, SH.PAY].forEach((n, i) => { ss.setActiveSheet(ss.getSheetByName(n)); ss.moveActiveSheet(i + 1); });
  settings.setTabColor('#868e96'); log.setTabColor('#868e96'); calc.setTabColor('#ced4da'); pay.setTabColor('#f08c00');
  form.setTabColor('#1b9e5a'); dash.setTabColor(BLUE);
  installEditTrigger_();
  ss.setActiveSheet(dash);
  SpreadsheetApp.getUi().alert('Setup complete ✔\n\nDashboard, form, log and settings are ready.\nEdit the lists on the Settings sheet any time – dropdowns and charts update automatically.');
}

/* Upgrade an existing installation to the PR # version WITHOUT deleting any jobs in the Job Log */
function addPRSupport() {
  const ss = SpreadsheetApp.getActive(), log = ss.getSheetByName(SH.LOG);
  log.getRange('P1').setValue('PR #').setFontWeight('bold').setBackground(NAVY).setFontColor('#fff');
  log.getRange('P:P').setNumberFormat('@'); log.setColumnWidth(16, 120);
  buildForm_(ss.getSheetByName(SH.FORM));
  buildDashboard_(ss.getSheetByName(SH.DASH));
  rebuildAnalytics();
  installEditTrigger_();
  ss.setActiveSheet(ss.getSheetByName(SH.DASH));
  SpreadsheetApp.getUi().alert('PR # added to the form, Job Log, dashboard filters, list, charts and emails. Existing jobs were kept (they show as "No PR").');
}

/* Apply travel distance/rate/payment columns to an existing spreadsheet without deleting old jobs. */
function addTravelSupport() {
  const ss = SpreadsheetApp.getActive();
  const log = ss.getSheetByName(SH.LOG);
  const settings = ss.getSheetByName(SH.SET);
  if (!log || !settings) throw new Error('Run the existing Setup first, then apply this update.');

  // Add/refresh only the new columns. Existing Job Log rows in A:P are preserved.
  log.getRange('Q1:W1').setValues([['Distance (KM)', 'Rate per KM', 'Travel Amount', 'Delay Minutes', 'Delay Reason', 'Revised End', 'Delay Reported At']])
    .setFontWeight('bold').setBackground(NAVY).setFontColor('#fff');
  log.getRange('Q:Q').setNumberFormat('0.00');
  log.getRange('R:S').setNumberFormat('"Rs. " #,##0.00');
  log.setColumnWidth(17, 125); log.setColumnWidth(18, 120); log.setColumnWidth(19, 135);
  log.getRange('V:W').setNumberFormat(FMT_DT);
  log.setColumnWidth(20, 110); log.setColumnWidth(21, 280); log.setColumnWidth(22, 155); log.setColumnWidth(23, 155);


  settings.getRange('G1').setValue('Rate per KM').setBackground(NAVY).setFontColor('#fff').setFontWeight('bold');
  settings.getRange('K1').setValue('Staff Email (optional)').setBackground(NAVY).setFontColor('#fff').setFontWeight('bold');
  settings.setColumnWidth(11, 240);
  settings.setColumnWidth(7, 120);
  settings.getRange('G2:G100').setNumberFormat('"Rs. " #,##0.00');
  settings.getRange('L1').setValue('How to use: add/edit names in columns A–G. Enter each job type rate per KM in column G on the same row as its job type in column B. Columns H–J are automatic.')
    .setFontColor('#555').setFontStyle('italic');

  buildForm_(ss.getSheetByName(SH.FORM));
  buildDashboard_(ss.getSheetByName(SH.DASH));
  buildTravelPayments_();
  rebuildAnalytics();
  installEditTrigger_();
  SpreadsheetApp.getUi().alert(
    'Travel payment update applied. Existing jobs were preserved.\\n\\n' +
    'Enter a rate per KM in Settings column G on the same row as each job type. ' +
    'Older jobs will not have distance/payment values unless you fill them in manually.'
  );
}

/* Prepare rescheduling history support without rebuilding/deleting job records. */
function addRescheduleSupport() {
  const ss = SpreadsheetApp.getActive(), log = ss.getSheetByName(SH.LOG);
  if (!log) throw new Error('Job Log sheet not found.');
  getHistorySheet_();
  buildForm_(ss.getSheetByName(SH.FORM));
  installEditTrigger_();
  SpreadsheetApp.getUi().alert('Reschedule is now available from the RESCHEDULE JOB button (or the dropdown beside the Job Allocation heading) on the Allocate Job sheet. Existing jobs and travel-payment fields were preserved.');
}

function installEditTrigger_() {
  ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === 'handleEdit').forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('handleEdit').forSpreadsheet(SpreadsheetApp.getActive()).onEdit().create();
}

/* Runs on every edit (installable trigger): keeps charts in sync with Settings & Dashboard filters */
function handleEdit(e) {
  if (!e || !e.range) return;
  const name = e.range.getSheet().getName();
  if (name === SH.SET) rebuildAnalytics();
  else if (name === SH.DASH && e.range.getRow() === 5) updateDailyChart_();
  else if (name === SH.FORM) {
    const f = e.range.getSheet();
    if (e.range.getA1Notation() === 'E1') {
      if (String(e.range.getValue()) === MODE_RESCHEDULE) setFormRescheduleMode_(f);
      else buildForm_(f, true); // switching back clears reschedule-only values and restores allocation layout
      return;
    }
    if (String(f.getRange('E1').getValue()) === MODE_RESCHEDULE && e.range.getA1Notation() === 'C4') {
      populateRescheduleDetails_(f, String(e.range.getValue() || ''));
      return;
    }
    if (String(f.getRange('E1').getValue()) !== MODE_RESCHEDULE && e.range.getRow() === 10 && e.range.getColumn() >= 3 && e.range.getColumn() <= 5) {
      const has = String(f.getRange('C10').getValue() || '').trim() !== '';
      f.getRange('B13').setValue(has ? '✔ Description saved – now press SUBMIT JOB' : 'Status: ready')
        .setFontColor(has ? '#1b7f3b' : '#000');
    }
  }
}

/* ------------------------------ Settings ------------------------------ */
function buildSettings_(s) {
  s.clear(); s.setHiddenGridlines(false);
  s.getRange('A1:G1').setValues([['Staff','Job Types','Code (2 letters)','Campuses','Time Options (dropdown)','Notification Emails','Rate per KM']]);
  s.getRange('H1:J1').setValues([['AUTO: Persons','AUTO: Job Types','AUTO: Campuses']]);
  s.getRange('K1').setValue('Staff Email (optional)').setBackground(NAVY).setFontColor('#fff').setFontWeight('bold');
  s.getRange('A1:G1').setBackground(NAVY).setFontColor('#fff').setFontWeight('bold');
  s.getRange('H1:J1').setBackground('#adb5bd').setFontColor('#fff').setFontWeight('bold');
  s.getRange('A2:A' + (1 + DEFAULTS.staff.length)).setValues(DEFAULTS.staff.map(x => [x]));
  s.getRange('B2:C' + (1 + DEFAULTS.types.length)).setValues(DEFAULTS.types);
  s.getRange('D2:D' + (1 + DEFAULTS.campuses.length)).setValues(DEFAULTS.campuses.map(x => [x]));
  s.getRange('F2:F' + (1 + DEFAULTS.emails.length)).setValues(DEFAULTS.emails.map(x => [x]));
  // time options as TEXT, every 30 min from 05:00 AM to 11:30 PM
  const times = [];
  for (let m = 5 * 60; m <= 23 * 60 + 30; m += 30) {
    const h = Math.floor(m / 60), mm = m % 60, h12 = h % 12 === 0 ? 12 : h % 12;
    times.push([('0' + h12).slice(-2) + ':' + ('0' + mm).slice(-2) + (h < 12 ? ' AM' : ' PM')]);
  }
  s.getRange('E2:E100').setNumberFormat('@');
  s.getRange('E2:E' + (1 + times.length)).setValues(times);
  // auto lists used by Dashboard dropdowns ("All" + current entries)
  s.getRange('H2').setFormula('=IFERROR({"All";FILTER($A$2:$A$100,$A$2:$A$100<>"")},"All")');
  s.getRange('I2').setFormula('=IFERROR({"All";FILTER($B$2:$B$100,$B$2:$B$100<>"")},"All")');
  s.getRange('J2').setFormula('=IFERROR({"All";FILTER($D$2:$D$100,$D$2:$D$100<>"")},"All")');
  s.getRange('H2:J100').setFontColor('#868e96');
  s.setColumnWidths(1, 1, 130); s.setColumnWidth(2, 250); s.setColumnWidth(3, 120); s.setColumnWidth(4, 210);
  s.setColumnWidth(5, 190); s.setColumnWidth(6, 250); s.setColumnWidth(7, 120); s.setColumnWidths(8, 3, 190); s.setColumnWidth(11, 240);
  s.getRange('G2:G100').setNumberFormat('"Rs. " #,##0.00');
  s.setFrozenRows(1);
  s.getRange('L1').setValue('How to use: add/edit names in columns A–G. Enter each job type rate per KM in column G on the same row as its job type in column B. Columns H–J are automatic – do not edit.')
    .setFontColor('#555').setFontStyle('italic');
}

/* ------------------------------ Job Log ------------------------------ */
function buildLog_(l) {
  l.clear();
  l.getRange(1, 1, 1, LOG_HEAD.length).setValues([LOG_HEAD]).setFontWeight('bold').setBackground(NAVY).setFontColor('#fff');
  l.getRange('A1').setNote('To reschedule an active job scheduled today or later, use the RESCHEDULE JOB button on the Allocate Job sheet. The existing Job ID is retained.');
  l.setFrozenRows(1);
  l.getRange('D:E').setNumberFormat(FMT_DT); l.getRange('L:L').setNumberFormat(FMT_DT); l.getRange('P:P').setNumberFormat('@');
  l.getRange('Q:Q').setNumberFormat('0.00'); l.getRange('R:S').setNumberFormat('"Rs. " #,##0.00'); l.getRange('V:W').setNumberFormat(FMT_DT);
  l.setColumnWidths(1, LOG_HEAD.length, 120); l.setColumnWidth(3, 210); l.setColumnWidth(6, 320); l.setColumnWidth(7, 170);
  const p = l.protect().setDescription('Edit through the form only'); p.setWarningOnly(true);
}

/* ------------------------------ Allocate Job (form) ------------------------------ */
function buildForm_(f, keepButtons) {
  f.clear(); f.clearConditionalFormatRules(); f.setHiddenGridlines(true);
  if (!keepButtons) f.getImages().forEach(i => i.remove());
  f.getRange('A1:H40').breakApart();
  f.setColumnWidth(1, 20); f.setColumnWidth(2, 175); f.setColumnWidth(3, 235); f.setColumnWidth(4, 190); f.setColumnWidth(5, 235);
  f.getRange('A1:F30').setFontFamily('Roboto').setVerticalAlignment('middle');

  f.getRange('B1:D1').merge().setValue('JOB ALLOCATION').setBackground(NAVY).setFontColor('#fff').setFontSize(20).setFontWeight('bold')
    .setHorizontalAlignment('left').setVerticalAlignment('middle');
  f.getRange('E1').setValue('Allocate New Job').setFontSize(10).setBackground('#ffffff').setFontColor(NAVY).setFontWeight('bold')
    .setHorizontalAlignment('center').setVerticalAlignment('middle').setBorder(true,true,true,true,true,true,BLUE,SpreadsheetApp.BorderStyle.SOLID)
    .setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(['Allocate New Job', MODE_RESCHEDULE], true).setAllowInvalid(false).build())
    .setNote('Choose whether this form is allocating a new job or rescheduling an existing job.');
  f.getRange('B2:E2').merge().setValue('Fill in the details, type the job description in the box, then press SUBMIT JOB.')
    .setFontColor('#6c757d').setFontStyle('italic');
  f.setRowHeight(1, 56); f.setRowHeight(2, 28); f.setRowHeight(3, 10);

  const labels = [['Assigned To *','Job Type *'], ['Campus (work location) *','Travel Required? *'],
                  ['Start Date *','Start Time *'], ['Completion Date *','Completion Time *'], ['Travel From','Travel To']];
  labels.forEach((p, i) => {
    f.getRange(4 + i, 2).setValue(p[0]); f.getRange(4 + i, 4).setValue(p[1]); f.setRowHeight(4 + i, 36);
  });
  f.getRange('B9').setValue('PR # (optional)'); f.setRowHeight(9, 36);
  f.getRange('D9').setValue('Distance (KM) *');
  f.getRange('B10').setValue('Job Description *'); f.setRowHeight(10, 120);
  f.getRange('C10:E10').merge().setWrap(true).setVerticalAlignment('top').setHorizontalAlignment('left');
  ['B4:B10', 'D4:D9'].forEach(a => f.getRange(a).setBackground(SOFT).setFontWeight('bold').setFontColor('#243b63'));
  ['C4:C8', 'E4:E8', 'C9', 'E9', 'C10:E10'].forEach(a => f.getRange(a).setBackground('#fff')
    .setBorder(true, true, true, true, true, true, '#9fb3d1', SpreadsheetApp.BorderStyle.SOLID));
  f.getRange('C4:E10').setFontSize(11);
  f.getRange('C9').setNumberFormat('@').setHorizontalAlignment('left');
  f.getRange('E9').setNumberFormat('0.00').setHorizontalAlignment('left');
  f.getRange('E9').setDataValidation(SpreadsheetApp.newDataValidation().requireNumberGreaterThan(0).setAllowInvalid(false).setHelpText('Enter the total travel distance in kilometres. Required only when Travel Required is Yes.').build());
  f.getRange('C6:C7').setNumberFormat('ddd, dd-mmm-yyyy');
  f.getRange('E6:E7').setNumberFormat('@');
  f.getRange('C4:E8').setHorizontalAlignment('left');

  const list = (a1) => SpreadsheetApp.newDataValidation()
    .requireValueInRange(SpreadsheetApp.getActive().getSheetByName(SH.SET).getRange(a1), true).setAllowInvalid(false).build();
  f.getRange('C4').setDataValidation(list('A2:A100'));
  f.getRange('E4').setDataValidation(list('B2:B100'));
  f.getRange('C5').setDataValidation(list('D2:D100'));
  f.getRange('E5').setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(['Yes', 'No'], true).setAllowInvalid(false).build());
  const cal = SpreadsheetApp.newDataValidation().requireDate().setAllowInvalid(false).setHelpText('Double-click the cell to pick a date from the calendar').build();
  f.getRange('C6:C7').setDataValidation(cal);
  f.getRange('E6:E7').setDataValidation(timeValidation_());
  // Travel locations may be any searched place, not only campus names.
  f.getRange('C8').clearDataValidations();
  f.getRange('E8').clearDataValidations();

  // grey-out travel fields unless Travel = Yes
  f.setConditionalFormatRules([
    SpreadsheetApp.newConditionalFormatRule().whenFormulaSatisfied('=$E$5<>"Yes"')
      .setBackground('#e9ecef').setFontColor('#adb5bd').setRanges([f.getRange('B8:E8'), f.getRange('D9:E9')]).build()
  ]);

  f.setRowHeight(11, 14); f.setRowHeight(12, 56); f.setRowHeight(13, 34);
  f.getRange('B13:E13').merge().setFontWeight('bold').setHorizontalAlignment('left');
  f.getRange('B13').setValue('Status: ready');

  if (!keepButtons) addFormButtons_(f);
}

function addFormButtons_(f) {
  // Three permanent buttons on row 12: Submit (C), Reschedule (D), Clear (E).
  // They are inserted once and are NOT touched when the dropdown mode is switched.
  try {
    f.getImages().forEach(i => i.remove());
    const add = (key, col, row, ox, oy, w, h, fn) => f.insertImage(blob_(key), col, row, ox, oy).setWidth(w).setHeight(h).assignScript(fn);
    add('submit',     3, 12, 12, 6, 180, 44, 'submitJob');
    add('reschedule', 4, 12,  5, 6, 180, 44, 'rescheduleJobButton');
    add('clear',      5, 12, 12, 6, 180, 44, 'clearForm');
  } catch (err) {
    f.getRange('B13').setValue('Button could not be inserted. Use Job Allocation > Restore buttons.');
  }
}

/* Reschedule button: first click switches to reschedule mode (asks first if a new job was being typed), then it saves. */
function rescheduleJobButton() {
  const f = SpreadsheetApp.getActive().getSheetByName(SH.FORM), ui = SpreadsheetApp.getUi();
  if (String(f.getRange('E1').getValue()) !== MODE_RESCHEDULE) {
    const typed = f.getRange('C4:E10').getValues().some(r => r.some(v => String(v).trim() !== ''));
    if (typed && ui.alert('Switch to reschedule mode?', 'Details you typed for a new job will be cleared.', ui.ButtonSet.YES_NO) !== ui.Button.YES) return;
    f.getRange('E1').setValue(MODE_RESCHEDULE);
    setFormRescheduleMode_(f);   // edits made by script do not fire handleEdit
    return;
  }
  submitRescheduleFromForm_(f, ui);   // asks for Yes/No confirmation itself
}

/* Safety net: re-inserts the form buttons only if some are missing. Never called from handleEdit. */
function ensureButtons() {
  try {
    const f = SpreadsheetApp.getActive().getSheetByName(SH.FORM);
    if (f && f.getImages().length < 3) addFormButtons_(f);
  } catch (e) { /* never block the user because of a button */ }
}

function setFormRescheduleMode_(f) {
  // Reuse the same form area and preserve the existing Job Log/travel-payment layout.
  f.getRange('B2:E2').breakApart();
  f.getRange('B2:E2').merge().setValue('Select an existing job, enter its revised start/end schedule, and save it under the same Job ID.')
    .setFontColor('#6c757d').setFontStyle('italic').setWrap(true);
  f.getRange('C8:E8').breakApart(); f.getRange('C9:E9').breakApart();
  f.getRange('B4').setValue('Existing Job ID *'); f.getRange('D4').setValue('Assigned To');
  f.getRange('B5').setValue('Current Start'); f.getRange('D5').setValue('Current End');
  f.getRange('B6').setValue('New Start Date *'); f.getRange('D6').setValue('New Start Time *');
  f.getRange('B7').setValue('New End Date *'); f.getRange('D7').setValue('New End Time *');
  f.getRange('B8').setValue('Reason *'); f.getRange('B9').setValue('Job Type / Campus'); f.getRange('B10').setValue('Job Description');
  f.getRange('C4:E10').clearContent();
  f.getRange('C4:E10').clearDataValidations();
  f.getRange('C4').setNote('Only active jobs that have not started yet are listed.');
  f.getRange('C5').setNumberFormat(FMT_DT); f.getRange('E5').setNumberFormat(FMT_DT);
  f.getRange('C6:C7').setNumberFormat('ddd, dd-mmm-yyyy'); f.getRange('E6:E7').setNumberFormat('@');
  const cal = SpreadsheetApp.newDataValidation().requireDate().setAllowInvalid(false).setHelpText('Choose a date.').build();
  f.getRange('C6:C7').setDataValidation(cal); f.getRange('E6:E7').setDataValidation(timeValidation_());
  const jobs = getEligibleRescheduleJobs().map(j => j.jobId);
  if (jobs.length) f.getRange('C4').setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(jobs, true).setAllowInvalid(false).setHelpText('Select an active job that has not started yet.').build());
  else f.getRange('C4').clearDataValidations().setNote('No active jobs that have not started yet.');
  f.getRange('C8:E8').merge().setWrap(true).setVerticalAlignment('top');
  f.getRange('C9:E9').merge().setWrap(true);
  f.getRange('C10:E10').setWrap(true).setVerticalAlignment('top');
  f.getRange('B4:B10').setBackground(SOFT).setFontWeight('bold').setFontColor('#243b63');
  f.getRange('D4:D7').setBackground(SOFT).setFontWeight('bold').setFontColor('#243b63');
  f.getRange('C4:E10').setFontSize(11);
  ['C4','E4','C5','E5','C6','E6','C7','E7','C8:E8','C9:E9','C10:E10'].forEach(a=>f.getRange(a).setBorder(true,true,true,true,true,true,'#9fb3d1',SpreadsheetApp.BorderStyle.SOLID));
  f.getRange('C4:E10').setBackground('#fff'); f.getRange('B4:B10').setBackground(SOFT); f.getRange('D4:D7').setBackground(SOFT);
  f.setRowHeight(4,36); f.setRowHeight(5,36); f.setRowHeight(6,36); f.setRowHeight(7,36); f.setRowHeight(8,68); f.setRowHeight(9,34); f.setRowHeight(10,72);
  f.setConditionalFormatRules([]);
  f.getRange('B13').setValue('Select a job, set new dates/times and enter a reason.').setFontColor(NAVY);
}

function populateRescheduleDetails_(f, jobId) {
  if (!jobId) { f.getRange('C4:E5').clearContent(); f.getRange('C9:E10').clearContent(); return; }
  const j = getEligibleRescheduleJobs().find(x => x.jobId === jobId);
  if (!j) { f.getRange('C4:E5').clearContent(); f.getRange('C9:E10').clearContent(); f.getRange('B13').setValue('That job is no longer eligible. Refresh the dropdown and try again.').setFontColor('#b91c1c'); return; }
  f.getRange('E4').setValue(j.assigned); f.getRange('C5').setValue(j.startLabel); f.getRange('E5').setValue(j.endLabel);
  f.getRange('C9').setValue([j.jobType,j.campus].filter(Boolean).join(' · ')); f.getRange('C10').setValue(j.description || '—');
  const startDate = Utilities.parseDate(j.startInput.replace('T',' '), tz_(), 'yyyy-MM-dd HH:mm');
  const endDate = Utilities.parseDate(j.endInput.replace('T',' '), tz_(), 'yyyy-MM-dd HH:mm');
  f.getRange('C6').setValue(Utilities.parseDate(j.startInput.slice(0,10), tz_(), 'yyyy-MM-dd')); f.getRange('E6').setValue(Utilities.formatDate(startDate,tz_(),'hh:mm a'));
  f.getRange('C7').setValue(Utilities.parseDate(j.endInput.slice(0,10), tz_(), 'yyyy-MM-dd')); f.getRange('E7').setValue(Utilities.formatDate(endDate,tz_(),'hh:mm a'));
  f.getRange('C8').clearContent(); f.getRange('B13').setValue('Review the job, enter revised times and a reason, then click RESCHEDULE JOB.').setFontColor(NAVY);
}

/* ============================== DASHBOARD ============================== */
function buildDashboard_(d) {
  d.clear(); d.clearConditionalFormatRules(); d.setHiddenGridlines(true);
  d.getImages().forEach(i => i.remove()); d.getCharts().forEach(c => d.removeChart(c));
  d.getRange('A1:Z400').breakApart();
  d.setColumnWidth(1, 16); d.setColumnWidth(2, 130); d.setColumnWidths(3, 14, 82);
  d.getRange('A1:P400').setFontFamily('Roboto').setVerticalAlignment('middle');
  const S = SpreadsheetApp.getActive().getSheetByName(SH.SET);

  // banner
  d.getRange('B1:P1').merge().setValue('JOB ALLOCATION DASHBOARD').setBackground(NAVY).setFontColor('#fff').setFontSize(20).setFontWeight('bold');
  d.getRange('B2:P2').merge().setValue('Choose filters from the dropdowns – KPIs, schedule, charts and list update instantly.')
    .setFontColor('#6c757d').setFontStyle('italic');
  d.setRowHeight(1, 56); d.setRowHeight(2, 26); d.setRowHeight(3, 8);

  // filters (row 4 labels, row 5 inputs)
  const filt = [['B', 'B', 'PERSON'], ['C', 'D', 'JOB TYPE'], ['E', 'G', 'CAMPUS'], ['H', 'I', 'TRAVEL'], ['J', 'K', 'FROM DATE'], ['L', 'M', 'TO DATE'], ['N', 'O', 'PR #']];
  filt.forEach(([a, b, t]) => {
    if (a !== b) { d.getRange(a + '4:' + b + '4').merge(); d.getRange(a + '5:' + b + '5').merge(); }
    d.getRange(a + '4').setValue(t).setFontSize(8).setFontWeight('bold').setFontColor('#6c757d').setVerticalAlignment('bottom');
    d.getRange(a + '5:' + b + '5').setBackground('#fff').setFontSize(11).setFontWeight('bold').setFontColor(NAVY)
      .setBorder(true, true, true, true, null, null, BLUE, SpreadsheetApp.BorderStyle.SOLID_MEDIUM).setHorizontalAlignment('center');
  });
  d.setRowHeight(4, 20); d.setRowHeight(5, 34); d.setRowHeight(6, 10);
  d.getRange('B5').setValue('All'); d.getRange('C5').setValue('All'); d.getRange('E5').setValue('All'); d.getRange('H5').setValue('All');
  d.getRange('N5').setNumberFormat('@').setValue('All');
  d.getRange('J5').setFormula('=TODAY()'); d.getRange('L5').setFormula('=TODAY()+6');
  d.getRange('J5').setNumberFormat('ddd dd-mmm-yy'); d.getRange('L5').setNumberFormat('ddd dd-mmm-yy');
  const dd = (a1) => SpreadsheetApp.newDataValidation().requireValueInRange(S.getRange(a1), true).setAllowInvalid(false).build();
  d.getRange('B5').setDataValidation(dd('H2:H100'));     // auto lists incl. "All"
  d.getRange('C5').setDataValidation(dd('I2:I100'));
  d.getRange('E5').setDataValidation(dd('J2:J100'));
  d.getRange('H5').setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(['All', 'Yes', 'No'], true).setAllowInvalid(false).build());
  d.getRange('N5').setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(['All', 'With PR', 'Without PR'], true)
    .setAllowInvalid(true).setHelpText('Pick All / With PR / Without PR, or type a specific PR number').build());
  const cal = SpreadsheetApp.newDataValidation().requireDate().setAllowInvalid(false).setHelpText('Double-click to pick a date from the calendar').build();
  d.getRange('J5').setDataValidation(cal); d.getRange('L5').setDataValidation(cal);

  // KPI cards (rows 7-8)
  const base = LG('B') + ',Calc!$B$1,' + LG('C') + ',Calc!$B$2,' + LG('G') + ',Calc!$B$3,' + LG('H') + ',Calc!$B$4,' +
               LG('D') + ',">="&Calc!$B$5,' + LG('D') + ',"<"&Calc!$B$6+1,' + LG('N') + ',"Active"' + ',' + LG('P') + ',Calc!$B$7';
  const cards = [
    ['B', 'C', 'TOTAL JOBS',       '=COUNTIFS(' + base + ')', BLUE, '0'],
    ['D', 'F', 'TRAVEL JOBS ✈',    '=COUNTIFS(' + base + ',' + LG('H') + ',"Yes")', '#f08c00', '0'],
    ['G', 'I', 'TOTAL HOURS',      '=SUMIFS(' + LG('K') + ',' + base + ')', '#12b886', '0.0'],
    ['J', 'L', 'AVG HOURS / JOB',  '=IFERROR(SUMIFS(' + LG('K') + ',' + base + ')/COUNTIFS(' + base + '),0)', '#7950f2', '0.0'],
    ['M', 'P', 'PERSONS ENGAGED',  '=SUMPRODUCT((Settings!$A$2:$A$13<>"")*(COUNTIFS(' + LG('B') + ',Settings!$A$2:$A$13,' + base + ')>0))', '#e64980', '0']
  ];
  cards.forEach(([a, b, t, fm, color, nf]) => {
    d.getRange(a + '7:' + b + '7').merge().setValue(t).setBackground(color).setFontColor('#fff').setFontSize(9).setFontWeight('bold')
      .setHorizontalAlignment('center').setVerticalAlignment('bottom');
    d.getRange(a + '8:' + b + '8').merge().setFormula(fm).setBackground(color).setFontColor('#fff').setFontSize(26).setFontWeight('bold')
      .setHorizontalAlignment('center').setNumberFormat(nf);
    d.getRange(a + '7:' + b + '8').setBorder(true, true, true, true, null, null, '#fff', SpreadsheetApp.BorderStyle.SOLID_THICK);
  });
  d.setRowHeight(7, 24); d.setRowHeight(8, 50); d.setRowHeight(9, 12);

  // Day schedule
  d.getRange('B10:E10').merge().setValue('DAY SCHEDULE  –  pick a day ▶').setFontWeight('bold').setFontColor(NAVY).setFontSize(11);
  d.getRange('F10:G10').merge().setFormula('=TODAY()').setNumberFormat('ddd dd-mmm-yy').setBackground('#fff').setFontWeight('bold')
    .setHorizontalAlignment('center').setBorder(true, true, true, true, null, null, BLUE, SpreadsheetApp.BorderStyle.SOLID_MEDIUM)
    .setDataValidation(cal);
  d.getRange('H10:P10').merge().setValue('colour = job type  ·  ✈ = travel job  ·  dark cell with + = several jobs in the same hour')
    .setFontColor('#6c757d').setFontSize(8).setFontStyle('italic').setHorizontalAlignment('right');
  d.setRowHeight(10, 32);
  d.getRange('B11').setValue('Person');
  for (let h = 0; h < 14; h++) d.getRange(11, 3 + h).setValue((DAY_START_HOUR + h) / 24).setNumberFormat('h AM/PM');
  d.getRange('B11:P11').setBackground(NAVY).setFontColor('#fff').setFontWeight('bold').setHorizontalAlignment('center').setFontSize(9);
  d.getRange('B12:B23').setFormulas([...Array(12).keys()].map(i => ['=IF(Settings!A' + (2 + i) + '="","",Settings!A' + (2 + i) + ')']))
    .setFontWeight('bold').setBackground(SOFT).setFontColor('#243b63');
  const cell = '=IF($B12="","",ARRAYFORMULA(TEXTJOIN("+",TRUE,IF((' + LG('B') + '=$B12)*(' + LG('N') + '="Active")*(' + LG('D') +
    '<INT($F$10)+C$11+1/24)*(' + LG('E') + '>INT($F$10)+C$11),' + LG('O') + '&IF(' + LG('H') + '="Yes","✈",""),""))))';
  d.getRange('C12').setFormula(cell);
  d.getRange('C12').copyTo(d.getRange('C12:P23'));
  d.getRange('C12:P23').setHorizontalAlignment('center').setFontSize(9).setFontWeight('bold').setBackground('#f8f9fb')
    .setBorder(true, true, true, true, true, true, '#dee2e6', SpreadsheetApp.BorderStyle.SOLID);
  d.getRange('B12:B23').setBorder(true, true, true, true, true, true, '#dee2e6', SpreadsheetApp.BorderStyle.SOLID);
  for (let r = 12; r <= 23; r++) d.setRowHeight(r, 26);
  d.setRowHeight(11, 26); d.setRowHeight(24, 34); d.setRowHeight(25, 14);

  // Analytics + list titles
  d.getRange('B26:P26').merge().setValue('ANALYTICS  (follows the filters above)').setFontWeight('bold').setFontColor(NAVY).setFontSize(11)
    .setBorder(null, null, true, null, null, null, BLUE, SpreadsheetApp.BorderStyle.SOLID_MEDIUM);
  d.getRange('B64:K64').merge().setValue('JOB LIST  (follows the filters above)  –  click any cell of a job row, then press VIEW DESCRIPTION')
    .setFontWeight('bold').setFontColor(NAVY).setFontSize(11)
    .setBorder(null, null, true, null, null, null, BLUE, SpreadsheetApp.BorderStyle.SOLID_MEDIUM);
  d.setRowHeight(64, 34);
  d.getRange(LIST_HEAD, 2, 1, 14).setValues([['Job ID','PR #','Person','Job Type','Start','End','Campus','Travel','Travel From','Travel To','Hours','Description','Distance (KM)','Travel Pay']])
    .setBackground(NAVY).setFontColor('#fff').setFontWeight('bold').setFontSize(9);
  const c = (col) => LG(col);
  const conds = [
    c('N') + '="Active"',
    '((Dashboard!$B$5="All")+(' + c('B') + '=Dashboard!$B$5)>0)',
    '((Dashboard!$C$5="All")+(' + c('C') + '=Dashboard!$C$5)>0)',
    '((Dashboard!$E$5="All")+(' + c('G') + '=Dashboard!$E$5)>0)',
    '((Dashboard!$H$5="All")+(' + c('H') + '=Dashboard!$H$5)>0)',
    '(((Dashboard!$N$5="All")+((Dashboard!$N$5="With PR")*(' + c('P') + '<>""))+((Dashboard!$N$5="Without PR")*(' + c('P') + '=""))'
      + '+((Dashboard!$N$5<>"All")*(Dashboard!$N$5<>"With PR")*(Dashboard!$N$5<>"Without PR")*((' + c('P') + '&"")=(Dashboard!$N$5&""))))>0)',
    c('D') + '>=INT(Dashboard!$J$5)',
    c('D') + '<INT(Dashboard!$L$5)+1'
  ].join(',');
  d.getRange(LIST_HEAD + 1, 2).setFormula('=IFERROR(SORT(CHOOSECOLS(FILTER(\'Job Log\'!$A$2:$S$5000,' + conds + '),1,16,2,3,4,5,7,8,9,10,11,6,17,19),5,TRUE),"No jobs found for the selected filters")');
  d.getRange(LIST_HEAD + 1, 6, 300, 2).setNumberFormat('dd-mmm hh:mm');
  d.getRange(LIST_HEAD + 1, 2, 300, 12).setFontSize(9).setWrap(true).setVerticalAlignment('middle');
  d.getRange(LIST_HEAD + 1, 13, 300, 1).setFontSize(9).setWrap(false);
  d.getRange(LIST_HEAD + 1, 14, 300, 1).setNumberFormat('0.00');
  d.getRange(LIST_HEAD + 1, 15, 300, 1).setNumberFormat('"Rs. " #,##0.00');

  // buttons
  try {
    d.insertImage(blob_('reset'), 15, 1, 6, 10).setWidth(150).setHeight(36).assignScript('resetFilters');
    d.insertImage(blob_('view'), 12, 64, 6, 2).setWidth(150).setHeight(30).assignScript('viewDescription');
  } catch (e) { /* menu fallback exists */ }
}

function resetFilters() {
  const d = SpreadsheetApp.getActive().getSheetByName(SH.DASH);
  ['B5', 'C5', 'E5', 'H5', 'N5'].forEach(a => d.getRange(a).setValue('All'));
  d.getRange('J5').setFormula('=TODAY()'); d.getRange('L5').setFormula('=TODAY()+6'); d.getRange('F10').setFormula('=TODAY()');
  SpreadsheetApp.flush(); updateDailyChart_();
}

/* ============================== TRAVEL PAYMENT REPORT ============================== */
function buildTravelPayments_() {
  const ss = SpreadsheetApp.getActive();
  const sh = ss.getSheetByName(SH.PAY) || ss.insertSheet(SH.PAY);
  const old = {
    dayValue: sh.getRange('B2').getValue(),
    weekStartValue: sh.getRange('G2').getValue(),
    weekEndValue: sh.getRange('I2').getValue(),
    monthStartValue: sh.getRange('L2').getValue(),
    monthEndValue: sh.getRange('N2').getValue()
  };
  sh.clear();
  sh.setHiddenGridlines(true);
  sh.setColumnWidths(1, 14, 115);
  sh.setColumnWidth(1, 150); sh.setColumnWidth(6, 150); sh.setColumnWidth(11, 150);
  sh.getRange('A1:D1').merge().setValue('DAILY TRAVEL PAYMENTS');
  sh.getRange('F1:I1').merge().setValue('WEEKLY TRAVEL PAYMENTS');
  sh.getRange('K1:N1').merge().setValue('MONTHLY TRAVEL PAYMENTS');
  ['A1:D1','F1:I1','K1:N1'].forEach(a => sh.getRange(a).setBackground(NAVY).setFontColor('#fff').setFontWeight('bold').setFontSize(12).setHorizontalAlignment('center'));
  // Use actual date values (not formulas) so users can pick ANY date from the calendar.
  const today = new Date(); today.setHours(0, 0, 0, 0);
  const validDate = v => v instanceof Date && !isNaN(v.getTime());
  const monday = new Date(today); monday.setDate(monday.getDate() - ((monday.getDay() + 6) % 7));
  const firstOfMonth = new Date(today.getFullYear(), today.getMonth(), 1);
  const lastOfMonth = new Date(today.getFullYear(), today.getMonth() + 1, 0);
  sh.getRange('A2').setValue('Date');
  sh.getRange('B2').setValue(validDate(old.dayValue) ? old.dayValue : today).setNumberFormat('dd-mmm-yyyy');
  sh.getRange('F2').setValue('Week Start');
  sh.getRange('G2').setValue(validDate(old.weekStartValue) ? old.weekStartValue : monday).setNumberFormat('dd-mmm-yyyy');
  sh.getRange('H2').setValue('Week End');
  const defaultWeekEnd = new Date(validDate(old.weekStartValue) ? old.weekStartValue : monday);
  defaultWeekEnd.setDate(defaultWeekEnd.getDate() + 6);
  sh.getRange('I2').setValue(validDate(old.weekEndValue) ? old.weekEndValue : defaultWeekEnd).setNumberFormat('dd-mmm-yyyy');
  sh.getRange('K2').setValue('Month Start');
  sh.getRange('L2').setValue(validDate(old.monthStartValue) ? old.monthStartValue : firstOfMonth).setNumberFormat('dd-mmm-yyyy');
  sh.getRange('M2').setValue('Month End');
  sh.getRange('N2').setValue(validDate(old.monthEndValue) ? old.monthEndValue : lastOfMonth).setNumberFormat('dd-mmm-yyyy');
  const datePicker = SpreadsheetApp.newDataValidation().requireDate().setAllowInvalid(false)
    .setHelpText('Select this cell and use the calendar picker to choose a date.').build();
  ['B2', 'G2', 'I2', 'L2', 'N2'].forEach(a => sh.getRange(a).setDataValidation(datePicker));
  ['A2:B2','F2:G2','H2:I2','K2:L2','M2:N2'].forEach(a => sh.getRange(a).setBackground(SOFT).setFontWeight('bold'));
  const head = ['Staff','Travel Jobs','Total KM','Amount Payable'];
  sh.getRange('A4:D4').setValues([head]); sh.getRange('F4:I4').setValues([head]); sh.getRange('K4:N4').setValues([head]);
  ['A4:D4','F4:I4','K4:N4'].forEach(a => sh.getRange(a).setBackground('#dbe5f5').setFontWeight('bold').setWrap(true));
  const formulas = [];
  for (let i = 0; i < 99; i++) {
    const row = 5 + i, settingsRow = 2 + i;
    formulas.push([
      '=IF(Settings!A' + settingsRow + '="","",Settings!A' + settingsRow + ')',
      '=IF($A' + row + '="","",COUNTIFS(' + LG('B') + ',$A' + row + ',' + LG('H') + ',"Yes",' + LG('N') + ',"Active",' + LG('D') + ',">="&$B$2,' + LG('D') + ',"<"&$B$2+1))',
      '=IF($A' + row + '="","",SUMIFS(' + LG('Q') + ',' + LG('B') + ',$A' + row + ',' + LG('H') + ',"Yes",' + LG('N') + ',"Active",' + LG('D') + ',">="&$B$2,' + LG('D') + ',"<"&$B$2+1))',
      '=IF($A' + row + '="","",SUMIFS(' + LG('S') + ',' + LG('B') + ',$A' + row + ',' + LG('H') + ',"Yes",' + LG('N') + ',"Active",' + LG('D') + ',">="&$B$2,' + LG('D') + ',"<"&$B$2+1))',
      '=IF(Settings!A' + settingsRow + '="","",Settings!A' + settingsRow + ')',
      '=IF($F' + row + '="","",COUNTIFS(' + LG('B') + ',$F' + row + ',' + LG('H') + ',"Yes",' + LG('N') + ',"Active",' + LG('D') + ',">="&$G$2,' + LG('D') + ',"<"&$I$2+1))',
      '=IF($F' + row + '="","",SUMIFS(' + LG('Q') + ',' + LG('B') + ',$F' + row + ',' + LG('H') + ',"Yes",' + LG('N') + ',"Active",' + LG('D') + ',">="&$G$2,' + LG('D') + ',"<"&$I$2+1))',
      '=IF($F' + row + '="","",SUMIFS(' + LG('S') + ',' + LG('B') + ',$F' + row + ',' + LG('H') + ',"Yes",' + LG('N') + ',"Active",' + LG('D') + ',">="&$G$2,' + LG('D') + ',"<"&$I$2+1))',
      '=IF(Settings!A' + settingsRow + '="","",Settings!A' + settingsRow + ')',
      '=IF($K' + row + '="","",COUNTIFS(' + LG('B') + ',$K' + row + ',' + LG('H') + ',"Yes",' + LG('N') + ',"Active",' + LG('D') + ',">="&$L$2,' + LG('D') + ',"<"&$N$2+1))',
      '=IF($K' + row + '="","",SUMIFS(' + LG('Q') + ',' + LG('B') + ',$K' + row + ',' + LG('H') + ',"Yes",' + LG('N') + ',"Active",' + LG('D') + ',">="&$L$2,' + LG('D') + ',"<"&$N$2+1))',
      '=IF($K' + row + '="","",SUMIFS(' + LG('S') + ',' + LG('B') + ',$K' + row + ',' + LG('H') + ',"Yes",' + LG('N') + ',"Active",' + LG('D') + ',">="&$L$2,' + LG('D') + ',"<"&$N$2+1))'
    ]);
  }
  sh.getRange(5, 1, formulas.length, 4).setFormulas(formulas.map(r => r.slice(0,4)));
  sh.getRange(5, 6, formulas.length, 4).setFormulas(formulas.map(r => r.slice(4,8)));
  sh.getRange(5, 11, formulas.length, 4).setFormulas(formulas.map(r => r.slice(8,12)));
  ['C5:C103','G5:G103','L5:L103'].forEach(a => sh.getRange(a).setNumberFormat('0.00'));
  ['D5:D103','I5:I103','N5:N103'].forEach(a => sh.getRange(a).setNumberFormat('"Rs. " #,##0.00'));
  sh.getRange('A104').setValue('TOTAL');
  sh.getRange('B104:D104').setFormulas([['=SUM(B5:B103)','=SUM(C5:C103)','=SUM(D5:D103)']]);
  sh.getRange('F104').setValue('TOTAL');
  sh.getRange('G104:I104').setFormulas([['=SUM(G5:G103)','=SUM(H5:H103)','=SUM(I5:I103)']]);
  sh.getRange('K104').setValue('TOTAL');
  sh.getRange('L104:N104').setFormulas([['=SUM(L5:L103)','=SUM(M5:M103)','=SUM(N5:N103)']]);
  ['A104:D104','F104:I104','K104:N104'].forEach(a => sh.getRange(a).setBackground(SOFT).setFontWeight('bold'));
  ['C104','G104','L104'].forEach(a => sh.getRange(a).setNumberFormat('0.00'));
  ['D104','I104','N104'].forEach(a => sh.getRange(a).setNumberFormat('"Rs. " #,##0.00'));
  sh.getRange('A4:N104').setVerticalAlignment('middle');
  sh.setFrozenRows(4);
}

function rebuildTravelPayments_() {
  const ss = SpreadsheetApp.getActive();
  if (ss.getSheetByName(SH.PAY)) buildTravelPayments_();
}

function refreshTravelPayments() {
  buildTravelPayments_();
  SpreadsheetApp.getUi().alert('Travel Payments report refreshed.');
}

/* ============================== ANALYTICS (Calc sheet + charts + legend) ============================== */
function lastFilled_(sheet, col) {
  const v = sheet.getRange(col + '2:' + col + '100').getValues().map(r => String(r[0]).trim());
  let n = 0; v.forEach((x, i) => { if (x) n = i + 1; }); return n;
}

function rebuildAnalytics() {
  const ss = SpreadsheetApp.getActive();
  const set = ss.getSheetByName(SH.SET), calc = ss.getSheetByName(SH.CALC), dash = ss.getSheetByName(SH.DASH);
  const n = Math.max(1, lastFilled_(set, 'A')), m = Math.max(1, lastFilled_(set, 'B')), k = Math.max(1, lastFilled_(set, 'D'));
  calc.clear();
  calc.getRange('A1:A7').setValues([['Person filter'], ['Type filter'], ['Campus filter'], ['Travel filter'], ['From'], ['To'], ['PR filter']]);
  const wild = (a1) => '=IF(Dashboard!' + a1 + '="All","*",Dashboard!' + a1 + ')';
  calc.getRange('B1:B7').setFormulas([[wild('$B$5')], [wild('$C$5')], [wild('$E$5')], [wild('$H$5')], ['=INT(Dashboard!$J$5)'], ['=INT(Dashboard!$L$5)'],
    ['=IF(Dashboard!$N$5="All","<>@@@",IF(Dashboard!$N$5="With PR","<>",IF(Dashboard!$N$5="Without PR","=",Dashboard!$N$5&"")))']]);
  const base = ',' + LG('G') + ',$B$3,' + LG('H') + ',$B$4,' + LG('D') + ',">="&$B$5,' + LG('D') + ',"<"&$B$6+1,' + LG('N') + ',"Active",' + LG('P') + ',$B$7';

  // 1) person x type matrix  (A10)
  calc.getRange(10, 1).setValue('Person');
  for (let j = 0; j < m; j++) calc.getRange(10, 2 + j).setFormula('=Settings!B' + (2 + j));
  const mat = [];
  for (let i = 0; i < n; i++) {
    const row = ['=Settings!A' + (2 + i)];
    for (let j = 0; j < m; j++) {
      const col = String.fromCharCode(66 + j);
      row.push('=COUNTIFS(' + LG('B') + ',$A' + (11 + i) + ',' + LG('B') + ',$B$1,' + LG('C') + ',' + col + '$10,' + LG('C') + ',$B$2' + base + ')');
    }
    mat.push(row);
  }
  calc.getRange(11, 1, n, m + 1).setFormulas(mat);

  // 2) hours by type (M10)
  calc.getRange('M10:N10').setValues([['Job Type', 'Hours']]);
  calc.getRange(11, 13, m, 2).setFormulas([...Array(m).keys()].map(i => ['=Settings!B' + (2 + i),
    '=SUMIFS(' + LG('K') + ',' + LG('C') + ',M' + (11 + i) + ',' + LG('C') + ',$B$2,' + LG('B') + ',$B$1' + base + ')']));

  // 3) jobs by campus (P10)
  calc.getRange('P10:Q10').setValues([['Campus', 'Jobs']]);
  calc.getRange(11, 16, k, 2).setFormulas([...Array(k).keys()].map(i => ['=Settings!D' + (2 + i),
    '=COUNTIFS(' + LG('G') + ',P' + (11 + i) + ',' + LG('G') + ',$B$3,' + LG('B') + ',$B$1,' + LG('C') + ',$B$2,' + LG('H') + ',$B$4,' +
    LG('D') + ',">="&$B$5,' + LG('D') + ',"<"&$B$6+1,' + LG('N') + ',"Active",' + LG('P') + ',$B$7)']));

  // 4) jobs per day (S10), up to 31 days from the From date
  calc.getRange('S10:T10').setValues([['Date', 'Jobs']]);
  const days = [];
  for (let i = 0; i < 31; i++) {
    days.push(['=TEXT($B$5+' + i + ',"ddd dd-mmm")',
      '=IF($B$5+' + i + '>$B$6,0,COUNTIFS(' + LG('B') + ',$B$1,' + LG('C') + ',$B$2,' + LG('G') + ',$B$3,' + LG('H') + ',$B$4,' +
      LG('D') + ',">="&($B$5+' + i + '),' + LG('D') + ',"<"&($B$5+' + (i + 1) + '),' + LG('N') + ',"Active",' + LG('P') + ',$B$7))']);
  }
  calc.getRange(11, 19, 31, 2).setFormulas(days);
  calc.getRange('A1:A6').setFontWeight('bold');
  calc.getRange('A10:T10').setFontWeight('bold').setBackground('#dee2e6');

  applyScheduleFormatting_(dash, set);
  buildCharts_(dash, calc, n, m, k);
  rebuildTravelPayments_();
}

function applyScheduleFormatting_(dash, set) {
  const nt = Math.max(1, lastFilled_(set, 'B'));
  const types = set.getRange(2, 2, nt, 2).getValues();            // [name, code]
  const grid = dash.getRange('C12:P23');
  const rules = [SpreadsheetApp.newConditionalFormatRule().whenFormulaSatisfied('=ISNUMBER(SEARCH("+",C12))')
    .setBackground('#343a40').setFontColor('#fff').setRanges([grid]).build()];
  dash.getRange('B24:P24').breakApart().clearContent().setBackground(null);
  dash.getRange('B24').setValue('Legend').setFontWeight('bold').setFontColor(NAVY).setHorizontalAlignment('center');
  types.slice(0, 7).forEach((t, i) => {
    if (!t[0]) return;
    const color = TYPE_COLORS[i % TYPE_COLORS.length], dark = (i === 0 || i === 3);
    rules.push(SpreadsheetApp.newConditionalFormatRule().whenFormulaSatisfied('=REGEXMATCH(C12,"' + String(t[1]).trim() + '")')
      .setBackground(color).setFontColor(dark ? '#000' : '#fff').setRanges([grid]).build());
    dash.getRange(24, 3 + 2 * i, 1, 2).merge().setValue(t[1] + ' · ' + t[0]).setBackground(color).setFontColor(dark ? '#000' : '#fff')
      .setFontSize(8).setWrap(true).setHorizontalAlignment('center').setFontWeight('bold');
  });
  dash.setConditionalFormatRules(rules);
}

function buildCharts_(dash, calc, n, m, k) {
  dash.getCharts().forEach(c => dash.removeChart(c));
  const colors = TYPE_COLORS.slice(0, Math.max(m, 1));
  const title = (t) => ({ title: t, titleTextStyle: { fontSize: 13, bold: true, color: NAVY } });
  const mk = (type, range, t, row, col, w, h, extra) => {
    let b = dash.newChart().setChartType(type).addRange(range).setNumHeaders(1).setPosition(row, col, 0, 0)
      .setOption('title', t).setOption('width', w).setOption('height', h).setOption('legend', { position: 'bottom' });
    Object.keys(extra || {}).forEach(key => { b = b.setOption(key, extra[key]); });
    dash.insertChart(b.build());
  };
  mk(Charts.ChartType.COLUMN, calc.getRange(10, 1, n + 1, m + 1), 'Jobs per person (by job type)', 27, 2, 610, 300,
     { isStacked: true, colors: colors });
  mk(Charts.ChartType.PIE, calc.getRange(10, 13, m + 1, 2), 'Hours by job type', 27, 9, 650, 300,
     { pieHole: 0.45, colors: colors, legend: { position: 'right' } });
  mk(Charts.ChartType.BAR, calc.getRange(10, 16, k + 1, 2), 'Jobs by campus', 43, 2, 610, 400,
     { legend: { position: 'none' }, colors: [BLUE] });
  const days = dailyDays_();
  mk(Charts.ChartType.COLUMN, calc.getRange(10, 19, days + 1, 2), 'Jobs per day', 43, 9, 650, 400,
     { legend: { position: 'none' }, colors: ['#12b886'] });
}

function dailyDays_() {
  const d = SpreadsheetApp.getActive().getSheetByName(SH.DASH);
  const from = new Date(d.getRange('J5').getValue()), to = new Date(d.getRange('L5').getValue());
  const n = Math.floor((to - from) / 864e5) + 1;
  return Math.max(1, Math.min(31, isNaN(n) ? 7 : n));
}

/* Re-points only the "Jobs per day" chart when the date filters change */
function updateDailyChart_() {
  const ss = SpreadsheetApp.getActive(), dash = ss.getSheetByName(SH.DASH), calc = ss.getSheetByName(SH.CALC);
  const days = dailyDays_();
  dash.getCharts().forEach(ch => {
    if (ch.getOptions().get('title') === 'Jobs per day') {
      dash.updateChart(ch.modify().clearRanges().addRange(calc.getRange(10, 19, days + 1, 2)).build());
    }
  });
}

/* ============================== VIEW DESCRIPTION (dashboard / log) ============================== */
function viewDescription() {
  const ss = SpreadsheetApp.getActive(), sh = ss.getActiveSheet(), ui = SpreadsheetApp.getUi();
  const row = sh.getActiveCell().getRow();
  let id = '';
  if (sh.getName() === SH.LOG && row > 1) id = sh.getRange(row, 1).getValue();
  if (sh.getName() === SH.DASH && row > LIST_HEAD) id = sh.getRange(row, 2).getValue();
  const r = ss.getSheetByName(SH.LOG).getDataRange().getValues().find(x => x[0] === id);
  if (!id || !r) return ui.alert('Click a cell in a job row (Dashboard job list or Job Log) first.');
  ui.alert(id + '  |  ' + r[1] + '  |  ' + r[2],
    r[5] + '\n\nPR #: ' + (r[15] || 'No PR') + '\nCampus: ' + r[6] + '\nWhen: ' + fmt_(r[3]) + '  →  ' + fmt_(r[4]) +
    '\nTravel: ' + r[7] + (r[7] === 'Yes' ? '  (' + r[8] + ' → ' + r[9] + ')' + '\nDistance: ' + (r[16] || 0) + ' KM\nRate: Rs. ' + (r[17] || 0) + '/KM\nTravel Amount: Rs. ' + (r[18] || 0) : ''), ui.ButtonSet.OK);
}

/* Time cells: dropdown list is offered, but typing a time manually (e.g. 9:30 AM, 14:15, 9am) is also accepted */
function timeValidation_() {
  return SpreadsheetApp.newDataValidation()
    .requireValueInRange(SpreadsheetApp.getActive().getSheetByName(SH.SET).getRange('E2:E100'), true)
    .setAllowInvalid(true)
    .setHelpText('Pick a time from the list or type it, e.g. 9:30 AM or 14:15')
    .build();
}
/* ============================== SUBMIT JOB ============================== */
function parseTime_(v) {                       // returns 'HH:mm' or null
  if (v instanceof Date) return Utilities.formatDate(v, tz_(), 'HH:mm');
  if (typeof v === 'number') { const mm = Math.round(v * 1440); return ('0' + Math.floor(mm / 60) % 24).slice(-2) + ':' + ('0' + mm % 60).slice(-2); }
  const m = String(v || '').trim().match(/^(\d{1,2})(?:[:.](\d{2}))?\s*([ap])?\.?m?\.?$/i);
  if (!m) return null;
  let h = +m[1]; const min = m[2] || '00', ap = (m[3] || '').toLowerCase();
  if (ap === 'p' && h < 12) h += 12;
  if (ap === 'a' && h === 12) h = 0;
  if (h > 23 || +min > 59) return null;
  return ('0' + h).slice(-2) + ':' + min;
}
function combine_(dateVal, timeVal) {
  const t = parseTime_(timeVal);
  if (!(dateVal instanceof Date) || !t) return null;
  return Utilities.parseDate(Utilities.formatDate(dateVal, tz_(), 'yyyy-MM-dd') + ' ' + t, tz_(), 'yyyy-MM-dd HH:mm');
}

function submitJob() {
  const ss = SpreadsheetApp.getActive(), f = ss.getSheetByName(SH.FORM), ui = SpreadsheetApp.getUi();
  if (String(f.getRange('E1').getValue()) === MODE_RESCHEDULE)
    return ui.alert('Reschedule mode is active', 'Use the RESCHEDULE JOB button to save changes, or switch the dropdown to "Allocate New Job" to submit a new job.', ui.ButtonSet.OK);
  const v = f.getRange('C4:E10').getValues();
  const who = v[0][0], type = v[0][2], campus = v[1][0], travel = v[1][2];
  const start = combine_(v[2][0], v[2][2]), end = combine_(v[3][0], v[3][2]);
  const from = v[4][0], to = v[4][2], pr = String(v[5][0] == null ? '' : v[5][0]).trim(),
        distance = v[5][2] === '' || v[5][2] == null ? null : Number(v[5][2]), desc = String(v[6][0] || '').trim();

  let err = '';
  const missing = [];
  if (!who) missing.push('Assigned To');
  if (!type) missing.push('Job Type');
  if (!campus) missing.push('Campus');
  if (!travel) missing.push('Travel Required');
  if (!desc) missing.push('Job Description');
  if (missing.length) err = 'These required fields are empty:\n  • ' + missing.join('\n  • ') +
    '\n\nTip: if you just typed in a cell, press Ctrl+Enter (or click any other cell) to save your entry, then press SUBMIT JOB.';
  else if (!start || !end) err = 'Please pick Start and Completion dates and times.';
  else if (end <= start) err = 'Completion must be after the start date/time.';
  else if (travel === 'Yes' && (!from || !to)) err = 'Travel From and Travel To are required when Travel is "Yes".';
  else if (travel === 'Yes' && from === to) err = 'Travel From and Travel To cannot be the same.';
  else if (travel === 'Yes' && (!Number.isFinite(distance) || distance <= 0)) err = 'Enter a valid Distance (KM) greater than zero when Travel Required is Yes.';
  if (err) return ui.alert('Cannot assign job', err, ui.ButtonSet.OK);

  const lock = LockService.getDocumentLock();
  lock.waitLock(20000);                         // prevents two people double-booking at the same moment
  let job;
  try {
    const hit = findConflict_(who, type, campus, start, end);
    if (hit) {
      const r = hit.row;
      const why = hit.reason === 'location'
        ? who + ' is already working at a DIFFERENT location in that time:'
        : who + ' already has the same job type at this campus in that time:';
      return ui.alert('Person is occupied', why + '\n\n' + r[0] + ' · ' + r[2] + ' · ' + r[6] + '\n' + fmt_(r[3]) + ' → ' + fmt_(r[4]) +
        '\n\nPlease choose another time or person.', ui.ButtonSet.OK);
    }
    const props = PropertiesService.getDocumentProperties();
    const seq = (+props.getProperty('seq') || 0) + 1; props.setProperty('seq', String(seq));
    const set = ss.getSheetByName(SH.SET).getRange('B2:G100').getValues();
    const typeRow = set.find(r => r[0] === type);
    const code = typeRow ? typeRow[1] : '';
    const rate = travel === 'Yes' ? Number(typeRow && typeRow[5]) : 0;
    if (travel === 'Yes' && (!Number.isFinite(rate) || rate <= 0)) {
      ui.alert('Rate per KM is not set', 'Please enter a rate greater than zero in Settings column G on the same row as "' + type + '".', ui.ButtonSet.OK);
      return;
    }
    const hours = workingHours_(start, end);
    const travelAmount = travel === 'Yes' ? Math.round(distance * rate * 100) / 100 : 0;
    job = ['JOB-' + ('0000' + seq).slice(-4), who, type, start, end, desc, campus, travel,
           travel === 'Yes' ? from : '', travel === 'Yes' ? to : '', hours, new Date(), Session.getActiveUser().getEmail(), 'Active', code, pr,
           travel === 'Yes' ? distance : '', travel === 'Yes' ? rate : '', travelAmount];
    ss.getSheetByName(SH.LOG).appendRow(job);
  } finally { lock.releaseLock(); }

  let mailMsg = 'emails sent.';
  try { notify_(job); } catch (e) { mailMsg = 'but email failed: ' + e.message; }
  clearForm(true);
  f.getRange('B13').setValue('✔ ' + job[0] + ' assigned to ' + who + ' – ' + mailMsg).setFontColor('#1b7f3b');
}

/* Rule: a person may do several job types at the SAME campus at the same time,
   but never at two DIFFERENT campuses at the same time. Same type + same campus + overlapping = duplicate. */
function findConflict_(who, type, campus, start, end) {
  const buf = BUFFER_MIN * 60000;
  const rows = SpreadsheetApp.getActive().getSheetByName(SH.LOG).getDataRange().getValues().slice(1);
  for (const r of rows) {
    if (r[1] !== who || r[13] !== 'Active') continue;
    const s = new Date(r[3]).getTime(), e = new Date(r[4]).getTime();
    if (r[6] !== campus) {
      if (start.getTime() < e + buf && end.getTime() > s - buf) return { row: r, reason: 'location' };
    } else if (r[2] === type && start.getTime() < e && end.getTime() > s) {
      return { row: r, reason: 'duplicate' };
    }
  }
  return null;
}

function submitRescheduleFromForm_(f, ui) {
  const jobId = String(f.getRange('C4').getDisplayValue() || '').trim();
  const start = combine_(f.getRange('C6').getValue(), f.getRange('E6').getValue());
  const end = combine_(f.getRange('C7').getValue(), f.getRange('E7').getValue());
  const reason = String(f.getRange('C8').getValue() || '').trim();
  if (!jobId) return ui.alert('Select an existing Job ID from the dropdown.');
  if (!start || !end || end <= start) return ui.alert('Enter valid new start and end dates/times. The end must be after the start.');
  if (!reason) return ui.alert('Enter a reason for rescheduling.');
  const response = ui.alert('Confirm reschedule', 'Update ' + jobId + ' to ' + fmt_(start) + ' – ' + fmt_(end) + '?\n\nOverlapping jobs will be allowed and reported to the team by email. The existing Job ID will be retained.', ui.ButtonSet.YES_NO);
  if (response !== ui.Button.YES) return;
  try {
    const msg = saveRescheduleByJobId(jobId, Utilities.formatDate(start,tz_(),"yyyy-MM-dd'T'HH:mm"), Utilities.formatDate(end,tz_(),"yyyy-MM-dd'T'HH:mm"), reason);
    ui.alert('Reschedule complete', msg, ui.ButtonSet.OK);
    setFormRescheduleMode_(f);
  } catch (err) { ui.alert('Could not reschedule job', err.message || String(err), ui.ButtonSet.OK); }
}

function clearForm(keepStatus) {
  const f = SpreadsheetApp.getActive().getSheetByName(SH.FORM);
  ['C4', 'E4', 'C5', 'E5', 'C6', 'E6', 'C7', 'E7', 'C8', 'E8', 'E9'].forEach(a => f.getRange(a).clearContent());
  f.getRange('C9').clearContent();               // PR #
  f.getRange('C10:E10').clearContent();          // description box (merged C10:E10)
  SpreadsheetApp.flush();
  if (keepStatus !== true) f.getRange('B13').setValue('Status: ready').setFontColor('#000');
}

function cancelSelectedJob() {
  const ss = SpreadsheetApp.getActive(), sh = ss.getActiveSheet(), ui = SpreadsheetApp.getUi();
  const r = sh.getActiveCell().getRow();
  if (sh.getName() !== SH.LOG || r < 2) return ui.alert('Open the Job Log and click a cell in the job row to cancel.');
  const id = sh.getRange(r, 1).getValue();
  if (ui.alert('Cancel ' + id + '? This frees the person\'s time slot.', ui.ButtonSet.YES_NO) === ui.Button.YES) {
    sh.getRange(r, 14).setValue('Cancelled');
    notify_(sh.getRange(r, 1, 1, 19).getValues()[0], 'JOB CANCELLED');
    rebuildTravelPayments_();
    const form = ss.getSheetByName(SH.FORM);
    if (form && String(form.getRange('E1').getValue()) === MODE_RESCHEDULE) setFormRescheduleMode_(form);
  }
}

/* ============================== RESCHEDULING ============================== */
/* Returns the Reschedule History sheet, creating it (with headers) if missing. */
function getHistorySheet_() {
  const ss = SpreadsheetApp.getActive();
  let hist = ss.getSheetByName('Reschedule History');
  if (!hist) {
    hist = ss.insertSheet('Reschedule History');
    hist.getRange(1,1,1,11).setValues([['Timestamp','Job ID','Assigned To','Original Start','Original End','New Start','New End','Reason','Changed By','Conflicting Job IDs','Conflict Count']])
      .setFontWeight('bold').setBackground(NAVY).setFontColor('#fff');
    hist.setFrozenRows(1); hist.getRange('A:A').setNumberFormat(FMT_DT); hist.getRange('D:G').setNumberFormat(FMT_DT);
  }
  return hist;
}

/** Returns active jobs that have not started yet (start date/time is in the future). */
function getEligibleRescheduleJobs() {
  const log = SpreadsheetApp.getActive().getSheetByName(SH.LOG);
  if (!log || log.getLastRow() < 2) return [];
  const z = tz_(), today = Utilities.formatDate(new Date(), z, 'yyyy-MM-dd');
  return log.getRange(2, 1, log.getLastRow() - 1, 23).getValues().map((r, i) => {
    const start = r[3], end = r[4];
    if (!r[0] || String(r[13]).trim() !== 'Active' || !(start instanceof Date) || isNaN(start.getTime())) return null;
    if (start.getTime() <= Date.now()) return null;   // only jobs that have NOT started yet (use end.getTime() < Date.now() instead to also allow in-progress jobs)
    return {
      row: i + 2, jobId: String(r[0]), assigned: String(r[1] || ''), jobType: String(r[2] || ''),
      campus: String(r[6] || ''), description: String(r[5] || ''),
      startLabel: fmt_(start), endLabel: end instanceof Date && !isNaN(end.getTime()) ? fmt_(end) : '—',
      startInput: Utilities.formatDate(start, z, "yyyy-MM-dd'T'HH:mm"),
      endInput: end instanceof Date && !isNaN(end.getTime()) ? Utilities.formatDate(end, z, "yyyy-MM-dd'T'HH:mm") : Utilities.formatDate(start, z, "yyyy-MM-dd'T'HH:mm")
    };
  }).filter(Boolean).sort((a,b)=>a.startInput.localeCompare(b.startInput));
}

/** Saves the revised schedule in place, deliberately allowing overlaps only for rescheduling. */
function saveRescheduleByJobId(jobId, startText, endText, reason) {
  const ss = SpreadsheetApp.getActive(), log = ss.getSheetByName(SH.LOG);
  jobId = String(jobId || '').trim(); reason = String(reason || '').trim();
  if (!jobId || !log) throw new Error('Please select a valid job from the Reschedule Job form.');
  if (!reason) throw new Error('Please enter a reason for rescheduling.');
  const start = Utilities.parseDate(String(startText).replace('T',' '), tz_(), 'yyyy-MM-dd HH:mm');
  const end = Utilities.parseDate(String(endText).replace('T',' '), tz_(), 'yyyy-MM-dd HH:mm');
  if (!(start instanceof Date) || isNaN(start.getTime()) || !(end instanceof Date) || isNaN(end.getTime()) || end <= start) throw new Error('Please enter valid start/end times; the end must be after the start.');
  const lock = LockService.getDocumentLock(); lock.waitLock(20000);
  try {
    const last = log.getLastRow();
    if (last < 2) throw new Error('No jobs are available. Please reopen the Reschedule Job form.');
    const ids = log.getRange(2, 1, last - 1, 1).getDisplayValues().map(r => String(r[0]).trim());
    const matches = ids.map((id, i) => id === jobId ? i + 2 : -1).filter(r => r >= 2);
    if (matches.length !== 1) throw new Error(matches.length ? 'More than one row has this Job ID. Please correct duplicate IDs before rescheduling.' : 'This Job ID was not found. Please reopen the Reschedule Job form.');
    const row = matches[0];
    const job = log.getRange(row, 1, 1, 23).getValues()[0];
    if (!job[0] || job[13] !== 'Active') throw new Error('Only an existing active job can be rescheduled. Refresh the form and try again.');
    if (new Date(job[3]).getTime() <= Date.now()) throw new Error('This job has already started and can no longer be rescheduled. Refresh the Reschedule form to see eligible jobs.');
    const oldStart = new Date(job[3]), oldEnd = new Date(job[4]);
    const all = log.getDataRange().getValues(), conflicts = [];
    all.slice(1).forEach((other, idx) => {
      const otherRow = idx + 2;
      if (otherRow === row || other[13] !== 'Active' || String(other[1]).trim() !== String(job[1]).trim()) return;
      const os = new Date(other[3]), oe = new Date(other[4]);
      if (os < end && oe > start) conflicts.push({row: otherRow, job: other});
    });
    // Keep a separate audit trail before updating the existing Job ID.
    const hist = getHistorySheet_();
    const email = Session.getActiveUser().getEmail() || 'Unknown';
    hist.appendRow([new Date(),job[0],job[1],oldStart,oldEnd,start,end,reason,email,conflicts.map(c=>c.job[0]).join(', '),conflicts.length]);
    // Update only the original row. New-job submission keeps its existing strict conflict validation.
    log.getRange(row,4).setValue(start).setNumberFormat(FMT_DT);
    log.getRange(row,5).setValue(end).setNumberFormat(FMT_DT);
    log.getRange(row,11).setValue(workingHours_(start, end));
    log.getRange(row,20).setValue(Math.max(0, Number(job[19] || 0) + Math.round((end-oldEnd)/60000)));
    log.getRange(row,21).setValue((String(job[20] || '') ? String(job[20]) + '; ' : '') + 'Rescheduled: ' + reason);
    log.getRange(row,22).setValue(end).setNumberFormat(FMT_DT);
    log.getRange(row,23).setValue(new Date()).setNumberFormat(FMT_DT);
    try { sendRescheduleNotice_(job, oldStart, oldEnd, start, end, reason, conflicts, email); }
    catch (e) { throw new Error('The job was rescheduled and history saved, but the notification email could not be sent: ' + e.message); }
    const conflictSummary = conflicts.length ? ' Rescheduled with ' + conflicts.length + ' overlapping job(s); the team was emailed for follow-up.' : ' No overlapping jobs were detected; the team was notified.';
    return 'Saved ' + job[0] + '. New schedule: ' + fmt_(start) + ' – ' + fmt_(end) + '.' + conflictSummary + ' You may close this dialog.';
  } finally { lock.releaseLock(); }
}

function sendRescheduleNotice_(job, oldStart, oldEnd, newStart, newEnd, reason, conflicts, changedBy) {
  const settings = SpreadsheetApp.getActive().getSheetByName(SH.SET);
  const toSet = new Set(recipients_().split(',').map(x=>x.trim()).filter(Boolean));
  settings.getRange('A2:K100').getValues().forEach(r=>{if(r[10] && String(r[10]).includes('@'))toSet.add(String(r[10]).trim());});
  if (job[12] && String(job[12]).includes('@')) toSet.add(String(job[12]).trim());
  const to = [...toSet].join(','); if (!to) throw new Error('No notification recipients are configured in Settings column F or staff email column K.');
  const hours = workingHours_(newStart, newEnd);
  // Same layout as the new-job email, with the schedule change and reason added.
  const rows = emailRow_('Assigned To', esc_(job[1])) + emailRow_('Job Type', esc_(job[2])) + emailRow_('PR #', esc_(job[15]) || 'No PR') + emailRow_('Campus', esc_(job[6])) +
    emailRow_('Previous Start', fmt_(oldStart)) + emailRow_('Previous Completion', fmt_(oldEnd)) +
    emailRow_('New Start', '<b>' + fmt_(newStart) + '</b>') + emailRow_('New Completion', '<b>' + fmt_(newEnd) + '</b>') + emailRow_('Working Hours', hours + ' hours (office hours only)') +
    emailRow_('Reason', esc_(reason).replace(/\n/g, '<br>')) +
    emailRow_('Travel Required', job[7] + (job[7] === 'Yes' ? ' (' + esc_(job[8]) + ' → ' + esc_(job[9]) + ')' : '')) +
    (job[7] === 'Yes' ? emailRow_('Distance', job[16] + ' KM') + emailRow_('Rate per KM', 'Rs. ' + job[17]) + emailRow_('Travel Amount', 'Rs. ' + job[18]) : '') +
    emailRow_('Description', esc_(job[5]).replace(/\n/g, '<br>')) + emailRow_('Rescheduled By', esc_(changedBy) || '-');
  let extra = '';
  if (conflicts.length) {
    extra = '<div style="background:#b45309;color:#fff;padding:12px 18px;font-size:15px;font-weight:bold;margin-top:14px">OVERLAPPING JOBS · ACTION REQUIRED (' + conflicts.length + ')</div>' +
      '<table style="border-collapse:collapse;width:100%;border:1px solid #d5dbe8">' +
      conflicts.map(c => emailRow_(esc_(c.job[0]) + ' · ' + esc_(c.job[2]), esc_(c.job[6]) + '<br>' + fmt_(c.job[3]) + ' → ' + fmt_(c.job[4]) + '<br>' + esc_(c.job[5]).replace(/\n/g, '<br>'))).join('') +
      '</table><p style="font-size:13px;color:#555">Please review and reschedule these jobs as needed. The system has not changed them.</p>';
  }
  MailApp.sendEmail({ to: to,
    subject: '[Job Allocation] JOB RESCHEDULED' + (conflicts.length ? ' – SCHEDULING CONFLICT' : '') + ' – ' + job[1] + ' – ' + job[2] + ' – ' + fmt_(newStart),
    htmlBody: emailCard_('JOB RESCHEDULED', job[0], rows, extra) });
}

/* ============================== EMAILS ============================== */
function recipients_() {
  return SpreadsheetApp.getActive().getSheetByName(SH.SET).getRange('F2:F20').getValues()
    .map(r => String(r[0]).trim()).filter(String).join(',');
}

/* Shared e-mail layout used by both the new-job and the reschedule notifications. */
function emailRow_(k, val) {
  return '<tr><td style="padding:8px 14px;background:#eef2f9;font-weight:bold;width:150px">' + k + '</td><td style="padding:8px 14px">' + val + '</td></tr>';
}
function emailCard_(label, jobId, rowsHtml, extraHtml) {
  return '<div style="font-family:Arial,sans-serif;max-width:560px">' +
    '<div style="background:#14213d;color:#fff;padding:14px 18px;font-size:18px;font-weight:bold">' + label + ' · ' + esc_(jobId) + '</div>' +
    '<table style="border-collapse:collapse;width:100%;border:1px solid #d5dbe8">' + rowsHtml + '</table>' + (extraHtml || '') + '</div>';
}

function notify_(j, tag) {
  const to = recipients_(); if (!to) return;
  const label = tag || 'NEW JOB ASSIGNED';
  const rows = emailRow_('Assigned To', esc_(j[1])) + emailRow_('Job Type', esc_(j[2])) + emailRow_('PR #', esc_(j[15]) || 'No PR') + emailRow_('Campus', esc_(j[6])) +
    emailRow_('Start', fmt_(j[3])) + emailRow_('Completion', fmt_(j[4])) + emailRow_('Working Hours', j[10] + ' hours (office hours only)') +
    emailRow_('Travel Required', j[7] + (j[7] === 'Yes' ? ' (' + esc_(j[8]) + ' → ' + esc_(j[9]) + ')' : '')) +
    (j[7] === 'Yes' ? emailRow_('Distance', j[16] + ' KM') + emailRow_('Rate per KM', 'Rs. ' + j[17]) + emailRow_('Travel Amount', 'Rs. ' + j[18]) : '') +
    emailRow_('Description', esc_(j[5]).replace(/\n/g, '<br>')) + emailRow_('Created By', esc_(j[12]) || '-');
  MailApp.sendEmail({ to: to, subject: '[Job Allocation] ' + label + ' – ' + j[1] + ' – ' + j[2] + ' – ' + fmt_(j[3]), htmlBody: emailCard_(label, j[0], rows) });
}

function dailyDigest() {
  const z = tz_(), today = Utilities.formatDate(new Date(), z, 'yyyy-MM-dd');
  const jobs = SpreadsheetApp.getActive().getSheetByName(SH.LOG).getDataRange().getValues().slice(1)
    .filter(r => r[13] === 'Active' && Utilities.formatDate(new Date(r[3]), z, 'yyyy-MM-dd') === today)
    .sort((a, b) => a[3] - b[3]);
  const to = recipients_(); if (!to || !jobs.length) return;
  const body = jobs.map(r => '<tr><td>' + fmt_(r[3]) + ' – ' + fmt_(r[4]).slice(-5) + '</td><td>' + esc_(r[1]) + '</td><td>' + esc_(r[2]) + '</td><td>' + (esc_(r[15]) || '-') + '</td><td>' + esc_(r[6]) +
    '</td><td>' + (r[7] === 'Yes' ? esc_(r[8]) + ' → ' + esc_(r[9]) + ' (' + (r[16] || 0) + ' KM)' : '-') + '</td><td>' + esc_(r[5]) + '</td><td>' + (r[18] ? 'Rs. ' + r[18] : '-') + '</td></tr>').join('');
  MailApp.sendEmail({ to: to, subject: "[Job Allocation] Today's jobs (" + jobs.length + ')',
    htmlBody: '<table border="1" cellpadding="6" style="border-collapse:collapse;font-family:Arial"><tr style="background:#14213d;color:#fff"><th>Time</th><th>Person</th><th>Job Type</th><th>PR #</th><th>Campus</th><th>Travel / Distance</th><th>Description</th><th>Travel Amount</th></tr>' + body + '</table>' });
}
function installDigestTrigger() {
  ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === 'dailyDigest').forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('dailyDigest').timeBased().everyDays(1).atHour(7).create();
  SpreadsheetApp.getUi().alert('Daily 7am digest installed.');
}

/* ============================== BUTTON IMAGES (embedded) ============================== */
const BTN = {
  submit: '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',
  clear: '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',
  reset: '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',
  view: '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',
  reschedule: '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'
};

/* ====================================================================
 *  WEB APP FRONT-END (server side)  –  serves Index.html
 *  Deploy > New deployment > Web app (Execute as: User accessing the web app)
 * ==================================================================== */
function doGet(e) {
  const p = (e && e.parameter) || {};

  // JSONP API for the GitHub / Cloudflare frontend.
  if (p.action) {
    const callback = String(p.callback || '');

    // Match the callback name generated by Index.html.
    if (!/^__jobApiCallback\d+$/.test(callback)) {
      return ContentService.createTextOutput('Invalid callback')
        .setMimeType(ContentService.MimeType.TEXT);
    }

    let response;

    try {
      const payload = p.payload ? JSON.parse(p.payload) : null;
      let data;

      switch (String(p.action)) {
        case 'apiBootstrap':
          data = apiBootstrap();
          break;
        case 'apiListJobs':
          data = apiListJobs();
          break;
        case 'apiSubmitJob':
          data = apiSubmitJob(payload || {});
          break;
        case 'apiReschedule':
          data = apiReschedule(
            payload.jobId,
            payload.startText,
            payload.endText,
            payload.reason
          );
          break;
        case 'apiJobDetail':
          data = apiJobDetail(payload.jobId);
          break;
        case 'apiCompleteJob':
          data = apiCompleteJob(payload || {});
          break;
        case 'apiConfirm':
          data = apiConfirm(
            payload.jobId,
            payload.level,
            payload.decision,
            payload.remarks
          );
          break;
        case 'apiCancelJob':
          data = apiCancelJob(payload.jobId);
          break;
        default:
          throw new Error('Unknown API action: ' + p.action);
      }

      if (data && data.ok === false) {
        response = {
          ok: false,
          error: data.message || 'Request failed.'
        };
      } else {
        response = {
          ok: true,
          data: data
        };
      }
    } catch (err) {
      response = {
        ok: false,
        error: err && err.message ? err.message : String(err)
      };
    }

    const output = callback + '(' + JSON.stringify(response) + ');';
    return ContentService.createTextOutput(output)
      .setMimeType(ContentService.MimeType.JAVASCRIPT);
  }

  // Preserve the Apps Script-hosted page and email job deep links.
  const t = HtmlService.createTemplateFromFile('Index');
  const j = String(p.job || '').trim();
  t.startJob = /^[A-Za-z0-9-]{1,30}$/.test(j) ? j : '';

  return t.evaluate()
    .setTitle('Job Allocation')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

/* Dropdown lists + jobs that can still be rescheduled (rebuilt on every call, never stale) */
function apiBootstrap() {
  const s = SpreadsheetApp.getActive().getSheetByName(SH.SET);
  const col = (c) => s.getRange(c + '2:' + c + '100').getValues().map(r => String(r[0]).trim()).filter(String);
  return { staff: col('A'), types: col('B'), campuses: col('D'),
           eligible: getEligibleRescheduleJobs(), user: Session.getActiveUser().getEmail() || '',
           today: Utilities.formatDate(new Date(), tz_(), 'yyyy-MM-dd') };
}

/* All jobs. Dates are sent as numbers/strings because google.script.run cannot return Date objects. */
function apiListJobs() {
  ensureCompletionCols_();
  const log = SpreadsheetApp.getActive().getSheetByName(SH.LOG);
  if (log.getLastRow() < 2) return [];
  const num = (x) => (x === '' || x == null) ? 0 : Number(x) || 0;
  const mins = (a, b) => (okD_(a) && okD_(b)) ? Math.round((a - b) / 60000) : null;
  return log.getRange(2, 1, log.getLastRow() - 1, 37).getValues().filter(r => r[0]).map(r => ({
    id: String(r[0]), who: String(r[1]), type: String(r[2]), by: String(r[12] || ''),
    s: okD_(r[3]) ? r[3].getTime() : null, sd: okD_(r[3]) ? Utilities.formatDate(r[3], tz_(), 'yyyy-MM-dd') : '',
    sl: lblD_(r[3]), el: lblD_(r[4]), al: okD_(r[23]) ? fmt_(r[23]) + ' → ' + lblD_(r[24]) : '',
    delay: mins(r[24], r[4]), desc: String(r[5] || ''), campus: String(r[6]), travel: String(r[7]), from: String(r[8] || ''), to: String(r[9] || ''),
    hours: num(r[10]), status: String(r[13]), pr: String(r[15] || ''), km: num(r[16]), amt: num(r[18]),
    resch: String(r[20] || '').indexOf('Rescheduled') >= 0, cs: String(r[26] || ''), camp: String(r[29] || ''), bm: String(r[33] || '')
  })).sort((a, b) => (b.s || 0) - (a.s || 0)).slice(0, 5000);
}

/* Same rules as the sheet form's Submit Job. Returns {ok, message}. */
function apiSubmitJob(p) {
  const ss = SpreadsheetApp.getActive();
  const parse = (d, t) => { try { return Utilities.parseDate(d + ' ' + t, tz_(), 'yyyy-MM-dd HH:mm'); } catch (e) { return null; } };
  const start = parse(p.startDate, p.startTime), end = parse(p.endDate, p.endTime);
  const desc = String(p.desc || '').trim(), pr = String(p.pr || '').trim(), travel = p.travel === 'Yes' ? 'Yes' : 'No';
  const distance = p.distance === '' || p.distance == null ? null : Number(p.distance);
  const bad = (m) => ({ ok: false, message: m });
  if (!p.who || !p.type || !p.campus || !desc) return bad('Assigned To, Job Type, Campus and Description are required.');
  if (!start || !end) return bad('Please enter valid start and completion dates and times.');
  if (end <= start) return bad('Completion must be after the start date/time.');
  if (travel === 'Yes') {
    if (!p.from || !p.to) return bad('Travel From and Travel To are required when Travel is Yes.');
    if (p.from === p.to) return bad('Travel From and Travel To cannot be the same.');
    if (!Number.isFinite(distance) || distance <= 0) return bad('Enter a Distance (KM) greater than zero.');
  }
  const lock = LockService.getDocumentLock(); lock.waitLock(20000);
  let job;
  try {
    const hit = findConflict_(p.who, p.type, p.campus, start, end);
    if (hit) {
      const r = hit.row;
      return bad((hit.reason === 'location' ? p.who + ' is already working at a DIFFERENT location in that time: '
        : p.who + ' already has the same job type at this campus in that time: ') +
        r[0] + ' · ' + r[2] + ' · ' + r[6] + ' (' + fmt_(r[3]) + ' → ' + fmt_(r[4]) + ')');
    }
    const typeRow = ss.getSheetByName(SH.SET).getRange('B2:G100').getValues().find(r => r[0] === p.type);
    const code = typeRow ? typeRow[1] : '';
    const rate = travel === 'Yes' ? Number(typeRow && typeRow[5]) : 0;
    if (travel === 'Yes' && (!Number.isFinite(rate) || rate <= 0))
      return bad('Rate per KM is not set in Settings column G for "' + p.type + '".');
    const props = PropertiesService.getDocumentProperties();
    const seq = (+props.getProperty('seq') || 0) + 1; props.setProperty('seq', String(seq));
    const hours = workingHours_(start, end);
    const amount = travel === 'Yes' ? Math.round(distance * rate * 100) / 100 : 0;
    job = ['JOB-' + ('0000' + seq).slice(-4), p.who, p.type, start, end, desc, p.campus, travel,
           travel === 'Yes' ? p.from : '', travel === 'Yes' ? p.to : '', hours, new Date(), Session.getActiveUser().getEmail(), 'Active', code, pr,
           travel === 'Yes' ? distance : '', travel === 'Yes' ? rate : '', amount];
    ss.getSheetByName(SH.LOG).appendRow(job);
  } finally { lock.releaseLock(); }
  let mail = 'Emails sent.';
  try { notify_(job); } catch (e) { mail = 'Email failed: ' + e.message; }
  return { ok: true, message: job[0] + ' assigned to ' + p.who + ' (' + job[10] + ' working hours). ' + mail };
}

/* Reschedule: overlaps allowed and reported by email; start-time eligibility is re-checked inside. */
function apiReschedule(jobId, startText, endText, reason) {
  return saveRescheduleByJobId(jobId, startText, endText, reason);
}

function apiCancelJob(jobId) {
  const log = SpreadsheetApp.getActive().getSheetByName(SH.LOG);
  const lock = LockService.getDocumentLock(); lock.waitLock(20000);
  let row;
  try {
    const ids = log.getRange(2, 1, Math.max(1, log.getLastRow() - 1), 1).getDisplayValues().map(r => String(r[0]).trim());
    const i = ids.indexOf(String(jobId).trim());
    if (i < 0) throw new Error('Job not found.');
    if (String(log.getRange(i + 2, 14).getValue()) !== 'Active') throw new Error('Only active jobs can be cancelled.');
    log.getRange(i + 2, 14).setValue('Cancelled');
    row = log.getRange(i + 2, 1, 1, 19).getValues()[0];
  } finally { lock.releaseLock(); }
  try { notify_(row, 'JOB CANCELLED'); } catch (e) { return jobId + ' cancelled (email failed: ' + e.message + ').'; }
  return jobId + ' cancelled.';
}


/* ====================================================================
 *  COMPLETION, ACTUAL TIMINGS, DELAY AND CAMPUS / B&M MANAGER CONFIRMATION
 *  Job Log columns X:AK. Settings: column M = campus manager email (same row as the campus in
 *  column D); column N = the B&M manager of that campus (same row). Confirmation needs the web app deployed with
 *  "Execute as: User accessing the web app" so the confirmer's email can be verified.
 * ==================================================================== */
const COMP_HEAD = ['Actual Start','Actual End','Work Completed','Completion Status','Completed By','Completed At',
  'Campus Confirmation','Campus Confirmed By','Campus Confirmed At','Campus Remarks','B&M Confirmation','B&M Confirmed By','B&M Confirmed At','B&M Remarks'];
const lc_ = (s) => String(s || '').trim().toLowerCase();
const okD_ = (x) => x instanceof Date && !isNaN(x.getTime());
const lblD_ = (x) => okD_(x) ? fmt_(x) : '';

function ensureCompletionCols_() {
  const ss = SpreadsheetApp.getActive(), log = ss.getSheetByName(SH.LOG), set = ss.getSheetByName(SH.SET);
  if (log.getMaxColumns() < 37) log.insertColumnsAfter(log.getMaxColumns(), 37 - log.getMaxColumns());
  if (String(log.getRange(1, 24).getValue()) !== COMP_HEAD[0]) {
    log.getRange(1, 24, 1, 14).setValues([COMP_HEAD]).setFontWeight('bold').setBackground(NAVY).setFontColor('#fff');
    ['X:Y', 'AC:AC', 'AF:AF', 'AJ:AJ'].forEach(a => log.getRange(a).setNumberFormat(FMT_DT));
    log.setColumnWidths(24, 14, 150); log.setColumnWidth(26, 320);
  }
  if (!set.getRange('M1').getValue()) {
    set.getRange('M1:N1').setValues([['Campus Manager Email (same row as the campus in column D)', 'B&M Manager Email (same row as the campus in column D)']])
      .setBackground(NAVY).setFontColor('#fff').setFontWeight('bold');
    set.setColumnWidth(13, 300); set.setColumnWidth(14, 260);
  }
}

/* Menu: Job Allocation > Apply Completion & Confirmation update */
function addCompletionSupport() {
  ensureCompletionCols_();
  SpreadsheetApp.getActive().getSheetByName(SH.SET).getRange('M1:N1')
    .setValues([['Campus Manager Email (same row as the campus in column D)', 'B&M Manager Email (same row as the campus in column D)']]);
  SpreadsheetApp.getUi().alert('Done. Job Log columns X:AK now hold actual timings, work completed and the campus / B&M confirmations.\n\n' +
    'Now fill Settings column M (campus manager email) and column N (the B&M manager responsible for that campus), both on the same row as the campus in column D.');
}

function rowOf_(jobId) {
  ensureCompletionCols_();
  const log = SpreadsheetApp.getActive().getSheetByName(SH.LOG), n = log.getLastRow();
  if (n < 2) throw new Error('Job not found.');
  const i = log.getRange(2, 1, n - 1, 1).getDisplayValues().map(r => String(r[0]).trim()).indexOf(String(jobId).trim());
  if (i < 0) throw new Error('Job not found.');
  return { log: log, row: i + 2 };
}
const jobAt_ = (log, row) => log.getRange(row, 1, 1, 37).getValues()[0];

function managers_(campus) {
  const s = SpreadsheetApp.getActive().getSheetByName(SH.SET);
  const d = s.getRange('D2:D100').getValues(), m = s.getRange('M2:M100').getValues(), n = s.getRange('N2:N100').getValues();
  let cm = '', found = false; const bm = [];
  d.forEach((r, i) => {
    if (found || String(r[0]).trim() !== campus) return;
    found = true; cm = String(m[i][0] || '').trim();
    String(n[i][0] || '').split(/[,;\s]+/).forEach(x => { if (x.indexOf('@') > 0) bm.push(x.trim()); });   // B&M manager of THIS campus only
  });
  return { campus: cm, bm: bm };
}

/* Everything about one job: who assigned, scheduled / original / actual, delay, reschedules, travel, work, confirmations */
function apiJobDetail(jobId) {
  const f = rowOf_(jobId), r = jobAt_(f.log, f.row), z = tz_();
  const hist = []; let first = null;
  const hs = SpreadsheetApp.getActive().getSheetByName('Reschedule History');
  if (hs && hs.getLastRow() > 1) {
    // Search only this job's history instead of downloading the entire history sheet.
    const matches = hs.getRange(2, 2, hs.getLastRow() - 1, 1).createTextFinder(String(r[0]).trim()).matchEntireCell(true).findAll();
    matches.forEach(cell => {
      const h = hs.getRange(cell.getRow(), 1, 1, 11).getValues()[0];
      if (!first) first = h;
      hist.push({ at: lblD_(h[0]), os: lblD_(h[3]), oe: lblD_(h[4]), ns: lblD_(h[5]), ne: lblD_(h[6]), reason: String(h[7] || ''), by: String(h[8] || ''), conf: String(h[9] || '') });
    });
  }
  const mins = (a, b) => (okD_(a) && okD_(b)) ? Math.round((a - b) / 60000) : null;
  const me = lc_(Session.getActiveUser().getEmail()), mg = managers_(String(r[6]));
  const camp = String(r[29] || ''), bm = String(r[33] || ''), done = !!r[26];
  const inp = (x) => okD_(x) ? Utilities.formatDate(x, z, "yyyy-MM-dd'T'HH:mm") : '';
  return {
    id: String(r[0]), who: String(r[1]), type: String(r[2]), campus: String(r[6]), desc: String(r[5] || ''), pr: String(r[15] || ''),
    status: String(r[13]), by: String(r[12] || ''), createdAt: lblD_(r[11]), hours: Number(r[10]) || 0,
    ss: lblD_(r[3]), se: lblD_(r[4]), os: first ? lblD_(first[3]) : lblD_(r[3]), oe: first ? lblD_(first[4]) : lblD_(r[4]),
    sInput: inp(r[3]), eInput: inp(r[4]),
    as: lblD_(r[23]), ae: lblD_(r[24]), delayEnd: mins(r[24], r[4]), delayStart: mins(r[23], r[3]),
    shift: first && okD_(first[4]) ? mins(r[4], first[4]) : 0, delayReason: String(r[20] || ''),
    work: String(r[25] || ''), cstatus: String(r[26] || ''), cby: String(r[27] || ''), cat: lblD_(r[28]),
    campS: camp, campBy: String(r[30] || ''), campAt: lblD_(r[31]), campRem: String(r[32] || ''),
    bmS: bm, bmBy: String(r[34] || ''), bmAt: lblD_(r[35]), bmRem: String(r[36] || ''),
    travel: String(r[7]), from: String(r[8] || ''), to: String(r[9] || ''), km: Number(r[16]) || 0, rate: Number(r[17]) || 0, amt: Number(r[18]) || 0,
    hist: hist, campusMgr: mg.campus, bmMgrs: mg.bm.join(', '),
    canComplete: String(r[13]) === 'Active' && (!done || camp === 'Rejected' || bm === 'Rejected'),
    canCampus: !!me && done && camp === 'Pending' && me === lc_(mg.campus),
    canBm: !!me && done && camp === 'Confirmed' && bm === 'Pending' && mg.bm.map(lc_).indexOf(me) >= 0
  };
}

function mailSet_(extra) {
  const s = new Set(recipients_().split(',').map(x => x.trim()).filter(Boolean));
  (extra || []).forEach(x => { if (x && String(x).indexOf('@') > 0) s.add(String(x).trim()); });
  return [...s].join(',');
}
function sendStage_(label, r, extraRows, extraTo) {
  const to = mailSet_(extraTo); if (!to) return;
  const rows = emailRow_('Assigned To', esc_(r[1])) + emailRow_('Job Type', esc_(r[2])) + emailRow_('Campus', esc_(r[6])) +
    emailRow_('Assigned By', esc_(r[12]) || '-') + emailRow_('Scheduled', fmt_(r[3]) + ' → ' + fmt_(r[4])) + extraRows;
  const url = ScriptApp.getService().getUrl() || WEB_APP_URL;
  const deepLink = url.replace(/\/$/, '') + '?job=' + encodeURIComponent(r[0]);
  const actionText = /AWAITING CAMPUS CONFIRMATION/i.test(label) ? 'Campus Manager Acknowledgment' :
    /AWAITING B&M/i.test(label) ? 'B&amp;M Manager Confirmation' : 'Open Job Details';
  const btn = '<p style="margin:18px 0"><a href="' + deepLink + '" style="background:#2a6fdb;color:#fff;padding:13px 26px;border-radius:6px;text-decoration:none;font-weight:bold;display:inline-block;font-family:Arial,sans-serif">' +
    actionText + '</a></p><p style="font-size:12px;color:#777">Open the job using your own HHS Google account. Only the assigned manager can submit the acknowledgment.</p>';
  MailApp.sendEmail({ to: to, subject: '[Job Allocation] ' + label + ' – ' + r[0] + ' – ' + r[1], htmlBody: emailCard_(label, r[0], rows, btn) });
}

function apiCompleteJob(p) {
  const f = rowOf_(p.jobId), me = Session.getActiveUser().getEmail() || 'Unknown';
  const parse = (d, t) => { try { return Utilities.parseDate(d + ' ' + t, tz_(), 'yyyy-MM-dd HH:mm'); } catch (e) { return null; } };
  const as = parse(p.asd, p.ast), ae = parse(p.aed, p.aet), work = String(p.work || '').trim(), delay = String(p.delayReason || '').trim();
  const st = p.status === 'Partially completed' ? 'Partially completed' : 'Completed';
  if (!as || !ae) throw new Error('Enter the actual start and end date/time.');
  if (ae <= as) throw new Error('Actual end must be after actual start.');
  if (ae.getTime() > Date.now() + 300000) throw new Error('Actual end cannot be in the future.');
  if (!work) throw new Error('Describe the work completed.');
  const lock = LockService.getDocumentLock(); lock.waitLock(20000);
  let r;
  try {
    r = jobAt_(f.log, f.row);
    if (String(r[13]) !== 'Active') throw new Error('Only active jobs can be completed.');
    if (r[26] && r[29] !== 'Rejected' && r[33] !== 'Rejected') throw new Error('Completion has already been recorded for this job.');
    const late = Math.round((ae - new Date(r[4])) / 60000);
    if (late > 15 && !delay) throw new Error('This job finished ' + late + ' minutes after its scheduled end. Please enter the delay reason.');
    f.log.getRange(f.row, 24, 1, 14).setValues([[as, ae, work, st, me, new Date(), 'Pending', '', '', '', 'Pending', '', '', '']]);
    if (late > 15) f.log.getRange(f.row, 21).setValue((String(r[20] || '') ? String(r[20]) + '; ' : '') + 'Late completion (' + late + ' min): ' + delay);
    r = jobAt_(f.log, f.row);
  } finally { lock.releaseLock(); }
  const mg = managers_(String(r[6]));
  try {
    sendStage_('WORK COMPLETED – AWAITING CAMPUS CONFIRMATION', r,
      emailRow_('Actual', fmt_(as) + ' → ' + fmt_(ae)) + emailRow_('Status', st) + emailRow_('Work Completed', esc_(work).replace(/\n/g, '<br>')) +
      emailRow_('Completed By', esc_(me)), [mg.campus]);
  } catch (e) { return r[0] + ' recorded as ' + st + ' (email failed: ' + e.message + ').'; }
  return r[0] + ' recorded as ' + st + '. The campus manager has been asked to confirm.';
}

function apiConfirm(jobId, level, decision, remarks) {
  const f = rowOf_(jobId), me = Session.getActiveUser().getEmail();
  remarks = String(remarks || '').trim();
  if (['campus', 'bm'].indexOf(level) < 0 || ['Confirmed', 'Rejected'].indexOf(decision) < 0) throw new Error('Invalid request.');
  if (!me) throw new Error('Your email could not be verified. Deploy the web app with "Execute as: User accessing the web app".');
  if (decision === 'Rejected' && !remarks) throw new Error('Enter remarks when rejecting.');
  const lock = LockService.getDocumentLock(); lock.waitLock(20000);
  let r;
  try {
    r = jobAt_(f.log, f.row);
    if (!r[26]) throw new Error('The work has not been marked complete yet.');
    const mg = managers_(String(r[6]));
    if (level === 'campus') {
      if (!mg.campus) throw new Error('No campus manager email is set in Settings column M for ' + r[6] + '.');
      if (lc_(me) !== lc_(mg.campus)) throw new Error('Only the campus manager (' + mg.campus + ') can confirm this job.');
      if (r[29] !== 'Pending') throw new Error('The campus decision has already been recorded.');
      f.log.getRange(f.row, 30, 1, 4).setValues([[decision, me, new Date(), remarks]]);
    } else {
      if (r[29] !== 'Confirmed') throw new Error('The campus manager must confirm first.');
      if (!mg.bm.length) throw new Error('No B&M manager email is set in Settings column N for ' + r[6] + '.');
      if (mg.bm.map(lc_).indexOf(lc_(me)) < 0) throw new Error('Only a B&M manager (' + mg.bm.join(', ') + ') can confirm this job.');
      if (r[33] !== 'Pending') throw new Error('The B&M decision has already been recorded.');
      f.log.getRange(f.row, 34, 1, 4).setValues([[decision, me, new Date(), remarks]]);
    }
    r = jobAt_(f.log, f.row);
  } finally { lock.releaseLock(); }
  const who = level === 'campus' ? 'CAMPUS MANAGER' : 'B&M MANAGER';
  const label = decision === 'Rejected' ? who + ' REJECTED – REWORK NEEDED' : level === 'campus' ? 'CAMPUS CONFIRMED – AWAITING B&M' : 'FULLY CONFIRMED BY B&M';
  try {
    sendStage_(label, r, emailRow_('Decision', decision) + emailRow_('By', esc_(me)) + emailRow_('Remarks', esc_(remarks).replace(/\n/g, '<br>') || '-'),
      level === 'campus' && decision === 'Confirmed' ? managers_(String(r[6])).bm : []);
  } catch (e) { return jobId + ' ' + decision.toLowerCase() + ' (email failed: ' + e.message + ').'; }
  return jobId + ' ' + decision.toLowerCase() + ' by ' + who.toLowerCase() + '.';
}


/* ====================================================================
 *  OFFICE HOURS  –  "Hours" now means WORKING hours only.
 *  Settings: P2 = office start, Q2 = office end, R2 = weekly off day(s), S2:S100 = holiday dates.
 *  A job from 14 to 16 Dec is counted only for the office hours of each working day in that range.
 * ==================================================================== */
function ensureOfficeHours_() {
  const s = SpreadsheetApp.getActive().getSheetByName(SH.SET);
  if (String(s.getRange('P1').getValue())) return;
  s.getRange('P1:S1').setValues([['Office Start (HH:mm)', 'Office End (HH:mm)', 'Weekly Off Day(s)', 'Holidays (one date per row)']])
    .setBackground(NAVY).setFontColor('#fff').setFontWeight('bold');
  s.getRange('P2:R2').setNumberFormat('@').setValues([['08:00', '17:00', 'Sun']]);
  s.getRange('S2:S100').setNumberFormat('dd-mmm-yyyy');
  s.getRange('P3').setValue('e.g. 09:00 / 5:30 PM').setFontColor('#868e96').setFontStyle('italic');
  s.getRange('R3').setValue('e.g. Sun  or  Sat, Sun  or  None').setFontColor('#868e96').setFontStyle('italic');
  s.setColumnWidths(16, 4, 190);
}
function officeCfg_() {
  ensureOfficeHours_();
  const s = SpreadsheetApp.getActive().getSheetByName(SH.SET), z = tz_();
  const v = s.getRange('P2:R2').getValues()[0];
  let st = parseTime_(v[0]) || '08:00', en = parseTime_(v[1]) || '17:00';
  if (en <= st) { st = '08:00'; en = '17:00'; }
  const t = String(v[2] === '' ? 'sun' : v[2]).toLowerCase();
  const off = ['sun', 'mon', 'tue', 'wed', 'thu', 'fri', 'sat'].map((d, i) => t.indexOf(d) >= 0 ? i : -1).filter(i => i >= 0);
  const hol = {};
  s.getRange('S2:S100').getValues().forEach(r => {
    const x = r[0]; if (x === '' || x == null) return;
    const d = x instanceof Date ? x : new Date(x);
    if (!isNaN(d.getTime())) hol[Utilities.formatDate(d, z, 'yyyy-MM-dd')] = 1;
  });
  return { st: st, en: en, off: off, hol: hol };
}
/* Hours between start and end that fall inside office hours on working days (weekly off + holidays excluded). */
function workingHours_(start, end, cfg) {
  cfg = cfg || officeCfg_();
  const z = tz_(), last = Utilities.formatDate(end, z, 'yyyy-MM-dd');
  let d = Utilities.parseDate(Utilities.formatDate(start, z, 'yyyy-MM-dd') + ' 12:00', z, 'yyyy-MM-dd HH:mm'), total = 0;
  for (let i = 0; i < 400; i++) {
    const ds = Utilities.formatDate(d, z, 'yyyy-MM-dd');
    if (ds > last) break;
    const dow = Number(Utilities.formatDate(d, z, 'u')) % 7;   // 0 = Sunday
    if (cfg.off.indexOf(dow) < 0 && !cfg.hol[ds]) {
      const os = Utilities.parseDate(ds + ' ' + cfg.st, z, 'yyyy-MM-dd HH:mm'), oe = Utilities.parseDate(ds + ' ' + cfg.en, z, 'yyyy-MM-dd HH:mm');
      const a = Math.max(start.getTime(), os.getTime()), b = Math.min(end.getTime(), oe.getTime());
      if (b > a) total += b - a;
    }
    d = new Date(d.getTime() + 864e5);
  }
  return Math.round(total / 36e5 * 100) / 100;
}
/* Menu: Job Allocation > Apply Office Hours update. Re-counts hours of ALL existing jobs. */
function addOfficeHoursSupport() {
  const log = SpreadsheetApp.getActive().getSheetByName(SH.LOG), cfg = officeCfg_();
  log.getRange('K1').setValue('Working Hours');
  const n = log.getLastRow() - 1;
  if (n > 0) {
    const v = log.getRange(2, 4, n, 2).getValues();
    log.getRange(2, 11, n, 1).setValues(v.map(r => [okD_(r[0]) && okD_(r[1]) ? workingHours_(r[0], r[1], cfg) : '']));
  }
  SpreadsheetApp.getUi().alert('Working hours recalculated for ' + Math.max(n, 0) + ' job(s).\n\nOffice hours: ' + cfg.st + ' – ' + cfg.en +
    '\nChange them any time in Settings columns P:S (weekly off day and holidays too), then run this menu item again to re-count old jobs.');
}
