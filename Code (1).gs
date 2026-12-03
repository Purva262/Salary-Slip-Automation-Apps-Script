/**
 * ============================================================================
 * SALARY SLIP AUTOMATION (Google Sheets + Apps Script)
 * ============================================================================
 * MENU (Salary Automation):
 *  1. Generate salary slips (all tabs)      -> PDFs in <OUTPUT folder>/<MONTH YEAR>/
 *  2. Send salary slips by email
 *  3. Archive month as new Google Sheet     -> new Google Sheet in <ARCHIVE folder>/<MONTH YEAR>/
 *  4. Start new month (archive + rename + clear)
 *  5. Clear columns for new month
 *  6. Regenerate changed slips (type one or MANY Employee IDs, or leave blank = all changed)
 *
 * SETUP: paste your own Google Doc template ID and Drive folder IDs in CONFIG below.
 *
 * SHORT MONTH IN TAB NAMES
 *  - New tabs are named like "PF ESIC Nov 2026", "NO PF ESIC Jan 2027".
 *  - When asked for a month you can type "Nov 2026", "NOVEMBER 2026" or "nov 2026".
 *  - Old long tab names (e.g. "PF ESIC SEPTEMBER 2026") still work and become
 *    short the next time you run "Start new month".
 *  - Everything internal (Drive folders, PDF names, archive file names, MLWF
 *    month check, register heading) keeps using the FULL month name, e.g. "NOVEMBER 2026".
 *
 * REVISED EMAIL: If a slip that was ALREADY emailed gets regenerated
 *  (automatically or by employee code), the next email goes out with the subject
 *  "Revised Salary Slip - <MONTH YEAR>" and a short note that it replaces the earlier slip.
 *
 * CHANGE DETECTION
 *  - When a slip is made, a fingerprint (hash) of all values on the slip is saved.
 *  - On the next "Generate salary slips", only employees whose values changed
 *    get a new slip (old PDF goes to Drive trash, link in AO is replaced,
 *    and the "already emailed" flag is reset so the corrected slip can be sent).
 *  - Outdated slips are skipped by "Send emails" until they are regenerated.
 *
 * COLUMNS: found by HEADER TEXT in row 7. These are fixed by letter
 * (see COLUMN_OVERRIDES): MLWF = Z, Leave = AL, LessAdvance = AF,
 * TotalDeductionAdd = AN, PDF link = AO, Email = AQ.
 * ============================================================================
 */

const CONFIG = {
  // Replace these three with your own IDs (the long text in the Google Drive / Docs URL)
  TEMPLATE_DOC_ID: 'PASTE_TEMPLATE_DOC_ID_HERE',
  OUTPUT_FOLDER_ID: 'PASTE_OUTPUT_FOLDER_ID_HERE',
  ARCHIVE_FOLDER_ID: 'PASTE_ARCHIVE_FOLDER_ID_HERE',

  HEADER_ROW: 7,
  FIRST_DATA_ROW: 8,
  ARCHIVE_LAST_COL: 'AK',

  TAB_PATTERN: /^(NO\s+)?PF\s+ESIC\s+([A-Za-z]+)\s+(\d{4})\s*$/i,
  TITLE_PATTERN: /Salary\s+Register\s+for\s+the\s+Month\s+of\s+[A-Za-z]+[\s\-,]*\d{4}/i,
  TITLE_TEXT: 'Salary Register for the Month of ',

  HOLD_ROW_COLOR: '#ff0000',

  // Cleared every month (employee rows only)
  CLEAR_COLUMNS: ['J', 'K', 'AE', 'AF', 'AH', 'AI', 'AO'],

  MLWF_MONTHS: ['JUNE', 'DECEMBER'],
  MLWF_AMOUNT: 25,

  // Columns fixed by letter (everything else is found by header text)
  COLUMN_OVERRIDES: { mlwf: 'Z', leave: 'AL', lessAdvance: 'AF', totalDeduction: 'AN', pdfLink: 'AO', email: 'AQ' }
};

// field -> accepted header texts (lowercase, letters/digits only)
const FIELDS = {
  empId: ['employeeid', 'empid'],
  empName: ['employeename', 'nameoftheemployees', 'name'],
  joinDate: ['joindate', 'dateofjoining'],
  designation: ['designation'],
  balanceLeave: ['balanceleave', 'leavebalance'],
  salaryDays: ['salarydays', 'monthlydays'],
  presentDays: ['presentdays'],
  pfuan: ['pfuan', 'uan'],
  pan: ['pan'],
  esicNo: ['esicnumber', 'esicno'],
  basic: ['basic'],
  conveyance: ['conveyance'],
  extraAllow: ['extraallowance'],
  overtime: ['overtime'],
  totalEarnings: ['totalearnings'],
  totalPayment: ['totalpayment', 'totalpayement', 'totalpay', 'netpayment'],
  leave: ['leave'],
  lessAdvance: ['lessadvance', 'advance', 'adv', 'lessadv', 'advancededuction', 'advancerecovery', 'lessadvanceifany'],
  pf: ['pf'],
  esic: ['esic'],
  pt: ['pt'],
  mlwf: ['mlwf'],
  totalDeduction: ['totaldeductionadd', 'totaldeduction', 'totaldeductions'],
  netSalary: ['netsalary'],
  pdfLink: ['pdflink', 'pdf'],
  email: ['email', 'emailid']
};

// 'conveyance' is optional (column AD can be empty or deleted)
const OPTIONAL_FIELDS = ['totalPayment', 'conveyance'];
const PARTIAL_MATCH = { lessAdvance: ['advance'] };

const MONTHS = ['JANUARY', 'FEBRUARY', 'MARCH', 'APRIL', 'MAY', 'JUNE', 'JULY',
  'AUGUST', 'SEPTEMBER', 'OCTOBER', 'NOVEMBER', 'DECEMBER'];

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('Salary Automation')
    .addItem('Generate salary slips (all tabs)', 'menuGenerateSlips')
    .addItem('Send salary slips by email (after adding emails in AQ)', 'menuSendEmails')
    .addItem('Regenerate changed slips (Employee IDs, or blank = all changed)', 'menuRegenerateSlips')
    .addItem('Archive month as new Google Sheet', 'menuArchiveMonth')
    .addItem('Start new month (archive + rename + clear)', 'menuStartNewMonth')
    .addItem('Clear columns for new month (both tabs)', 'menuClearMonthly')
    .addToUi();
}

/* ---------------------------------------------------------------------- */
/* HELPERS                                                                 */
/* ---------------------------------------------------------------------- */

function norm_(v) { return String(v).toLowerCase().replace(/[^a-z0-9]/g, ''); }

function letterToCol_(letters) {
  let n = 0;
  letters.toUpperCase().split('').forEach(function (ch) { n = n * 26 + (ch.charCodeAt(0) - 64); });
  return n;
}

function resolveColumns_(sheet) {
  const lastCol = sheet.getLastColumn();
  const rawHeaders = sheet.getRange(CONFIG.HEADER_ROW, 1, 1, lastCol).getValues()[0];
  const headers = rawHeaders.map(norm_);
  const cols = {};
  const missing = [];
  Object.keys(FIELDS).forEach(function (f) {
    if (CONFIG.COLUMN_OVERRIDES[f]) { cols[f] = letterToCol_(CONFIG.COLUMN_OVERRIDES[f]); return; }
    let idx = -1;
    for (let i = 0; i < FIELDS[f].length && idx < 0; i++) idx = headers.indexOf(FIELDS[f][i]);
    if (idx < 0 && PARTIAL_MATCH[f]) {
      idx = headers.findIndex(function (h) {
        return PARTIAL_MATCH[f].some(function (k) { return h.indexOf(k) >= 0; });
      });
    }
    if (idx < 0) { if (OPTIONAL_FIELDS.indexOf(f) < 0) missing.push(f); } else cols[f] = idx + 1;
  });
  if (missing.length) {
    const found = rawHeaders.map(function (h) { return h === '' ? null : String(h).replace(/\s+/g, ' '); })
      .filter(function (h) { return h; }).join(' | ');
    throw new Error('Could not find header(s) for: ' + missing.join(', ') +
      ' in row ' + CONFIG.HEADER_ROW + ' of "' + sheet.getName() +
      '".\nHeaders found: ' + found +
      '\nAdd the matching header text to FIELDS in the script, or rename the header.');
  }
  return cols;
}

function isTotalRow_(row) {
  const p = /^\s*(sub\s*-?\s*)?total\b/i;
  return row.slice(0, 9).some(function (v) { return typeof v === 'string' && p.test(v); });
}

function readEmployeeRows_(sheet, cols) {
  const numRows = sheet.getLastRow() - CONFIG.FIRST_DATA_ROW + 1;
  if (numRows <= 0) return [];
  const lastCol = Math.max(sheet.getLastColumn(), cols.email, cols.pdfLink, cols.mlwf);
  const range = sheet.getRange(CONFIG.FIRST_DATA_ROW, 1, numRows, lastCol);
  const values = range.getValues();
  const bgs = range.getBackgrounds();
  const out = [];
  values.forEach(function (row, i) {
    if (!row[cols.empId - 1] || !row[cols.empName - 1]) return;
    if (isTotalRow_(row)) return;
    out.push({ sheetRow: CONFIG.FIRST_DATA_ROW + i, row: row, onHold: isRowOnHold_(bgs[i]) });
  });
  return out;
}

function isRowOnHold_(rowBackgrounds) {
  const target = CONFIG.HOLD_ROW_COLOR.toLowerCase();
  return rowBackgrounds.some(function (bg) { return (bg || '').toLowerCase() === target; });
}

function getTargetSheets_() {
  return SpreadsheetApp.getActiveSpreadsheet().getSheets()
    .map(function (s) { return s.getName(); })
    .filter(function (n) { return CONFIG.TAB_PATTERN.test(n); });
}

// "NOVEMBER 2026" -> "Nov 2026"
function shortMonthLabel_(payMonth) {
  const p = String(payMonth).trim().split(/\s+/);
  if (p.length < 2) return String(payMonth);
  return p[0].charAt(0).toUpperCase() + p[0].substring(1, 3).toLowerCase() + ' ' + p[1];
}

// Accepts "Nov 2026", "NOVEMBER 2026", "nov 2026" -> "NOVEMBER 2026" (or null if invalid)
function parseMonthInput_(text) {
  const parts = String(text).trim().toUpperCase().replace(/\s+/g, ' ').split(' ');
  if (parts.length !== 2 || parts[0].length < 3 || !/^\d{4}$/.test(parts[1])) return null;
  const idx = MONTHS.findIndex(function (m) { return m.substring(0, 3) === parts[0].substring(0, 3); });
  return idx < 0 ? null : MONTHS[idx] + ' ' + parts[1];
}

// Works for short tab names ("PF ESIC Nov 2026") and old long ones ("PF ESIC NOVEMBER 2026").
// Always returns the FULL month, e.g. "NOVEMBER 2026".
function extractPayMonth_(sheetName) {
  const m = sheetName.match(CONFIG.TAB_PATTERN);
  if (!m) return sheetName;
  const full = parseMonthInput_(m[2] + ' ' + m[3]);
  return full || (m[2].toUpperCase() + ' ' + m[3]);
}

function getCurrentPayMonth_() {
  const tz = Session.getScriptTimeZone();
  return Utilities.formatDate(new Date(), tz, 'MMMM').toUpperCase() + ' ' +
    Utilities.formatDate(new Date(), tz, 'yyyy');
}

function getWorkingPayMonth_() {
  const tabs = getTargetSheets_();
  return tabs.length ? extractPayMonth_(tabs[0]) : getCurrentPayMonth_();
}

function getTabsForPayMonth_(payMonth) {
  return getTargetSheets_().filter(function (n) { return extractPayMonth_(n) === payMonth; });
}

function getOrCreateSubfolder_(parent, name) {
  const it = parent.getFoldersByName(name);
  return it.hasNext() ? it.next() : parent.createFolder(name);
}

/* ---------------------------------------------------------------------- */
/* CHANGE DETECTION                                                        */
/* ---------------------------------------------------------------------- */

// Short hash of every value that appears on the slip.
function fingerprint_(placeholders) {
  const keys = Object.keys(placeholders).sort();
  const str = keys.map(function (k) { return k + '=' + placeholders[k]; }).join('|');
  const digest = Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, str);
  return Utilities.base64Encode(digest);
}

// True if the slip exists but the sheet data has changed since it was made.
function isSlipOutdated_(row, cols, payMonth, allProps) {
  const empId = row[cols.empId - 1];
  const saved = allProps['hash:' + payMonth + ':' + empId];
  if (!saved) return false; // slip made before this feature; treat as current
  return saved !== fingerprint_(buildPlaceholders_(row, cols, payMonth));
}

// Moves the old PDF to Drive trash (recoverable for ~30 days).
function trashOldSlip_(link) {
  try {
    const m = String(link).match(/[-\w]{25,}/);
    if (m) DriveApp.getFileById(m[0]).setTrashed(true);
  } catch (err) { Logger.log('Could not trash old slip: ' + err.message); }
}

/* ---------------------------------------------------------------------- */
/* REGENERATE BY EMPLOYEE CODE                                             */
/* ---------------------------------------------------------------------- */

function menuRegenerateSlips() {
  const ui = SpreadsheetApp.getUi();
  const tabs = getTargetSheets_();
  if (!tabs.length) { ui.alert('No "PF ESIC" / "NO PF ESIC" tab found.'); return; }

  const resp = ui.prompt('Regenerate salary slips',
    'Type the Employee ID(s) to regenerate, separated by commas (e.g. 101, 105, 112).\n\n' +
    'Leave BLANK to regenerate ALL slips whose data has changed since they were made.',
    ui.ButtonSet.OK_CANCEL);
  if (resp.getSelectedButton() !== ui.Button.OK) return;
  const text = resp.getResponseText().trim();

  let matches = [];
  let notFound = [];
  try {
    if (text) {
      const codes = text.split(/[,;\n]+/).map(function (c) { return c.trim(); }).filter(Boolean);
      const r = findEmployeeRows_(codes);
      matches = r.matches;
      notFound = r.notFound;
    } else {
      matches = findOutdatedRows_();
    }
  } catch (e) { ui.alert('Stopped: ' + e.message); return; }

  if (!matches.length) {
    ui.alert(text
      ? 'None of the codes were found in: ' + tabs.join(', ') + '\nNot found: ' + notFound.join(', ')
      : 'No changed slips found. Every existing slip matches the current sheet data.');
    return;
  }

  const shownList = matches.slice(0, 25).map(function (m) {
    return m.empName + ' (' + m.empId + ') - ' + m.tab + ', row ' + m.e.sheetRow;
  }).join('\n') + (matches.length > 25 ? '\n...and ' + (matches.length - 25) + ' more' : '');
  const ok = ui.alert('Regenerate ' + matches.length + ' slip(s)?',
    shownList +
    (notFound.length ? '\n\nCodes NOT found (skipped): ' + notFound.join(', ') : '') +
    '\n\nFor each: the old PDF goes to Drive trash, the link in AO is cleared, and a new slip is made ' +
    'from the CURRENT sheet data. Continue?', ui.ButtonSet.YES_NO);
  if (ok !== ui.Button.YES) return;

  const start = Date.now();
  const done = [];
  try {
    for (let i = 0; i < matches.length; i++) {
      if (Date.now() - start > SLIP_TIME_BUDGET_MS) break;
      regenerateSlipForRow_(matches[i]);
      done.push(matches[i]);
    }
  } catch (e) {
    ui.alert('Stopped after ' + done.length + ' slip(s): ' + e.message);
    return;
  }

  const remaining = matches.slice(done.length);
  let msg = 'New slips created: ' + done.length + '.\nThe new links are in column AO.' +
    '\nNo emails were sent. Use "Send salary slips by email" to send the corrected slips.';
  if (remaining.length) {
    msg += '\n\nGoogle\'s time limit was reached. ' + remaining.length + ' still pending: ' +
      remaining.map(function (m) { return m.empId; }).join(', ') +
      '\nRun this menu item again' + (text ? ' with those IDs' : ' (leave blank)') + ' to continue.';
  }
  ui.alert(msg);
}

function makeMatch_(tab, sheet, cols, e) {
  return {
    tab: tab, sheet: sheet, cols: cols, e: e,
    empId: String(e.row[cols.empId - 1]).trim(),
    empName: e.row[cols.empName - 1],
    payMonth: extractPayMonth_(tab)
  };
}

// Rows matching the typed Employee IDs (case-insensitive). Also returns IDs not found.
function findEmployeeRows_(codes) {
  const want = {};
  codes.forEach(function (c) { want[String(c).trim().toLowerCase()] = false; });
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const matches = [];
  getTargetSheets_().forEach(function (name) {
    const sheet = ss.getSheetByName(name);
    const cols = resolveColumns_(sheet);
    readEmployeeRows_(sheet, cols).forEach(function (e) {
      const id = String(e.row[cols.empId - 1]).trim().toLowerCase();
      if (want.hasOwnProperty(id)) {
        want[id] = true;
        matches.push(makeMatch_(name, sheet, cols, e));
      }
    });
  });
  const notFound = codes.filter(function (c) { return !want[String(c).trim().toLowerCase()]; });
  return { matches: matches, notFound: notFound };
}

// Rows that already have a slip but whose sheet data changed since it was made.
function findOutdatedRows_() {
  const allProps = PropertiesService.getDocumentProperties().getProperties();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const matches = [];
  getTargetSheets_().forEach(function (name) {
    const sheet = ss.getSheetByName(name);
    const cols = resolveColumns_(sheet);
    const payMonth = extractPayMonth_(name);
    readEmployeeRows_(sheet, cols).forEach(function (e) {
      const link = e.row[cols.pdfLink - 1];
      if (!link || String(link).trim() === '') return;
      if (isSlipOutdated_(e.row, cols, payMonth, allProps)) matches.push(makeMatch_(name, sheet, cols, e));
    });
  });
  return matches;
}

function regenerateSlipForRow_(m) {
  const docProps = PropertiesService.getDocumentProperties();
  const payMonth = m.payMonth;
  const empId = m.e.row[m.cols.empId - 1];
  const keySlip = 'slip:' + payMonth + ':' + empId;
  const keyHash = 'hash:' + payMonth + ':' + empId;
  const keyMail = 'emailed:' + payMonth + ':' + empId;
  const keyRev = 'revised:' + payMonth + ':' + empId;
  if (docProps.getProperty(keyMail) === 'true') docProps.setProperty(keyRev, 'true'); // earlier slip was already sent

  // 1. Remove the old PDF(s) and clear the link in column AO
  const existing = m.e.row[m.cols.pdfLink - 1];
  if (existing && String(existing).trim() !== '') trashOldSlip_(existing);
  const stored = docProps.getProperty(keySlip);
  if (stored && stored !== String(existing).trim()) trashOldSlip_(stored);
  m.sheet.getRange(m.e.sheetRow, m.cols.pdfLink).clearContent();
  docProps.deleteProperty(keySlip);
  docProps.deleteProperty(keyHash);
  docProps.deleteProperty(keyMail);
  SpreadsheetApp.flush();

  // 2. Re-read the row so the slip uses the latest values, then generate
  const lastCol = Math.max(m.sheet.getLastColumn(), m.cols.email, m.cols.pdfLink, m.cols.mlwf);
  const freshRow = m.sheet.getRange(m.e.sheetRow, 1, 1, lastCol).getValues()[0];
  const placeholders = buildPlaceholders_(freshRow, m.cols, payMonth);
  const outputFolder = getOrCreateSubfolder_(DriveApp.getFolderById(CONFIG.OUTPUT_FOLDER_ID), payMonth);
  const slip = createSlipPdf_(placeholders, empId, m.empName, payMonth, outputFolder);

  // 3. Save the new link, and the fingerprint so auto-detection stays in sync
  m.sheet.getRange(m.e.sheetRow, m.cols.pdfLink).setValue(slip.url);
  docProps.setProperty(keySlip, slip.url);
  docProps.setProperty(keyHash, fingerprint_(placeholders));
  SpreadsheetApp.flush();
}

/* ---------------------------------------------------------------------- */
/* MENU ACTIONS                                                            */
/* ---------------------------------------------------------------------- */

function menuClearMonthly() {
  const ui = SpreadsheetApp.getUi();
  const tabs = getTargetSheets_();
  if (!tabs.length) { ui.alert('No "PF ESIC" / "NO PF ESIC" tab found.'); return; }
  tabs.forEach(function (name) { clearMonthlyColumns(name); });
  ui.alert('Monthly columns cleared on: ' + tabs.join(', '));
}

function menuGenerateSlips() {
  const ui = SpreadsheetApp.getUi();
  const tabs = getTargetSheets_();
  if (!tabs.length) {
    ui.alert('No "PF ESIC" / "NO PF ESIC" tab found. Tab names must look like "PF ESIC Nov 2026".');
    return;
  }
  syncRegisterTitles_();
  deleteContinuationTriggers_();
  let res;
  try {
    res = generateSlipsBatch_('generate');
  } catch (e) { ui.alert('Stopped: ' + e.message); return; }
  if (!res.done) {
    scheduleContinuation_('continueSlipGeneration');
    ui.alert(res.made + ' slips made so far. Google\'s time limit was reached, so the script will ' +
      'CONTINUE AUTOMATICALLY every minute and email you when all slips are finished. ' +
      'Please do not run it again.');
    return;
  }
  ui.alert('Slips finished (' + res.made + ' made or updated in this run) for: ' + tabs.join(', ') +
    '\nSaved in the "' + extractPayMonth_(tabs[0]) + '" subfolder of the slips folder.' +
    '\nSlips for employees whose data did not change were left as they are.' +
    '\nNo emails were sent. After adding emails in column AQ, use "Send salary slips by email".');
}

function menuSendEmails() {
  const ui = SpreadsheetApp.getUi();
  if (!getTargetSheets_().length) { ui.alert('No "PF ESIC" / "NO PF ESIC" tab found.'); return; }

  let pending;
  try { pending = getPendingEmails_(); } catch (e) { ui.alert('Stopped: ' + e.message); return; }
  if (!pending.length) {
    ui.alert('Nobody to email. Everyone with an address in AQ has already been emailed (or has no slip yet / is on hold / has an outdated slip that needs regenerating).');
    return;
  }
  const shown = pending.slice(0, 20).join('\n') + (pending.length > 20 ? '\n...and ' + (pending.length - 20) + ' more' : '');
  const ok = ui.alert('Send ' + pending.length + ' email(s) to:', shown + '\n\nEveryone else is skipped. Continue?', ui.ButtonSet.YES_NO);
  if (ok !== ui.Button.YES) return;

  deleteContinuationTriggers_();
  let res;
  try {
    res = generateSlipsBatch_('email');
  } catch (e) { ui.alert('Stopped: ' + e.message); return; }
  if (!res.done) {
    scheduleContinuation_('continueEmailSending');
    ui.alert(res.made + ' emails sent so far. The script will CONTINUE AUTOMATICALLY every minute ' +
      'and email you when finished. Please do not run it again.');
    return;
  }
  ui.alert('Emails sent: ' + res.made + '.\nOnly rows with an email in AQ, a generated slip, ' +
    'not on hold, not outdated and not already emailed were sent.');
}

const SLIP_TIME_BUDGET_MS = 4.5 * 60 * 1000;

function generateSlipsBatch_(mode) {
  const start = Date.now();
  let made = 0;
  const tabs = getTargetSheets_();
  for (let i = 0; i < tabs.length; i++) {
    const r = generateSalarySlips(tabs[i], start, mode);
    made += r.made;
    if (!r.finished) return { done: false, made: made };
  }
  return { done: true, made: made };
}

function scheduleContinuation_(handler) {
  ScriptApp.newTrigger(handler).timeBased().after(60 * 1000).create();
}

function deleteContinuationTriggers_() {
  ScriptApp.getProjectTriggers().forEach(function (t) {
    const h = t.getHandlerFunction();
    if (h === 'continueSlipGeneration' || h === 'continueEmailSending') ScriptApp.deleteTrigger(t);
  });
}

function continueSlipGeneration() {
  deleteContinuationTriggers_();
  const me = Session.getEffectiveUser().getEmail();
  try {
    const res = generateSlipsBatch_('generate');
    if (!res.done) { scheduleContinuation_('continueSlipGeneration'); return; }
    MailApp.sendEmail(me, 'Salary slips finished', 'All salary slips for ' + getWorkingPayMonth_() + ' are generated.');
  } catch (e) {
    MailApp.sendEmail(me, 'Salary slip generation stopped', 'Error: ' + e.message);
  }
}

function getPendingEmails_() {
  const props = PropertiesService.getDocumentProperties().getProperties();
  const out = [];
  getTargetSheets_().forEach(function (name) {
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(name);
    const cols = resolveColumns_(sheet);
    const payMonth = extractPayMonth_(name);
    readEmployeeRows_(sheet, cols).forEach(function (e) {
      if (e.onHold) return;
      if (isSlipOutdated_(e.row, cols, payMonth, props)) return; // regenerate first
      const link = e.row[cols.pdfLink - 1];
      const addr = e.row[cols.email - 1];
      if (!link || String(link).trim() === '' || !addr || String(addr).trim() === '') return;
      if (props['emailed:' + payMonth + ':' + e.row[cols.empId - 1]] === 'true') return;
      out.push(e.row[cols.empName - 1] + ' (' + String(addr).trim() + ')');
    });
  });
  return out;
}

function continueEmailSending() {
  deleteContinuationTriggers_();
  const me = Session.getEffectiveUser().getEmail();
  try {
    const res = generateSlipsBatch_('email');
    if (!res.done) { scheduleContinuation_('continueEmailSending'); return; }
    MailApp.sendEmail(me, 'Salary slip emails finished', 'All pending salary slip emails for ' + getWorkingPayMonth_() + ' are sent.');
  } catch (e) {
    MailApp.sendEmail(me, 'Salary slip emailing stopped', 'Error: ' + e.message);
  }
}

function menuArchiveMonth() {
  const ui = SpreadsheetApp.getUi();
  try {
    const payMonth = getWorkingPayMonth_();
    ui.alert('Saved ' + payMonth + ' as a new Google Sheet:\n' + archiveMonthAsSheet(payMonth));
  } catch (e) { ui.alert('Could not archive: ' + e.message); }
}

function menuResetEmailLogCurrentMonth() {
  const payMonth = getWorkingPayMonth_();
  const props = PropertiesService.getDocumentProperties();
  const prefix = 'emailed:' + payMonth + ':';
  const revPrefix = 'revised:' + payMonth + ':';
  Object.keys(props.getProperties()).forEach(function (k) {
    if (k.indexOf(prefix) === 0 || k.indexOf(revPrefix) === 0) props.deleteProperty(k);
  });
  SpreadsheetApp.getUi().alert('Email log cleared for ' + payMonth + '.');
}

function menuStartNewMonth() {
  const ui = SpreadsheetApp.getUi();
  const tabs = getTargetSheets_();
  if (!tabs.length) { ui.alert('No "PF ESIC" / "NO PF ESIC" tab found.'); return; }

  const oldMonth = extractPayMonth_(tabs[0]);
  const suggested = getCurrentPayMonth_();
  const resp = ui.prompt('Start new month',
    'Tabs are currently for ' + shortMonthLabel_(oldMonth) + '.\nType the NEW pay month (e.g. ' +
    shortMonthLabel_(suggested) + '), or leave blank to use ' + shortMonthLabel_(suggested) + ':',
    ui.ButtonSet.OK_CANCEL);
  if (resp.getSelectedButton() !== ui.Button.OK) return;

  const newMonth = parseMonthInput_(resp.getResponseText().trim() || suggested);
  if (!newMonth) {
    ui.alert('Please type the month like "Nov 2026".');
    return;
  }
  if (newMonth === oldMonth) {
    // Same month: only rename the tabs to the short format (no archive, no clearing)
    const ssSame = SpreadsheetApp.getActiveSpreadsheet();
    const renamed = [];
    tabs.forEach(function (name) {
      const prefix = /^\s*NO\s+PF/i.test(name) ? 'NO PF ESIC' : 'PF ESIC';
      const shortName = prefix + ' ' + shortMonthLabel_(newMonth);
      if (name !== shortName) {
        ssSame.getSheetByName(name).setName(shortName);
        renamed.push(shortName);
      }
    });
    ui.alert(renamed.length
      ? 'Same month, so nothing was archived or cleared.\nTabs renamed to: ' + renamed.join(', ')
      : 'Tabs are already named for ' + shortMonthLabel_(newMonth) + '.');
    return;
  }

  const oldMonths = tabs.map(extractPayMonth_).filter(function (m, i, a) { return a.indexOf(m) === i; });
  try {
    oldMonths.forEach(function (m) { archiveMonthAsSheet(m); });
  } catch (e) {
    ui.alert('Nothing was changed. Archive failed: ' + e.message);
    return;
  }

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  tabs.forEach(function (name) {
    const sheet = ss.getSheetByName(name);
    const prefix = /^\s*NO\s+PF/i.test(name) ? 'NO PF ESIC' : 'PF ESIC';
    const newName = prefix + ' ' + shortMonthLabel_(newMonth);   // e.g. PF ESIC Nov 2026
    sheet.setName(newName);
    updateRegisterTitle_(sheet, newMonth);                        // heading keeps the full month
    clearMonthlyColumns(newName);
  });
  ui.alert('Done. Old month saved as a new Google Sheet. Tabs renamed to ' + shortMonthLabel_(newMonth) +
    ', heading updated, monthly columns cleared.');
}

function updateRegisterTitle_(sheet, payMonth) {
  const rows = CONFIG.HEADER_ROW - 1;
  const range = sheet.getRange(1, 1, rows, sheet.getLastColumn());
  const values = range.getValues();
  const formulas = range.getFormulas();
  const newText = CONFIG.TITLE_TEXT + payMonth;
  values.forEach(function (r, i) {
    r.forEach(function (v, j) {
      const cell = sheet.getRange(i + 1, j + 1);
      const f = formulas[i][j];
      if (f) {
        if (CONFIG.TITLE_PATTERN.test(f)) cell.setFormula(f.replace(CONFIG.TITLE_PATTERN, newText));
      } else if (typeof v === 'string' && CONFIG.TITLE_PATTERN.test(v)) {
        cell.setValue(v.replace(CONFIG.TITLE_PATTERN, newText));
      }
    });
  });
}

function syncRegisterTitles_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  getTargetSheets_().forEach(function (name) {
    updateRegisterTitle_(ss.getSheetByName(name), extractPayMonth_(name));
  });
}

function menuUpdateHeading() {
  const ui = SpreadsheetApp.getUi();
  const tabs = getTargetSheets_();
  if (!tabs.length) { ui.alert('No "PF ESIC" / "NO PF ESIC" tab found.'); return; }
  syncRegisterTitles_();
  ui.alert('Heading updated on: ' + tabs.join(', '));
}

/* ---------------------------------------------------------------------- */
/* SLIP GENERATION                                                         */
/* ---------------------------------------------------------------------- */

function generateSalarySlips(sheetName, startTime, mode) {
  mode = mode || 'generate';
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(sheetName);
  if (!sheet) throw new Error('Sheet not found: ' + sheetName);

  const cols = resolveColumns_(sheet);
  const payMonth = extractPayMonth_(sheetName);
  const outputFolder = getOrCreateSubfolder_(DriveApp.getFolderById(CONFIG.OUTPUT_FOLDER_ID), payMonth);
  const started = startTime || Date.now();
  const rows = readEmployeeRows_(sheet, cols);
  const docProps = PropertiesService.getDocumentProperties();
  const allProps = docProps.getProperties();
  let made = 0;

  for (let i = 0; i < rows.length; i++) {
    const e = rows[i];
    const empId = e.row[cols.empId - 1];
    const empName = e.row[cols.empName - 1];
    const existing = e.row[cols.pdfLink - 1];
    const hasLink = existing && String(existing).trim() !== '';

    // ---------- EMAIL MODE ----------
    if (mode === 'email') {
      if (!hasLink || e.onHold) continue;
      const addr = e.row[cols.email - 1];
      if (!addr || String(addr).trim() === '') continue;
      if (isSlipOutdated_(e.row, cols, payMonth, allProps)) continue; // regenerate first
      if (Date.now() - started > SLIP_TIME_BUDGET_MS) {
        SpreadsheetApp.flush();
        return { finished: false, made: made };
      }
      if (trySendFromLink_(e.row, cols, empId, empName, String(existing), payMonth)) made++;
      continue;
    }

    // ---------- GENERATE MODE ----------
    const placeholders = buildPlaceholders_(e.row, cols, payMonth);
    const fp = fingerprint_(placeholders);
    const hashKey = 'hash:' + payMonth + ':' + empId;
    const savedFp = allProps[hashKey];

    if (hasLink && slipLinkValid_(existing, empId, payMonth, allProps)) {
      if (!savedFp) {                 // old slip from before this feature: save baseline, keep it
        docProps.setProperty(hashKey, fp);
        continue;
      }
      if (savedFp === fp) continue;   // nothing changed -> skip
      // data changed -> remove old PDF and regenerate
      trashOldSlip_(existing);
      if (allProps['emailed:' + payMonth + ':' + empId] === 'true') {
        docProps.setProperty('revised:' + payMonth + ':' + empId, 'true'); // earlier slip was already sent
      }
      docProps.deleteProperty('emailed:' + payMonth + ':' + empId);
    }

    if (Date.now() - started > SLIP_TIME_BUDGET_MS) {
      SpreadsheetApp.flush();
      return { finished: false, made: made };
    }

    const slip = createSlipPdf_(placeholders, empId, empName, payMonth, outputFolder);
    sheet.getRange(e.sheetRow, cols.pdfLink).setValue(slip.url);
    docProps.setProperty('slip:' + payMonth + ':' + empId, slip.url);
    docProps.setProperty(hashKey, fp);
    SpreadsheetApp.flush();
    made++;
  }
  SpreadsheetApp.flush();
  return { finished: true, made: made };
}

function slipLinkValid_(existing, empId, payMonth, allProps) {
  const link = String(existing).trim();
  const stored = allProps['slip:' + payMonth + ':' + empId];
  if (stored) return stored === link;
  const m = link.match(/[-\w]{25,}/);
  if (!m) return false;
  try {
    const n = DriveApp.getFileById(m[0]).getName();
    return n.indexOf(' - ' + empId + ' - ') >= 0 && n.indexOf(payMonth) >= 0;
  } catch (err) { return false; }
}

function trySendFromLink_(row, cols, empId, empName, pdfUrl, payMonth) {
  const email = row[cols.email - 1];
  if (!email || String(email).trim() === '') return false;
  const sentKey = 'emailed:' + payMonth + ':' + empId;
  if (PropertiesService.getDocumentProperties().getProperty(sentKey) === 'true') return false;

  const m = pdfUrl.match(/[-\w]{25,}/);
  if (!m) return false;
  try {
    const file = DriveApp.getFileById(m[0]);
    const fname = file.getName();
    if (fname.indexOf(' - ' + empId + ' - ') < 0 || fname.indexOf(payMonth) < 0) {
      Logger.log('Skipped ' + empName + ': PDF name does not match employee/month (' + fname + ')');
      return false;
    }
    maybeSendSlipEmail_(row, cols, empId, empName, file, payMonth);
    return true;
  } catch (err) {
    Logger.log('Could not email ' + empName + ': ' + err.message);
    return false;
  }
}

function maybeSendSlipEmail_(row, cols, empId, empName, pdfFile, payMonth) {
  const email = row[cols.email - 1];
  if (!email || String(email).trim() === '') return;

  const props = PropertiesService.getDocumentProperties();
  const sentKey = 'emailed:' + payMonth + ':' + empId;
  if (props.getProperty(sentKey) === 'true') return;

  const revKey = 'revised:' + payMonth + ':' + empId;
  const isRevised = props.getProperty(revKey) === 'true';
  const subject = (isRevised ? 'Revised Salary Slip - ' : 'Salary Slip - ') + payMonth;
  const body = isRevised
    ? 'Dear ' + empName + ',\n\nPlease find attached your REVISED salary slip for ' + payMonth +
      '. It replaces the salary slip sent earlier; please disregard the previous one.' +
      '\n\nRegards,\nICARE Lift System'
    : 'Dear ' + empName + ',\n\nPlease find attached your salary slip for ' + payMonth +
      '.\n\nRegards,\nICARE Lift System';

  MailApp.sendEmail({
    to: String(email).trim(),
    subject: subject,
    body: body,
    attachments: [pdfFile.getAs(MimeType.PDF)]
  });
  props.setProperty(sentKey, 'true');
  if (isRevised) props.deleteProperty(revKey);
}

// Whole-rupee formatting (used for money fields)
function fmtNum_(v) {
  if (typeof v !== 'number' || isNaN(v)) return v;
  return String(Math.round(v));
}

// Keeps decimals (4.5 stays 4.5, 26 stays 26). Used for leave/days fields.
function fmtDays_(v) {
  if (typeof v !== 'number' || isNaN(v)) return v;
  return String(Math.round(v * 100) / 100);
}

function buildPlaceholders_(row, cols, payMonth) {
  const g = function (f) { return cols[f] ? row[cols[f] - 1] : ''; };
  const isBlank = function (v) { return v === '' || v === null || v === undefined; };
  const totalPay = !isBlank(g('totalPayment')) ? g('totalPayment') : g('totalEarnings');
  const totalEarn = !isBlank(g('totalEarnings')) ? g('totalEarnings') : g('totalPayment');
  const fmtDate = function (v) {
    return v instanceof Date ? Utilities.formatDate(v, Session.getScriptTimeZone(), 'dd-MMM-yyyy') : v;
  };
  return {
    '{{PayMonth}}': payMonth,
    '{{EmployeeName}}': g('empName'),
    '{{JoinDate}}': fmtDate(g('joinDate')),
    '{{EmployeeID}}': g('empId'),
    '{{Designation}}': g('designation'),
    '{{LeaveBalance}}': fmtDays_(g('balanceLeave')),
    '{{SalaryDays}}': fmtDays_(g('salaryDays')),
    '{{PresentDays}}': fmtDays_(g('presentDays')),
    '{{PFUAN}}': g('pfuan'),
    '{{PAN}}': g('pan'),
    '{{ESICNumber}}': g('esicNo'),
    '{{Basic}}': fmtNum_(g('basic')),
    '{{Conveyance}}': fmtNum_(g('conveyance')),
    '{{ExtraAllowance}}': fmtNum_(g('extraAllow')),
    '{{Overtime}}': fmtNum_(g('overtime')),
    '{{TotalEarnings}}': fmtNum_(totalEarn),
    '{{Total Payement}}}': fmtNum_(totalPay),
    '{{Total Payment}}}': fmtNum_(totalPay),
    '{{Total Payement}}': fmtNum_(totalPay),
    '{{Total Payment}}': fmtNum_(totalPay),
    '{{TotalPayement}}': fmtNum_(totalPay),
    '{{TotalPayment}}': fmtNum_(totalPay),
    '{{Leave}}': fmtNum_(g('leave')),
    '{{LessAdvance}}': fmtNum_(g('lessAdvance')),
    '{{PF}}': fmtNum_(g('pf')),
    '{{ESIC}}': fmtNum_(g('esic')),
    '{{PT}}': fmtNum_(g('pt')),
    '{{MLWF}}': fmtNum_(g('mlwf')),
    '{{TotalDeductionAdd}}': fmtNum_(g('totalDeduction')),
    '{{Total Deduction Add}}': fmtNum_(g('totalDeduction')),
    '{{TotalDeduction}}': fmtNum_(g('totalDeduction')),
    '{{Total Deduction}}': fmtNum_(g('totalDeduction')),
    '{{NetSalary}}': fmtNum_(g('netSalary'))
  };
}

function createSlipPdf_(placeholders, empId, empName, payMonth, outputFolder) {
  const copyName = 'Salary Slip - ' + empId + ' - ' + empName + ' - ' + payMonth;
  const copyFile = DriveApp.getFileById(CONFIG.TEMPLATE_DOC_ID).makeCopy(copyName, outputFolder);
  const doc = DocumentApp.openById(copyFile.getId());
  const body = doc.getBody();
  Object.keys(placeholders).forEach(function (key) {
    const val = placeholders[key];
    body.replaceText(escapeForRegex_(key), (val === undefined || val === null) ? '' : String(val));
  });
  doc.saveAndClose();

  const pdfBlob = DriveApp.getFileById(copyFile.getId()).getAs('application/pdf');
  const pdfFile = outputFolder.createFile(pdfBlob).setName(copyName + '.pdf');
  copyFile.setTrashed(true);
  return { url: pdfFile.getUrl(), file: pdfFile };
}

function escapeForRegex_(s) { return s.replace(/[.*+?^${}()|[\]\\]/g, '\\$&'); }

/* ---------------------------------------------------------------------- */
/* ARCHIVE -> NEW GOOGLE SHEET EVERY MONTH                                 */
/* ---------------------------------------------------------------------- */

function archiveMonthAsSheet(payMonth) {
  if (!CONFIG.ARCHIVE_FOLDER_ID || CONFIG.ARCHIVE_FOLDER_ID.indexOf('PASTE_') === 0) {
    throw new Error('Set CONFIG.ARCHIVE_FOLDER_ID to your archive folder ID first.');
  }
  const tabs = getTabsForPayMonth_(payMonth);
  if (!tabs.length) throw new Error('No "PF ESIC" / "NO PF ESIC" tab found for ' + payMonth);

  const monthFolder = getOrCreateSubfolder_(DriveApp.getFolderById(CONFIG.ARCHIVE_FOLDER_ID), payMonth);
  const fileName = payMonth + ' Salary Calculation';
  const existing = monthFolder.getFilesByName(fileName);

  const src = SpreadsheetApp.getActiveSpreadsheet();
  let dest, createdNew = false;
  if (existing.hasNext()) {
    dest = SpreadsheetApp.openById(existing.next().getId());
  } else {
    dest = SpreadsheetApp.create(fileName);
    createdNew = true;
  }
  const defaultSheet = createdNew ? dest.getSheets()[0] : null;

  tabs.forEach(function (name) {
    if (!createdNew && dest.getSheetByName(name)) return;       // already archived
    const s = src.getSheetByName(name);
    const copy = s.copyTo(dest).setName(name);
    const keepCols = letterToCol_(CONFIG.ARCHIVE_LAST_COL);
    const numRows = Math.max(s.getLastRow(), 1);
    const srcRange = s.getRange(1, 1, numRows, keepCols);
    const formulas = srcRange.getFormulas();
    const values = srcRange.getValues();

    let refsBeyond = false;
    const refPattern = /(?:^|[^A-Za-z_])\$?([A-Z]{1,3})\$?\d+/g;
    const combined = formulas.map(function (fr, i) {
      return fr.map(function (f, j) {
        if (!f) return values[i][j];
        if (f.indexOf('!') >= 0) return values[i][j];
        let mm;
        refPattern.lastIndex = 0;
        while ((mm = refPattern.exec(f)) !== null) {
          if (letterToCol_(mm[1]) > keepCols) refsBeyond = true;
        }
        return f;
      });
    });
    copy.getRange(1, 1, numRows, keepCols).setValues(combined);

    if (!refsBeyond && copy.getMaxColumns() > keepCols) {
      copy.deleteColumns(keepCols + 1, copy.getMaxColumns() - keepCols);
    }
  });
  if (defaultSheet) dest.deleteSheet(defaultSheet);
  SpreadsheetApp.flush();

  if (createdNew) DriveApp.getFileById(dest.getId()).moveTo(monthFolder);
  return dest.getUrl();
}

/* ---------------------------------------------------------------------- */
/* MONTHLY CLEAR                                                           */
/* ---------------------------------------------------------------------- */

function clearMonthlyColumns(sheetName) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(sheetName);
  if (!sheet) throw new Error('Sheet not found: ' + sheetName);

  const cols = resolveColumns_(sheet);
  const rows = readEmployeeRows_(sheet, cols);
  if (!rows.length) return;

  const a1 = [];
  rows.forEach(function (e) {
    CONFIG.CLEAR_COLUMNS.forEach(function (L) { a1.push(L + e.sheetRow); });
  });
  sheet.getRangeList(a1).clearContent();

  const mlwfCells = rows.map(function (e) { return sheet.getRange(e.sheetRow, cols.mlwf).getA1Notation(); });
  const monthName = extractPayMonth_(sheetName).split(' ')[0];
  if (CONFIG.MLWF_MONTHS.indexOf(monthName) >= 0) {
    sheet.getRangeList(mlwfCells).setValue(CONFIG.MLWF_AMOUNT);
  } else {
    sheet.getRangeList(mlwfCells).setValue(0);
  }
  SpreadsheetApp.flush();
}
