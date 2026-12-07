/**
 * Marian Roman Catholic Secondary School
 * Teacher Administration Tool: Apps Script backend (API)
 *
 * The web page lives on GitHub Pages. This script receives its requests.
 * Staff enter the shared school access code (kept in the Settings tab, never
 * in GitHub) and stay signed in on that device for 30 days. The script then
 * saves to this Sheet and creates the PDF reports.
 *
 * Paste into Code.gs in an Apps Script project bound to the Google Sheet
 * (Extensions > Apps Script). Check SETTINGS, run setup() once, then deploy
 * as a web app. See README.md in the GitHub repository.
 */

/* ================= SETTINGS ================= */
var SETTINGS = {
  // The school access code is NOT kept here. Type it in the Settings tab of
  // the Sheet (cell B2), or use the menu: Teacher Administration > Set school access code.

  // The GitHub Pages address, ending with a slash.
  SITE_URL: 'https://marianrcs.github.io/CMTool/'
};
/* ============================================ */

var CURRENT_USER = '';

var SHEETS = {
  AUDITS: 'Audits',
  RESPONSES: 'Responses',
  FOLLOWUPS: 'Follow-ups',
  LISTS: 'Lists',
  SETTINGS: 'Settings',
  CLASSES: 'Classes',
  LEARNERS: 'Learners',
  PERIODS: 'Period Register',
  ATTLOG: 'Attendance Log',
  DASHBOARD: 'Dashboard'
};

var COLOURS = {
  gold: '#D38F19', goldSoft: '#FBF1DF', blue: '#79B5D8', blueSoft: '#EAF4FA',
  ink: '#1A1A1A', white: '#FFFFFF', no: '#B3261E', noSoft: '#FCEBEA'
};

var HEADERS = {
  Audits: ['Audit ID', 'Form', 'Submitted', 'Year', 'Term', 'Audit date', 'Teacher', 'Subject', 'Grade',
    'Monitor', 'Monitor role', 'Curriculum section (ATP)', 'Topic', 'Time frame',
    'Met (Yes)', 'Not met', 'N/A', 'Compliance', 'Avg rating', 'Overall comments', 'Status', 'Submitted by (email)',
    'Teacher name', 'Teacher date', 'Teacher comment',
    'DH name', 'DH date', 'DH comment',
    'Principal name', 'Principal date', 'Principal comment', 'Report PDF'],
  Responses: ['Audit ID', 'Form', 'Year', 'Term', 'Audit date', 'Teacher', 'Subject', 'Grade', 'Monitor',
    'Section', 'Ref', 'Criterion', 'Response', 'Score', 'Selections', 'Comment',
    'Remedial action', 'Responsible', 'Due date'],
  FollowUps: ['Follow-up ID', 'Audit ID', 'Form', 'Teacher', 'Subject', 'Grade', 'Ref', 'Criterion',
    'Remedial action', 'Responsible', 'Due date', 'Status', 'Date closed', 'Notes'],
  Lists: ['Teachers', 'Subjects', 'Grades', 'Monitors'],
  Settings: ['Setting', 'Value'],
  Classes: ['Class ID', 'Class', 'Grade', 'Added by', 'Added'],
  Learners: ['Learner ID', 'Class ID', 'Class', 'Learner name', 'Active (Yes/No)', 'Added by', 'Added'],
  Periods: ['Entry ID', 'Date', 'Day', 'Period', 'Teacher', 'Class ID', 'Class', 'Subject', 'Topic done', 'Time in', 'Time out',
    'Enrolled', 'Present', 'Absent', 'Late', 'Absent learners', 'Late learners', 'No class', 'Saved', 'Verified by (DH/Principal)', 'Verified on'],
  AttLog: ['Entry ID', 'Date', 'Period', 'Class ID', 'Class', 'Learner ID', 'Learner', 'Status', 'Excused', 'Teacher', 'Subject']
};

// Column positions used in code (1-based)
var A = { id: 1, form: 2, status: 21, email: 22, teacherName: 23, pdf: 32 };
var REPORT_FOLDER = 'Marian Teacher Administration Reports';
var SIGN_COLS = { teacher: 23, hod: 26, principal: 29 };
var WORKFLOW = {
  'Teacher File Audit': ['teacher', 'hod', 'principal'],
  'Lesson Plan and Learner Books': ['teacher']
};
var STATUS_FOR = { teacher: 'Awaiting teacher', hod: 'Awaiting Departmental Head', principal: 'Awaiting Principal' };

/* ---------------- Menu and web app ---------------- */

function onOpen() {
  SpreadsheetApp.getUi().createMenu('Teacher Administration')
    .addItem('Run setup (first time only)', 'setup')
    .addItem('Set school access code', 'setSchoolCode')
    .addItem('Rebuild dashboard', 'buildDashboard')
    .addItem('Rebuild PDF for selected audit', 'rebuildSelectedReport')
    .addToUi();
}

/** Anyone opening the Apps Script link directly is sent to the website. */
function doGet() {
  var url = SETTINGS.SITE_URL;
  return HtmlService.createHtmlOutput(
    '<div style="font-family:Century Gothic,Arial,sans-serif;padding:40px;text-align:center">'
    + '<h2>Marian Teacher Administration Tool</h2><p>The tool has moved to its own address.</p>'
    + '<p><a href="' + url + '" target="_top" style="background:#1A1A1A;color:#fff;padding:12px 20px;border-radius:8px;text-decoration:none">Open the tool</a></p></div>')
    .setTitle('Marian Teacher Administration Tool');
}

/** Requests that need a signed-in device. */
var API_ = {
  getInitData: function () { return getInitData(); },
  submitAudit: function (p) { return submitAudit(p); },
  getPending: function () { return getPending(); },
  signOff: function (id, role, name, comment) { return signOff(id, role, name, comment); },
  getReportPdf: function (id) { return getReportPdf(id); },
  getRegInit: function () { return getRegInit(); },
  getLearners: function (classId) { return getLearners(classId); },
  saveClass: function (o) { return saveClass(o); },
  addLearners: function (classId, names, by) { return addLearners(classId, names, by); },
  setLearnerActive: function (id, active) { return setLearnerActive(id, active); },
  getDay: function (teacher, date) { return getDay(teacher, date); },
  savePeriod: function (e) { return savePeriod(e); },
  getWeek: function (classId, monday) { return getWeek(classId, monday); },
  setExcused: function (classId, learnerId, date, excused) { return setExcused(classId, learnerId, date, excused); },
  verifyDay: function (teacher, date, name) { return verifyDay(teacher, date, name); }
};

/** Requests used to sign in (no session yet). */
var PUBLIC_ = {
  checkCode: function (code) { return checkSchoolCode_(code); }
};

var SESSION_DAYS = 30;        // how long a device stays signed in
var MAX_WRONG = 20;           // wrong codes allowed (from everyone) ...
var WRONG_WINDOW_MIN = 15;    // ... in this many minutes before entry pauses

function doPost(e) {
  var out;
  try {
    var req = JSON.parse(e.postData.contents || '{}');
    if (PUBLIC_[req.action]) {
      out = { ok: true, data: PUBLIC_[req.action].apply(null, req.args || []) };
    } else {
      checkSession_(req.token);
      var fn = API_[req.action];
      if (!fn) throw apiError_('Unknown request', 'bad_request');
      out = { ok: true, data: fn.apply(null, req.args || []) };
    }
  } catch (err) {
    out = { ok: false, error: String(err && err.message ? err.message : err), code: (err && err.code) || '' };
  }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

/* ---------------- Shared school access code ---------------- */

function checkSchoolCode_(code) {
  var current = schoolCode_();
  if (!current) throw apiError_('The school access code has not been set yet. Ask the person who manages the tool.', 'setup');
  var cache = CacheService.getScriptCache();
  var wrong = Number(cache.get('wrong_codes') || 0);
  if (wrong >= MAX_WRONG) throw apiError_('Too many wrong codes have been tried. Please wait 15 minutes and try again.', 'rate');
  if (String(code || '').trim().toLowerCase() !== current.toLowerCase()) {
    cache.put('wrong_codes', String(wrong + 1), WRONG_WINDOW_MIN * 60);
    throw apiError_('That code is not right. Check with your Departmental Head or the office.', 'code');
  }
  var expires = Date.now() + SESSION_DAYS * 24 * 3600 * 1000;
  return { token: signToken_(expires), expires: expires };
}

/** A signed pass that works until it expires or the school code is changed. */
function signToken_(expires) {
  var body = expires + '.' + codeStamp_();
  return body + '.' + mac_(body);
}

function checkSession_(token) {
  var parts = String(token || '').split('.');
  if (parts.length !== 3) throw apiError_('Please enter the school access code.', 'auth');
  var body = parts[0] + '.' + parts[1];
  if (mac_(body) !== parts[2]) throw apiError_('Please enter the school access code.', 'auth');
  if (Number(parts[0]) < Date.now()) throw apiError_('Your 30 days are up. Please enter the school access code again.', 'auth');
  if (parts[1] !== codeStamp_()) throw apiError_('The school access code has changed. Please enter the new code.', 'auth');
  return true;
}

/** Short fingerprint of the current code, so changing the code signs everyone out. */
function codeStamp_() { return mac_('code|' + schoolCode_().toLowerCase()).slice(0, 12); }

function mac_(text) {
  var props = PropertiesService.getScriptProperties();
  var secret = props.getProperty('TOKEN_SECRET');
  if (!secret) { secret = Utilities.getUuid() + Utilities.getUuid(); props.setProperty('TOKEN_SECRET', secret); }
  return Utilities.base64EncodeWebSafe(Utilities.computeHmacSha256Signature(text, secret)).replace(/=+$/, '');
}

/** Reads the code from the Settings tab (kept for five minutes). */
function schoolCode_() {
  var cache = CacheService.getScriptCache();
  var hit = cache.get('school_code');
  if (hit !== null) return hit;
  var sh = SpreadsheetApp.getActive().getSheetByName(SHEETS.SETTINGS);
  var code = sh ? String(sh.getRange('B2').getDisplayValue() || '').trim() : '';
  cache.put('school_code', code, 300);
  return code;
}

/** Menu item: change the school access code. */
function setSchoolCode() {
  var ui = SpreadsheetApp.getUi();
  var r = ui.prompt('School access code', 'Type the new code staff will use (at least 6 characters). Everyone will need to enter it again.', ui.ButtonSet.OK_CANCEL);
  if (r.getSelectedButton() !== ui.Button.OK) return;
  var code = r.getResponseText().trim();
  if (code.length < 6) { ui.alert('The code needs at least 6 characters.'); return; }
  SpreadsheetApp.getActive().getSheetByName(SHEETS.SETTINGS).getRange('B2').setValue(code);
  CacheService.getScriptCache().remove('school_code');
  ui.alert('Done. Staff now sign in with: ' + code);
}

/** Runs when the Sheet is edited: a changed code applies straight away. */
function onEdit(e) {
  try {
    if (e && e.range && e.range.getSheet().getName() === SHEETS.SETTINGS) CacheService.getScriptCache().remove('school_code');
  } catch (err) {}
}

function normEmail_(x) { return String(x || '').trim().toLowerCase(); }

function hash_(s) {
  return Utilities.base64EncodeWebSafe(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, String(s))).slice(0, 43);
}

function apiError_(msg, code) { var e = new Error(msg); e.code = code; return e; }

/* ---------------- Setup ---------------- */

function setup() {
  var ss = SpreadsheetApp.getActive();
  makeSheet_(ss, SHEETS.AUDITS, HEADERS.Audits);
  makeSheet_(ss, SHEETS.RESPONSES, HEADERS.Responses);
  makeSheet_(ss, SHEETS.FOLLOWUPS, HEADERS.FollowUps);
  var lists = makeSheet_(ss, SHEETS.LISTS, HEADERS.Lists);
  var set = makeSheet_(ss, SHEETS.SETTINGS, HEADERS.Settings);
  if (!set.getRange('A2').getValue()) {
    set.getRange('A2:A3').setValues([['School access code'], ['How it works']]);
    set.getRange('B3').setValue('Staff enter this code once per device and stay signed in for 30 days. Change the code each term or when someone leaves: everyone then has to enter the new code. Never put the code in GitHub.');
  }
  if (!set.getRange('A4').getValue()) set.getRange('A4:A5').setValues([['District'], ['Principal']]);
  set.getRange('B2').setBackground(COLOURS.goldSoft).setFontWeight('bold');
  regSetup_();
  set.setColumnWidth(1, 200); set.setColumnWidth(2, 520); set.getRange('B3').setWrap(true);

  // Starter lists (edit these in the Lists tab)
  if (lists.getLastRow() < 2) {
    var subjects = ['Accounting', 'Afrikaans First Additional Language', 'Business Studies', 'Creative Arts',
      'Economic and Management Sciences', 'Economics', 'English Home Language', 'Geography', 'History',
      'Life Orientation', 'Life Sciences', 'Mathematical Literacy', 'Mathematics', 'Natural Sciences',
      'Physical Sciences', 'Social Sciences', 'Technology'];
    var grades = ['8', '9', '10', '11', '12'];
    subjects.forEach(function (s, i) { lists.getRange(i + 2, 2).setValue(s); });
    grades.forEach(function (g, i) { lists.getRange(i + 2, 3).setNumberFormat('@').setValue(g); });
    lists.getRange('A2').setNote('Add one teacher per row, e.g. "Ms A. Adams"');
    lists.getRange('D2').setNote('Add everyone who conducts audits (DHs, Deputy Principal, Principal)');
  }

  // Formats
  var audits = ss.getSheetByName(SHEETS.AUDITS);
  audits.getRange('C:C').setNumberFormat('yyyy-mm-dd hh:mm');
  audits.getRange('F:F').setNumberFormat('yyyy-mm-dd');
  audits.getRange('R:R').setNumberFormat('0%');
  audits.getRange('S:S').setNumberFormat('0.0');
  audits.getRange('X:X').setNumberFormat('yyyy-mm-dd');
  audits.getRange('AA:AA').setNumberFormat('yyyy-mm-dd');
  audits.getRange('AD:AD').setNumberFormat('yyyy-mm-dd');
  audits.setColumnWidth(A.pdf, 220);
  ss.getSheetByName(SHEETS.RESPONSES).getRange('E:E').setNumberFormat('yyyy-mm-dd');
  ss.getSheetByName(SHEETS.RESPONSES).getRange('S:S').setNumberFormat('yyyy-mm-dd');

  var fu = ss.getSheetByName(SHEETS.FOLLOWUPS);
  fu.getRange('K:K').setNumberFormat('yyyy-mm-dd');
  fu.getRange('M:M').setNumberFormat('yyyy-mm-dd');
  var rule = SpreadsheetApp.newDataValidation().requireValueInList(['Open', 'In progress', 'Done'], true).build();
  fu.getRange('L2:L').setDataValidation(rule);
  var overdue = SpreadsheetApp.newConditionalFormatRule()
    .whenFormulaSatisfied('=AND($A2<>"",$L2<>"Done",$K2<TODAY())')
    .setBackground(COLOURS.noSoft).setFontColor(COLOURS.no)
    .setRanges([fu.getRange('A2:N')]).build();
  var done = SpreadsheetApp.newConditionalFormatRule()
    .whenFormulaSatisfied('=$L2="Done"')
    .setFontColor('#8D8D8D')
    .setRanges([fu.getRange('A2:N')]).build();
  fu.setConditionalFormatRules([done, overdue]);

  reportFolder_();
  buildDashboard();

  var def = ss.getSheetByName('Sheet1');
  if (def && def.getLastRow() === 0 && ss.getSheets().length > 1) ss.deleteSheet(def);
  ss.setActiveSheet(ss.getSheetByName(SHEETS.SETTINGS));
  CacheService.getScriptCache().remove('school_code');
  SpreadsheetApp.getActive().toast(schoolCode_() ? 'Setup complete.' : 'Setup complete. Now type the school access code in the Settings tab, cell B2.', 'Teacher Administration', 10);
}

function makeSheet_(ss, name, headers) {
  var sh = ss.getSheetByName(name) || ss.insertSheet(name);
  sh.getRange(1, 1, 1, headers.length).setValues([headers])
    .setBackground(COLOURS.ink).setFontColor(COLOURS.white).setFontWeight('bold')
    .setFontFamily('Century Gothic').setWrap(true).setVerticalAlignment('middle');
  sh.setFrozenRows(1);
  sh.getRange(1, 1, sh.getMaxRows(), headers.length).setFontFamily('Century Gothic');
  sh.setRowHeight(1, 36);
  return sh;
}

/* ---------------- Dashboard ---------------- */

function buildDashboard() {
  var ss = SpreadsheetApp.getActive();
  var sh = ss.getSheetByName(SHEETS.DASHBOARD) || ss.insertSheet(SHEETS.DASHBOARD, 0);
  sh.clear();
  sh.getRange('A:H').setFontFamily('Century Gothic');
  sh.setColumnWidth(1, 300); sh.setColumnWidths(2, 6, 130);

  sh.getRange('A1').setValue('Marian RC Secondary School: Teacher Administration Dashboard')
    .setFontSize(16).setFontWeight('bold');
  sh.getRange('A2').setValue('Updates automatically as audits are submitted. Filter by year and term below.')
    .setFontColor('#5C5C5C');
  sh.getRange('A1:H1').setBorder(null, null, true, null, null, null, COLOURS.gold, SpreadsheetApp.BorderStyle.SOLID_THICK);

  // Filters
  sh.getRange('A4').setValue('Year').setFontWeight('bold');
  sh.getRange('B4').setValue(new Date().getFullYear());
  sh.getRange('A5').setValue('Term (leave blank for all)').setFontWeight('bold');
  sh.getRange('B4:B5').setBackground(COLOURS.goldSoft);
  var termRule = SpreadsheetApp.newDataValidation().requireValueInList(['1', '2', '3', '4'], true).setAllowInvalid(false).build();
  sh.getRange('B5').setDataValidation(termRule);

  // Helper condition strings
  var yr = 'Audits!$D$2:$D,$B$4';
  var tm = 'Audits!$E$2:$E,IF($B$5="","<>",$B$5)';
  var ryr = 'Responses!$C$2:$C,$B$4';
  var rtm = 'Responses!$D$2:$D,IF($B$5="","<>",$B$5)';

  // Headline figures
  var kpi = [
    ['Teacher File Audits', '=COUNTIFS(Audits!$B$2:$B,"Teacher File Audit",' + yr + ',' + tm + ')'],
    ['Lesson Plan checks', '=COUNTIFS(Audits!$B$2:$B,"Lesson Plan and Learner Books",' + yr + ',' + tm + ')'],
    ['Average compliance (Teacher File)', '=IFERROR(AVERAGEIFS(Audits!$R$2:$R,Audits!$B$2:$B,"Teacher File Audit",' + yr + ',' + tm + '),"-")'],
    ['Average lesson plan rating (out of 4)', '=IFERROR(AVERAGEIFS(Audits!$S$2:$S,Audits!$B$2:$B,"Lesson Plan and Learner Books",' + yr + ',' + tm + '),"-")'],
    ['Audits awaiting sign-off', '=COUNTIFS(Audits!$A$2:$A,"<>",Audits!$U$2:$U,"<>Complete")'],
    ['Open follow-ups', '=COUNTIFS(\'Follow-ups\'!$A$2:$A,"<>",\'Follow-ups\'!$L$2:$L,"<>Done")'],
    ['Overdue follow-ups', '=COUNTIFS(\'Follow-ups\'!$A$2:$A,"<>",\'Follow-ups\'!$L$2:$L,"<>Done",\'Follow-ups\'!$K$2:$K,"<"&TODAY())']
  ];
  sh.getRange('A7').setValue('Headline figures').setFontWeight('bold').setFontSize(12);
  sh.getRange(8, 1, kpi.length, 2).setValues(kpi);
  sh.getRange('B10').setNumberFormat('0%');
  sh.getRange('B11').setNumberFormat('0.0');
  sh.getRange(8, 2, kpi.length, 1).setFontWeight('bold').setHorizontalAlignment('center').setBackground(COLOURS.blueSoft);
  sh.getRange('B14').setFontColor(COLOURS.no);

  // Compliance by section
  var sections = ['1. Planning documents in the Teacher File', '1. LTSM in the Teacher File', '1. Learner evidence',
    '2. Assessment', '3. Moderation', '4. Recording and Reporting', '5. Monitoring and Support', 'B. Learner Writing Books'];
  var r0 = 17;
  sh.getRange(r0, 1).setValue('Compliance by section').setFontWeight('bold').setFontSize(12);
  sh.getRange(r0 + 1, 1, 1, 4).setValues([['Section', 'Met', 'Not met', 'Compliance']])
    .setBackground(COLOURS.ink).setFontColor(COLOURS.white).setFontWeight('bold');
  sections.forEach(function (s, i) {
    var r = r0 + 2 + i;
    var base = 'Responses!$J$2:$J,$A' + r + ',' + ryr + ',' + rtm;
    sh.getRange(r, 1, 1, 4).setValues([[s,
      '=COUNTIFS(' + base + ',Responses!$M$2:$M,"Yes")',
      '=COUNTIFS(' + base + ',Responses!$M$2:$M,"No")',
      '=IFERROR(B' + r + '/(B' + r + '+C' + r + '),"-")']]);
  });
  var secRange = sh.getRange(r0 + 2, 4, sections.length, 1);
  secRange.setNumberFormat('0%');
  var low = SpreadsheetApp.newConditionalFormatRule().whenNumberLessThan(0.7)
    .setBackground(COLOURS.noSoft).setFontColor(COLOURS.no).setRanges([secRange]).build();
  var high = SpreadsheetApp.newConditionalFormatRule().whenNumberGreaterThanOrEqualTo(0.9)
    .setBackground(COLOURS.blueSoft).setRanges([secRange]).build();
  sh.setConditionalFormatRules([low, high]);

  // By teacher
  var r1 = r0 + 3 + sections.length + 1;
  var termFilter = '"&IF($B$5="",""," and E = "&$B$5)&"';
  sh.getRange(r1, 1).setValue('Teacher File Audits by teacher').setFontWeight('bold').setFontSize(12);
  sh.getRange(r1 + 1, 1).setFormula('=IFERROR(QUERY(Audits!$A$1:$U,"select G, count(A), avg(R), sum(P) where B = \'Teacher File Audit\' and D = "&$B$4&"' + termFilter + ' group by G order by avg(R) label G \'Teacher\', count(A) \'Audits\', avg(R) \'Avg compliance\', sum(P) \'Items not met\'",1),"No audits yet")');
  sh.getRange(r1 + 2, 3, 200, 1).setNumberFormat('0%');

  // Most common gaps (to the right)
  sh.getRange('F7').setValue('Most common items not met').setFontWeight('bold').setFontSize(12);
  sh.getRange('F8').setFormula('=IFERROR(QUERY(Responses!$A$1:$S,"select K, L, count(A) where M = \'No\' and C = "&$B$4&"' + termFilter.replace('E =', 'D =') + ' group by K, L order by count(A) desc limit 15 label K \'Ref\', L \'Criterion\', count(A) \'Times not met\'",1),"No gaps recorded yet")');
  sh.setColumnWidth(7, 380);

  sh.setFrozenRows(2);
  SpreadsheetApp.getActive().toast('Dashboard rebuilt', 'Teacher Administration', 4);
}

/* ---------------- Called from the web app ---------------- */

function getInitData() {
  var sh = SpreadsheetApp.getActive().getSheetByName(SHEETS.LISTS);
  var out = { teachers: [], subjects: [], grades: [], monitors: [] };
  if (sh && sh.getLastRow() > 1) {
    var vals = sh.getRange(2, 1, sh.getLastRow() - 1, 4).getDisplayValues();
    vals.forEach(function (row) {
      if (row[0]) out.teachers.push(row[0]);
      if (row[1]) out.subjects.push(row[1]);
      if (row[2]) out.grades.push(row[2]);
      if (row[3]) out.monitors.push(row[3]);
    });
  }
  return { email: currentEmail_(), lists: out };
}

function submitAudit(p) {
  if (!p || !p.details || !p.rows) throw new Error('Nothing to save');
  var lock = LockService.getScriptLock();
  var id;
  lock.waitLock(20000);
  try {
    var ss = SpreadsheetApp.getActive();
    var d = p.details;
    id = makeId_(p, ss);
    var now = new Date();
    var auditDate = toDate_(d.auditDate);
    var s = p.stats || {};

    ss.getSheetByName(SHEETS.AUDITS).appendRow([
      id, p.formName, now, num_(d.year), num_(d.term), auditDate, d.teacher, d.subject, String(d.grade),
      d.monitor, d.monitorRole || '', d.atp || '', d.topic || '', d.timeFrame || '',
      s.yes || 0, s.no || 0, s.na || 0,
      s.compliance == null ? '' : s.compliance,
      s.avgRating == null ? '' : s.avgRating,
      p.overall || '', firstStatus_(p.formName), currentEmail_(),
      '', '', '', '', '', '', '', '', '', ''
    ]);

    var rows = p.rows.map(function (r) {
      return [id, p.formName, num_(d.year), num_(d.term), auditDate, d.teacher, d.subject, String(d.grade), d.monitor,
        r.section, r.ref, r.criterion, r.response, r.score === '' ? '' : r.score, r.selections, r.comment,
        r.action, r.responsible, r.due ? toDate_(r.due) : ''];
    });
    if (rows.length) {
      var resp = ss.getSheetByName(SHEETS.RESPONSES);
      resp.getRange(resp.getLastRow() + 1, 1, rows.length, rows[0].length).setValues(rows);
    }

    var fuRows = p.rows.filter(function (r) { return r.followUp; }).map(function (r, i) {
      return [id + '-F' + (i + 1), id, p.formName, d.teacher, d.subject, String(d.grade), r.ref, r.criterion,
        r.action, r.responsible, r.due ? toDate_(r.due) : '', 'Open', '', ''];
    });
    if (fuRows.length) {
      var fu = ss.getSheetByName(SHEETS.FOLLOWUPS);
      fu.getRange(fu.getLastRow() + 1, 1, fuRows.length, fuRows[0].length).setValues(fuRows);
    }
  } finally {
    lock.releaseLock();
  }
  var report = safeReport_(id);
  return { id: id, report: report };
}

function getPending() {
  var sh = SpreadsheetApp.getActive().getSheetByName(SHEETS.AUDITS);
  if (!sh || sh.getLastRow() < 2) return [];
  var v = sh.getRange(2, 1, sh.getLastRow() - 1, HEADERS.Audits.length).getValues();
  var tz = Session.getScriptTimeZone();
  function fmt(x) { return x instanceof Date ? Utilities.formatDate(x, tz, 'yyyy-MM-dd') : String(x || ''); }
  var out = [];
  v.forEach(function (r) {
    if (!r[0]) return;
    var so = {};
    Object.keys(SIGN_COLS).forEach(function (role) {
      var c = SIGN_COLS[role] - 1;
      if (r[c]) so[role] = { name: r[c], date: fmt(r[c + 1]), comment: r[c + 2] };
    });
    out.push({
      id: r[0], form: r[1], year: r[3], term: r[4], auditDate: fmt(r[5]), teacher: r[6], subject: r[7], grade: String(r[8]),
      monitor: r[9], no: r[15], compliance: r[17] === '' ? null : r[17], avgRating: r[18] === '' ? null : r[18],
      status: r[A.status - 1], signoffs: so, pdfUrl: r[A.pdf - 1] || ''
    });
  });
  return out.reverse().slice(0, 300);
}

function signOff(id, role, name, comment) {
  if (!SIGN_COLS[role]) throw new Error('Unknown role');
  if (!name) throw new Error('Name is required');
  var lock = LockService.getScriptLock();
  var status;
  lock.waitLock(20000);
  try {
    var sh = SpreadsheetApp.getActive().getSheetByName(SHEETS.AUDITS);
    var ids = sh.getRange(2, 1, Math.max(sh.getLastRow() - 1, 1), 1).getValues();
    var rowIndex = -1;
    for (var i = 0; i < ids.length; i++) { if (ids[i][0] === id) { rowIndex = i + 2; break; } }
    if (rowIndex < 0) throw new Error('Audit ' + id + ' not found');

    var row = sh.getRange(rowIndex, 1, 1, HEADERS.Audits.length).getValues()[0];
    var steps = WORKFLOW[row[A.form - 1]] || [];
    var next = null;
    for (var j = 0; j < steps.length; j++) { if (!row[SIGN_COLS[steps[j]] - 1]) { next = steps[j]; break; } }
    if (next !== role) throw new Error('This audit is not waiting for ' + role + ' sign-off');

    var stamp = comment ? comment : '';
    var email = currentEmail_();
    if (email) stamp = (stamp ? stamp + ' ' : '') + '[' + email + ']';
    sh.getRange(rowIndex, SIGN_COLS[role], 1, 3).setValues([[name, new Date(), stamp]]);

    var remaining = steps.slice(steps.indexOf(role) + 1);
    status = remaining.length ? STATUS_FOR[remaining[0]] : 'Complete';
    sh.getRange(rowIndex, A.status).setValue(status);
  } finally {
    lock.releaseLock();
  }
  return { status: status, report: safeReport_(id) };
}


/* ---------------- Period register and class attendance ---------------- */
/* The registers are kept in their own Google Sheet ("Marian Registers"), separate
   from the curriculum monitoring Sheet. Its link is in Settings, cell B6. */

var REG_TABS = {};
var REG_BOOK_ = null;

function bookFor_(name) {
  if (!REG_TABS[SHEETS.CLASSES]) [SHEETS.CLASSES, SHEETS.LEARNERS, SHEETS.PERIODS, SHEETS.ATTLOG].forEach(function (t) { REG_TABS[t] = true; });
  return REG_TABS[name] ? regBook_() : SpreadsheetApp.getActive();
}

/** The registers Sheet, from the link in Settings!B6. */
function regBook_() {
  if (REG_BOOK_) return REG_BOOK_;
  var st = SpreadsheetApp.getActive().getSheetByName(SHEETS.SETTINGS);
  var link = st ? String(st.getRange('B6').getValue() || '') : '';
  var m = /[-\w]{25,}/.exec(link);
  if (!m) throw new Error('The registers Sheet is not set up yet. Run setup in Apps Script.');
  REG_BOOK_ = SpreadsheetApp.openById(m[0]);
  return REG_BOOK_;
}

/** Creates the registers Sheet the first time, next to this Sheet in Drive. */
function ensureRegBook_() {
  var ss = SpreadsheetApp.getActive();
  var st = ss.getSheetByName(SHEETS.SETTINGS);
  try { return regBook_(); } catch (e) {}
  var book = SpreadsheetApp.create('Marian Registers ' + new Date().getFullYear());
  try {
    var parents = DriveApp.getFileById(ss.getId()).getParents();
    if (parents.hasNext()) DriveApp.getFileById(book.getId()).moveTo(parents.next());
  } catch (e) {}
  st.getRange('A6').setValue('Registers sheet');
  st.getRange('B6').setValue(book.getUrl());
  st.getRange('A7').setValue('New school year');
  st.getRange('B7').setValue('To start a fresh register Sheet for a new year, clear cell B6 and run setup again (or paste the link of another Sheet in B6). Classes and learners are then added again for the new year.');
  st.getRange('B7').setWrap(true);
  REG_BOOK_ = book;
  return book;
}


var PERIODS_PER_DAY = 7;
var DAY_NAMES = ['Sunday', 'Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday'];

function regSetup_() {
  var ss = ensureRegBook_();
  makeSheet_(ss, SHEETS.CLASSES, HEADERS.Classes);
  var lr = makeSheet_(ss, SHEETS.LEARNERS, HEADERS.Learners);
  var pr = makeSheet_(ss, SHEETS.PERIODS, HEADERS.Periods);
  var al = makeSheet_(ss, SHEETS.ATTLOG, HEADERS.AttLog);
  ss.getSheetByName(SHEETS.CLASSES).getRange('C:C').setNumberFormat('@');
  lr.getRange('G:G').setNumberFormat('yyyy-mm-dd');
  pr.getRange('B:B').setNumberFormat('yyyy-mm-dd');
  pr.getRange('J:K').setNumberFormat('@');
  pr.getRange('S:S').setNumberFormat('yyyy-mm-dd hh:mm');
  pr.getRange('U:U').setNumberFormat('yyyy-mm-dd hh:mm');
  al.getRange('B:B').setNumberFormat('yyyy-mm-dd');
  lr.setColumnWidth(4, 240); pr.setColumnWidth(9, 260); pr.setColumnWidth(16, 300);
  var blank = ss.getSheetByName('Sheet1');
  if (blank && blank.getLastRow() === 0 && ss.getSheets().length > 1) ss.deleteSheet(blank);
}

function readRows_(name, width) {
  var sh = bookFor_(name).getSheetByName(name);
  if (!sh || sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, width).getValues();
}

function iso_(x) {
  if (x instanceof Date) return Utilities.formatDate(x, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  return String(x || '').slice(0, 10);
}

function hhmm_(x) {
  if (x instanceof Date) return Utilities.formatDate(x, Session.getScriptTimeZone(), 'HH:mm');
  return String(x || '');
}

function newId_(prefix) {
  return prefix + Date.now().toString(36).toUpperCase() + Math.floor(Math.random() * 1296).toString(36).toUpperCase();
}

function slug_(s) { return String(s || '').toLowerCase().replace(/[^a-z0-9]+/g, '-').replace(/^-|-$/g, '').slice(0, 40); }

function dayNameIso_(d) {
  var p = String(d).split('-');
  return DAY_NAMES[new Date(Number(p[0]), Number(p[1]) - 1, Number(p[2])).getDay()];
}

/** Classes (with learner counts) and school details for the register screens. */
function getRegInit() {
  var counts = {};
  readRows_(SHEETS.LEARNERS, HEADERS.Learners.length).forEach(function (r) {
    if (r[0] && String(r[4]) !== 'No') counts[r[1]] = (counts[r[1]] || 0) + 1;
  });
  var classes = readRows_(SHEETS.CLASSES, HEADERS.Classes.length).filter(function (r) { return r[0]; }).map(function (r) {
    return { id: String(r[0]), name: String(r[1]), grade: String(r[2]), count: counts[r[0]] || 0 };
  });
  classes.sort(function (a, b) { return a.name.localeCompare(b.name, undefined, { numeric: true }); });
  var st = SpreadsheetApp.getActive().getSheetByName(SHEETS.SETTINGS);
  var district = '', principal = '';
  if (st) { district = st.getRange('B4').getDisplayValue(); principal = st.getRange('B5').getDisplayValue(); }
  return { classes: classes, periods: PERIODS_PER_DAY, settings: { district: district, principal: principal } };
}

function getLearners(classId) {
  var list = readRows_(SHEETS.LEARNERS, HEADERS.Learners.length).filter(function (r) { return r[0] && String(r[1]) === String(classId); }).map(function (r) {
    return { id: String(r[0]), name: String(r[3]), active: String(r[4]) !== 'No' };
  });
  list.sort(function (a, b) { return a.name.localeCompare(b.name); });
  return list;
}

/** Adds a class, or returns the existing one with the same name. */
function saveClass(o) {
  var name = String(o && o.name || '').trim();
  if (!name) throw new Error('Type the class name, for example 10A.');
  var lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    var rows = readRows_(SHEETS.CLASSES, HEADERS.Classes.length);
    for (var i = 0; i < rows.length; i++) {
      if (String(rows[i][1]).trim().toLowerCase() === name.toLowerCase()) {
        return { id: String(rows[i][0]), name: String(rows[i][1]), grade: String(rows[i][2]), count: getLearners(rows[i][0]).filter(function (l) { return l.active; }).length, existed: true };
      }
    }
    var id = newId_('C');
    regBook_().getSheetByName(SHEETS.CLASSES).appendRow([id, name, String(o.grade || ''), String(o.by || ''), new Date()]);
    return { id: id, name: name, grade: String(o.grade || ''), count: 0 };
  } finally { lock.releaseLock(); }
}

/** Adds learner names to a class (skips names already in it). Returns the class list. */
function addLearners(classId, names, by) {
  var cls = classRow_(classId);
  if (!cls) throw new Error('That class no longer exists.');
  var lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    var existing = {};
    getLearners(classId).forEach(function (l) { existing[l.name.trim().toLowerCase()] = l; });
    var sh = regBook_().getSheetByName(SHEETS.LEARNERS);
    var now = new Date(), add = [];
    (names || []).forEach(function (n) {
      n = String(n || '').replace(/\s+/g, ' ').trim();
      if (!n) return;
      var key = n.toLowerCase();
      if (existing[key]) {
        if (!existing[key].active) setLearnerActive(existing[key].id, true);
        return;
      }
      existing[key] = { name: n, active: true };
      add.push([newId_('L'), classId, cls.name, n, 'Yes', String(by || ''), now]);
    });
    if (add.length) sh.getRange(sh.getLastRow() + 1, 1, add.length, add[0].length).setValues(add);
    return getLearners(classId);
  } finally { lock.releaseLock(); }
}

function setLearnerActive(learnerId, active) {
  var sh = regBook_().getSheetByName(SHEETS.LEARNERS);
  var rows = readRows_(SHEETS.LEARNERS, 1);
  for (var i = 0; i < rows.length; i++) {
    if (String(rows[i][0]) === String(learnerId)) { sh.getRange(i + 2, 5).setValue(active ? 'Yes' : 'No'); return true; }
  }
  throw new Error('Learner not found.');
}

function classRow_(classId) {
  var rows = readRows_(SHEETS.CLASSES, HEADERS.Classes.length);
  for (var i = 0; i < rows.length; i++) if (String(rows[i][0]) === String(classId)) return { id: String(rows[i][0]), name: String(rows[i][1]), grade: String(rows[i][2]) };
  return null;
}

/** One teacher's register for one day. */
function getDay(teacher, date) {
  var t = String(teacher || '').trim().toLowerCase();
  var rows = readRows_(SHEETS.PERIODS, HEADERS.Periods.length).filter(function (r) {
    return r[0] && String(r[4]).trim().toLowerCase() === t && iso_(r[1]) === date;
  });
  var ids = {}; rows.forEach(function (r) { ids[r[0]] = true; });
  var marks = {};
  readRows_(SHEETS.ATTLOG, HEADERS.AttLog.length).forEach(function (r) {
    if (ids[r[0]]) { (marks[r[0]] = marks[r[0]] || {})[r[5]] = String(r[7]) === 'Late' ? 'L' : 'A'; }
  });
  return rows.map(function (r) {
    return {
      period: Number(r[3]), classId: String(r[5]), className: String(r[6]), subject: String(r[7]), topic: String(r[8]),
      timeIn: hhmm_(r[9]), timeOut: hhmm_(r[10]), enrolled: r[11], present: r[12], absent: r[13], late: r[14],
      absentNames: String(r[15]), lateNames: String(r[16]), free: String(r[17]) === 'Yes',
      savedAt: r[18] instanceof Date ? hhmm_(r[18]) : '', verifiedBy: String(r[19] || ''), verifiedAt: r[20] instanceof Date ? iso_(r[20]) : '',
      marks: marks[r[0]] || {}
    };
  });
}

/** Saves (or replaces) one period and its absent/late learners. */
function savePeriod(e) {
  var teacher = String(e && e.teacher || '').trim();
  var date = String(e && e.date || '');
  var p = Number(e && e.period);
  if (!teacher) throw new Error('Type the teacher name.');
  if (!/^\d{4}-\d{2}-\d{2}$/.test(date)) throw new Error('Choose a date.');
  if (!(p >= 1 && p <= PERIODS_PER_DAY)) throw new Error('Unknown period.');
  var free = !!e.free;
  var cls = free ? null : classRow_(e.classId);
  if (!free && !cls) throw new Error('Choose a class.');

  var lock = LockService.getScriptLock(); lock.waitLock(25000);
  try {
    var ss = regBook_();
    var entryId = 'PR-' + date.replace(/-/g, '') + '-P' + p + '-' + slug_(teacher);
    var learners = free ? [] : getLearners(cls.id).filter(function (l) { return l.active; });
    var names = {}; learners.forEach(function (l) { names[l.id] = l.name; });
    var abs = [], late = [];
    Object.keys(e.marks || {}).forEach(function (id) {
      if (!names[id]) return;
      if (e.marks[id] === 'A') abs.push(id); else if (e.marks[id] === 'L') late.push(id);
    });
    var now = new Date();
    var row = [entryId, toDate_(date), dayNameIso_(date), p, teacher, free ? '' : cls.id, free ? '' : cls.name,
      String(e.subject || ''), String(e.topic || ''), String(e.timeIn || ''), String(e.timeOut || ''),
      learners.length, learners.length - abs.length, abs.length, late.length,
      abs.map(function (id) { return names[id]; }).join('; '), late.map(function (id) { return names[id]; }).join('; '),
      free ? 'Yes' : '', now, '', ''];

    var ps = ss.getSheetByName(SHEETS.PERIODS);
    var ids = readRows_(SHEETS.PERIODS, 1);
    var at = -1;
    for (var i = 0; i < ids.length; i++) if (String(ids[i][0]) === entryId) { at = i + 2; break; }
    if (at > 0) ps.getRange(at, 1, 1, row.length).setValues([row]);   // an edit clears any DH verification
    else ps.getRange(ps.getLastRow() + 1, 1, 1, row.length).setValues([row]);

    // Replace this period's learner rows, keeping any "excused" already given for that learner and day
    var log = ss.getSheetByName(SHEETS.ATTLOG);
    var all = readRows_(SHEETS.ATTLOG, HEADERS.AttLog.length);
    var excused = {}, mine = [];
    all.forEach(function (r, idx) {
      if (String(r[0]) === entryId) mine.push(idx + 2);
      if (iso_(r[1]) === date && String(r[8]) === 'Yes') excused[r[5]] = true;
    });
    deleteRowList_(log, mine);
    var add = [];
    abs.forEach(function (id) { add.push([entryId, toDate_(date), p, cls.id, cls.name, id, names[id], 'Absent', excused[id] ? 'Yes' : '', teacher, String(e.subject || '')]); });
    late.forEach(function (id) { add.push([entryId, toDate_(date), p, cls.id, cls.name, id, names[id], 'Late', '', teacher, String(e.subject || '')]); });
    if (add.length) log.getRange(log.getLastRow() + 1, 1, add.length, add[0].length).setValues(add);
    return { entryId: entryId, savedAt: hhmm_(now), enrolled: learners.length, absent: abs.length, late: late.length };
  } finally { lock.releaseLock(); }
}

/** Deletes the given sheet rows, grouping neighbours so it stays quick. */
function deleteRowList_(sh, rows) {
  rows.sort(function (a, b) { return b - a; });
  var i = 0;
  while (i < rows.length) {
    var end = rows[i], start = end;
    while (i + 1 < rows.length && rows[i + 1] === start - 1) { i++; start = rows[i]; }
    sh.deleteRows(start, end - start + 1);
    i++;
  }
}

/** A week (Monday to Friday) of attendance for one class. */
function getWeek(classId, monday) {
  var p = String(monday).split('-');
  var base = new Date(Number(p[0]), Number(p[1]) - 1, Number(p[2]));
  var dates = [];
  for (var i = 0; i < 5; i++) { var d = new Date(base); d.setDate(base.getDate() + i); dates.push(iso_(d)); }
  var inWeek = {}; dates.forEach(function (x) { inWeek[x] = true; });

  var records = {};
  readRows_(SHEETS.PERIODS, HEADERS.Periods.length).forEach(function (r) {
    var d = iso_(r[1]);
    if (r[0] && String(r[5]) === String(classId) && inWeek[d] && String(r[17]) !== 'Yes') {
      records[d] = records[d] || [];
      if (records[d].indexOf(Number(r[3])) < 0) records[d].push(Number(r[3]));
    }
  });
  var marks = [];
  readRows_(SHEETS.ATTLOG, HEADERS.AttLog.length).forEach(function (r) {
    var d = iso_(r[1]);
    if (r[0] && String(r[3]) === String(classId) && inWeek[d]) {
      marks.push({ date: d, period: Number(r[2]), learnerId: String(r[5]), name: String(r[6]), status: String(r[7]), excused: String(r[8]) === 'Yes', teacher: String(r[9]), subject: String(r[10]) });
    }
  });
  return { dates: dates, learners: getLearners(classId), records: records, marks: marks };
}

/** Marks a learner's absences on one day as excused (or not). */
function setExcused(classId, learnerId, date, excused) {
  var sh = regBook_().getSheetByName(SHEETS.ATTLOG);
  var rows = readRows_(SHEETS.ATTLOG, HEADERS.AttLog.length);
  var n = 0;
  rows.forEach(function (r, i) {
    if (String(r[3]) === String(classId) && String(r[5]) === String(learnerId) && iso_(r[1]) === date && String(r[7]) === 'Absent') {
      sh.getRange(i + 2, 9).setValue(excused ? 'Yes' : ''); n++;
    }
  });
  return { updated: n };
}

/** Departmental Head or Principal confirms a teacher's register for a day. */
function verifyDay(teacher, date, name) {
  name = String(name || '').trim();
  if (!name) throw new Error('Type your name to verify the register.');
  var t = String(teacher || '').trim().toLowerCase();
  var sh = regBook_().getSheetByName(SHEETS.PERIODS);
  var rows = readRows_(SHEETS.PERIODS, HEADERS.Periods.length);
  var n = 0, now = new Date();
  rows.forEach(function (r, i) {
    if (String(r[4]).trim().toLowerCase() === t && iso_(r[1]) === date) { sh.getRange(i + 2, 20, 1, 2).setValues([[name, now]]); n++; }
  });
  if (!n) throw new Error('There is nothing saved for that day yet.');
  return { verified: n, at: iso_(now) };
}

/* ---------------- PDF reports ---------------- */

/** Called from the web app: returns the PDF for an audit, creating it if needed. */
function getReportPdf(id) {
  var found = findAudit_(id);
  if (!found) throw new Error('Audit ' + id + ' not found');
  var url = found.row[A.pdf - 1];
  if (url) {
    try {
      var f = DriveApp.getFileById(fileIdFromUrl_(url));
      if (!f.isTrashed()) return { url: url, fileName: f.getName(), base64: Utilities.base64Encode(f.getBlob().getBytes()) };
    } catch (e) { /* fall through and rebuild */ }
  }
  return generateReport_(id);
}

/** Rebuilds the PDF for one audit (menu helper for the Sheet). */
function rebuildSelectedReport() {
  var sh = SpreadsheetApp.getActiveSheet();
  var id = sh.getRange(sh.getActiveRange().getRow(), 1).getValue();
  if (sh.getName() !== SHEETS.AUDITS || !id) {
    SpreadsheetApp.getUi().alert('Select a row in the Audits tab first.');
    return;
  }
  generateReport_(id);
  SpreadsheetApp.getActive().toast('PDF rebuilt for ' + id, 'Teacher Administration', 5);
}

function safeReport_(id) {
  try { return generateReport_(id); }
  catch (e) { return { error: String(e && e.message ? e.message : e) }; }
}

function generateReport_(id) {
  var ss = SpreadsheetApp.getActive();
  var found = findAudit_(id);
  if (!found) throw new Error('Audit ' + id + ' not found');
  var a = found.row;
  var resp = ss.getSheetByName(SHEETS.RESPONSES);
  var rows = resp.getLastRow() > 1
    ? resp.getRange(2, 1, resp.getLastRow() - 1, HEADERS.Responses.length).getValues().filter(function (r) { return r[0] === id; })
    : [];

  var html = reportHtml_(a, rows);
  var fileName = safeName_(id + ' ' + a[6] + ' ' + a[7] + ' Gr' + a[8]) + '.pdf';
  var pdf = Utilities.newBlob(html, 'text/html', 'report.html').getAs('application/pdf').setName(fileName);

  // Replace the previous version, if any
  var oldUrl = a[A.pdf - 1];
  if (oldUrl) { try { DriveApp.getFileById(fileIdFromUrl_(oldUrl)).setTrashed(true); } catch (e) {} }

  var file = reportFolder_().createFile(pdf);
  ss.getSheetByName(SHEETS.AUDITS).getRange(found.rowIndex, A.pdf).setValue(file.getUrl());
  return { url: file.getUrl(), fileName: fileName, base64: Utilities.base64Encode(pdf.getBytes()) };
}

function reportHtml_(a, rows) {
  var tz = Session.getScriptTimeZone();
  function d(x) { return x instanceof Date ? Utilities.formatDate(x, tz, 'd MMM yyyy') : esc_(x); }
  function pc(x) { return (x === '' || x == null) ? '-' : Math.round(Number(x) * 100) + '%'; }
  var isTfa = a[1] === 'Teacher File Audit';
  var status = a[A.status - 1];

  // Section stats in form order
  var order = [], sec = {};
  rows.forEach(function (r) {
    var k = r[9];
    if (!sec[k]) { sec[k] = { yes: 0, no: 0, na: 0, rs: 0, rn: 0, items: [] }; order.push(k); }
    var s = sec[k], v = String(r[12]);
    if (v === 'Yes') s.yes++; else if (v === 'No') s.no++; else if (v === 'N/A') s.na++;
    else if (v && !isNaN(Number(v))) { s.rs += Number(v); s.rn++; if (Number(v) === 1) s.no++; }
    s.items.push(r);
  });

  var css = '<style>'
    + 'body{font-family:"Century Gothic",Arial,sans-serif;color:#1A1A1A;font-size:10pt;margin:0;-webkit-print-color-adjust:exact;print-color-adjust:exact}'
    + 'h1{font-size:16pt;margin:0}h2{font-size:12pt;margin:18px 0 6px;padding-bottom:3px;border-bottom:2px solid #D38F19}'
    + 'table{width:100%;border-collapse:collapse}td,th{padding:5px 6px;vertical-align:top;text-align:left}'
    + '.grid th{color:#1A1A1A;font-size:9pt;border-bottom:2px solid #1A1A1A}.grid td{border-bottom:1px solid #E2E2E2;font-size:9pt}'
    + '.sec td{background:#FBF1DF;font-weight:bold;font-size:9.5pt;color:#8A5A06;border-bottom:1px solid #D38F19}'
    + '.k{color:#5C5C5C;font-size:8pt;text-transform:uppercase}.v{font-size:10pt;padding-bottom:6px}'
    + '.stat{width:23%;background:#EAF4FA;text-align:center;padding:8px;border:1.5px solid #79B5D8}.stat b{font-size:16pt;color:#1F5A7D}'
    + '.warn{background:#FCEBEA;border-color:#B3261E}.warn b{color:#B3261E}'
    + '.no{color:#B3261E;font-weight:bold}.yes{color:#1F5A7D;font-weight:bold}.na{color:#8D8D8D}'
    + '.note{background:#FBF1DF;border:1px solid #D38F19;padding:6px 8px;font-size:9pt;margin-top:8px}'
    + '.foot{color:#8D8D8D;font-size:8pt;margin-top:18px}'
    + '</style>';

  var h = '<html><head><meta charset="utf-8">' + css + '</head><body>';
  var logo = logoDataUri_();
  h += '<table><tr>' + (logo ? '<td style="width:70px"><img src="' + logo + '" style="width:62px"></td>' : '')
    + '<td><h1>Marian Roman Catholic Secondary School</h1>'
    + '<div style="color:#1F5A7D;font-size:11pt;margin-top:2px">' + esc_(a[1]) + ' Report</div>'
    + '<div style="color:#5C5C5C;font-size:9pt;margin-top:2px">Reference ' + esc_(a[0]) + '</div></td></tr></table>';
  h += '<div style="border-top:4px solid #D38F19;margin:8px 0 12px"></div>';

  if (status !== 'Complete') {
    h += '<div class="note"><b>Interim report.</b> Sign-off is not complete yet (' + esc_(status) + ').</div>';
  }

  // Details
  var det = [
    [isTfa ? 'Subject teacher' : 'Educator', esc_(a[6])], ['Subject', esc_(a[7])], ['Grade', esc_(a[8])],
    ['Year / Term', esc_(a[3]) + ' / Term ' + esc_(a[4])], ['Date', d(a[5])],
    [isTfa ? 'Monitor' : 'Checked by', esc_(a[9]) + (a[10] ? ' (' + esc_(a[10]) + ')' : '')]
  ];
  if (!isTfa) det.push(['Curriculum section (ATP)', esc_(a[11])], ['Topic', esc_(a[12])], ['Time frame', esc_(a[13]) || '-']);
  h += '<h2>Details</h2><table>';
  for (var i = 0; i < det.length; i += 3) {
    h += '<tr>';
    for (var j = i; j < i + 3; j++) {
      h += det[j] ? '<td style="width:33%"><div class="k">' + det[j][0] + '</div><div class="v">' + det[j][1] + '</div></td>' : '<td></td>';
    }
    h += '</tr>';
  }
  h += '</table>';

  // Headline figures
  h += '<table style="margin-top:6px"><tr>'
    + (isTfa ? '<td class="stat"><b>' + pc(a[17]) + '</b><br>Compliance</td>'
             : '<td class="stat"><b>' + (a[18] === '' ? '-' : Number(a[18]).toFixed(1)) + ' / 4</b><br>Lesson plan rating</td>')
    + '<td style="width:8px"></td><td class="stat"><b>' + esc_(a[14]) + '</b><br>Met</td>'
    + '<td style="width:8px"></td><td class="stat warn"><b>' + esc_(a[15]) + '</b><br>Not met / follow-up</td>'
    + '<td style="width:8px"></td><td class="stat"><b>' + esc_(a[16]) + '</b><br>Not applicable</td></tr></table>';

  // Section summary
  h += '<h2>Results by section</h2><table class="grid"><tr><th>Section</th><th>Met</th><th>Not met</th><th>N/A</th><th>Result</th></tr>';
  order.forEach(function (k) {
    var s = sec[k];
    var res = s.rn ? (s.rs / s.rn).toFixed(1) + ' / 4' : ((s.yes + s.no) ? Math.round(s.yes / (s.yes + s.no) * 100) + '%' : '-');
    h += '<tr><td>' + esc_(k) + '</td><td>' + s.yes + '</td><td>' + s.no + '</td><td>' + s.na + '</td><td><b>' + res + '</b></td></tr>';
  });
  h += '</table>';

  // Remedial actions
  var fu = rows.filter(function (r) { return r[16]; });
  h += '<h2>Remedial actions</h2>';
  if (fu.length) {
    h += '<table class="grid"><tr><th style="width:8%">Ref</th><th style="width:32%">Criterion</th><th style="width:34%">Remedial action</th><th>Responsible</th><th>Due</th></tr>';
    fu.forEach(function (r) {
      h += '<tr><td>' + esc_(r[10]) + '</td><td>' + esc_(r[11]) + '</td><td>' + esc_(r[16]) + '</td><td>' + esc_(r[17]) + '</td><td>' + d(r[18]) + '</td></tr>';
    });
    h += '</table>';
  } else {
    h += '<p>None. All applicable criteria were met.</p>';
  }

  if (a[19]) h += '<h2>Overall comments</h2><p style="white-space:pre-wrap">' + esc_(a[19]) + '</p>';

  // Sign-off
  h += '<h2>Sign-off</h2><table class="grid"><tr><th>Role</th><th>Name</th><th>Date</th><th>Comment</th></tr>';
  h += '<tr><td>' + (isTfa ? 'Monitor' : 'Departmental Head') + '</td><td>' + esc_(a[9]) + '</td><td>' + d(a[5]) + '</td><td>Submitted</td></tr>';
  var labels = { teacher: 'Subject Teacher', hod: 'Departmental Head', principal: 'Principal' };
  (WORKFLOW[a[1]] || []).forEach(function (role) {
    var c = SIGN_COLS[role] - 1;
    h += '<tr><td>' + labels[role] + '</td><td>' + (a[c] ? esc_(a[c]) : '<span class="na">Pending</span>') + '</td><td>' + (a[c] ? d(a[c + 1]) : '') + '</td><td>' + esc_(a[c + 2]) + '</td></tr>';
  });
  h += '</table>';

  // Full checklist
  h += '<h2 style="page-break-before:always">Full checklist</h2><table class="grid"><tr><th style="width:8%">Ref</th><th style="width:47%">Criterion</th><th style="width:12%">Response</th><th>Comment / evidence</th></tr>';
  order.forEach(function (k) {
    h += '<tr class="sec"><td colspan="4">' + esc_(k) + '</td></tr>';
    sec[k].items.forEach(function (r) {
      var v = String(r[12]);
      var cls = v === 'Yes' ? 'yes' : v === 'No' ? 'no' : v === 'N/A' ? 'na' : (v === '1' ? 'no' : '');
      var shown = v ? (isNaN(Number(v)) ? v : v + ' / 4') : '';
      var note = [r[14] ? 'Selected: ' + esc_(r[14]) : '', esc_(r[15])].filter(String).join('<br>');
      h += '<tr><td>' + esc_(r[10]) + '</td><td>' + esc_(r[11]) + '</td><td class="' + cls + '">' + esc_(shown) + '</td><td>' + note + '</td></tr>';
    });
  });
  h += '</table>';

  h += '<div class="foot">Generated ' + Utilities.formatDate(new Date(), tz, 'd MMM yyyy, HH:mm') + ' from the Marian Teacher Administration Tool.</div>';
  return h + '</body></html>';
}

function reportFolder_() {
  var props = PropertiesService.getScriptProperties();
  var fid = props.getProperty('REPORT_FOLDER_ID');
  if (fid) { try { var f = DriveApp.getFolderById(fid); if (!f.isTrashed()) return f; } catch (e) {} }
  var folder = DriveApp.createFolder(REPORT_FOLDER);
  try {
    var parents = DriveApp.getFileById(SpreadsheetApp.getActive().getId()).getParents();
    if (parents.hasNext()) folder.moveTo(parents.next());
  } catch (e) {}
  props.setProperty('REPORT_FOLDER_ID', folder.getId());
  return folder;
}

function findAudit_(id) {
  var sh = SpreadsheetApp.getActive().getSheetByName(SHEETS.AUDITS);
  if (sh.getLastRow() < 2) return null;
  var v = sh.getRange(2, 1, sh.getLastRow() - 1, HEADERS.Audits.length).getValues();
  for (var i = 0; i < v.length; i++) { if (v[i][0] === id) return { row: v[i], rowIndex: i + 2 }; }
  return null;
}

/** Crest for the PDF reports, built in so it never depends on the website. */
function logoDataUri_() { return 'data:image/png;base64,' + CREST_PNG; }

function fileIdFromUrl_(url) { var m = /[-\w]{25,}/.exec(String(url)); return m ? m[0] : ''; }

function safeName_(s) { return String(s).replace(/[^A-Za-z0-9 ._-]/g, '').replace(/\s+/g, ' ').trim(); }

function esc_(x) {
  return String(x == null ? '' : x).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
}

/* ---------------- Helpers ---------------- */

function firstStatus_(form) {
  var steps = WORKFLOW[form] || [];
  return steps.length ? STATUS_FOR[steps[0]] : 'Complete';
}

function makeId_(p, ss) {
  var d = p.details;
  var subj = String(d.subject || '').replace(/[^A-Za-z]/g, '').slice(0, 4).toUpperCase() || 'SUBJ';
  var prefix = (p.formKey === 'lpb' ? 'LP' : 'TF') + '-' + d.year + '-T' + d.term + '-' + subj + '-G' + d.grade;
  var sh = ss.getSheetByName(SHEETS.AUDITS);
  var n = 1;
  if (sh.getLastRow() > 1) {
    var ids = sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues();
    ids.forEach(function (r) { if (String(r[0]).indexOf(prefix + '-') === 0) n++; });
  }
  return prefix + '-' + ('00' + n).slice(-3);
}

function toDate_(s) {
  var m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(String(s || ''));
  return m ? new Date(Number(m[1]), Number(m[2]) - 1, Number(m[3])) : s;
}

function num_(x) { var n = Number(x); return isNaN(n) ? x : n; }

function currentEmail_() {
  if (CURRENT_USER) return CURRENT_USER;
  try { return Session.getActiveUser().getEmail() || ''; } catch (e) { return ''; }
}

/* School crest (PNG), used at the top of every PDF report. */
var CREST_PNG = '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';
