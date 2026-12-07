/**
 * Marian Roman Catholic Secondary School
 * Curriculum Monitoring and Teacher File Audit: Apps Script backend (API)
 *
 * The web page lives on GitHub Pages. This script receives its requests,
 * checks that the person signed in with an allowed Google account, then
 * saves to this Sheet and creates the PDF reports.
 *
 * Paste into Code.gs in an Apps Script project bound to the Google Sheet
 * (Extensions > Apps Script). Fill in SETTINGS, run setup() once, then deploy
 * as a web app. See README.md in the GitHub repository.
 */

/* ================= SETTINGS: fill these in ================= */
var SETTINGS = {
  // OAuth client ID from Google Cloud. Must match config.js on the website.
  CLIENT_ID: 'melissa.bailey@wced.info',

  // Who may sign in is managed in the "Staff access" tab of the Sheet.
  // Optional: if the school later gets its own email domain, add it here,
  // e.g. ['marian.co.za'], and everyone on that domain is let in. Leave [] otherwise.
  ALLOWED_DOMAINS: [],

  // Optional backup list of addresses that always have access (e.g. the owner account).
  ALLOWED_EMAILS: [],

  // The GitHub Pages address, ending with a slash.
  SITE_URL: 'https://marian-rc-school.github.io/monitoring/'
};
/* =========================================================== */

var CURRENT_USER = '';

var SHEETS = {
  AUDITS: 'Audits',
  RESPONSES: 'Responses',
  FOLLOWUPS: 'Follow-ups',
  LISTS: 'Lists',
  ACCESS: 'Staff access',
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
  Access: ['Google account email', 'Name', 'Role', 'Active (Yes/No)', 'Notes']
};

// Column positions used in code (1-based)
var A = { id: 1, form: 2, status: 21, email: 22, teacherName: 23, pdf: 32 };
var REPORT_FOLDER = 'Marian Curriculum Monitoring Reports';
var SIGN_COLS = { teacher: 23, hod: 26, principal: 29 };
var WORKFLOW = {
  'Teacher File Audit': ['teacher', 'hod', 'principal'],
  'Lesson Plan and Learner Books': ['teacher']
};
var STATUS_FOR = { teacher: 'Awaiting teacher', hod: 'Awaiting Departmental Head', principal: 'Awaiting Principal' };

/* ---------------- Menu and web app ---------------- */

function onOpen() {
  SpreadsheetApp.getUi().createMenu('Curriculum Monitoring')
    .addItem('Run setup (first time only)', 'setup')
    .addItem('Rebuild dashboard', 'buildDashboard')
    .addItem('Rebuild PDF for selected audit', 'rebuildSelectedReport')
    .addToUi();
}

/** Anyone opening the Apps Script link directly is sent to the website. */
function doGet() {
  var url = SETTINGS.SITE_URL;
  return HtmlService.createHtmlOutput(
    '<div style="font-family:Century Gothic,Arial,sans-serif;padding:40px;text-align:center">'
    + '<h2>Marian Curriculum Monitoring</h2><p>The tool has moved to its own address.</p>'
    + '<p><a href="' + url + '" target="_top" style="background:#1A1A1A;color:#fff;padding:12px 20px;border-radius:8px;text-decoration:none">Open the tool</a></p></div>')
    .setTitle('Marian Curriculum Monitoring');
}

/** All requests from the website arrive here. */
var API_ = {
  getInitData: function () { return getInitData(); },
  submitAudit: function (p) { return submitAudit(p); },
  getPending: function () { return getPending(); },
  signOff: function (id, role, name, comment) { return signOff(id, role, name, comment); },
  getReportPdf: function (id) { return getReportPdf(id); }
};

function doPost(e) {
  var out;
  try {
    var req = JSON.parse(e.postData.contents || '{}');
    var user = verifyUser_(req.token);
    CURRENT_USER = user.email;
    var fn = API_[req.action];
    if (!fn) throw apiError_('Unknown request', 'bad_request');
    out = { ok: true, data: fn.apply(null, req.args || []) };
  } catch (err) {
    out = { ok: false, error: String(err && err.message ? err.message : err), code: (err && err.code) || '' };
  }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

/** Checks the Google sign-in token and the email address against SETTINGS. */
function verifyUser_(token) {
  if (SETTINGS.CLIENT_ID.indexOf('PASTE') === 0) throw apiError_('The tool is not set up yet: fill in SETTINGS in Code.gs.', 'forbidden');
  if (!token) throw apiError_('Please sign in.', 'auth');
  var cache = CacheService.getScriptCache();
  var key = 'tok_' + Utilities.base64EncodeWebSafe(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, token)).slice(0, 40);
  var hit = cache.get(key);
  if (hit) return JSON.parse(hit);

  var res = UrlFetchApp.fetch('https://oauth2.googleapis.com/tokeninfo?id_token=' + encodeURIComponent(token), { muteHttpExceptions: true });
  if (res.getResponseCode() !== 200) throw apiError_('Your sign-in has expired. Please sign in again.', 'auth');
  var info = JSON.parse(res.getContentText());
  var now = Math.floor(Date.now() / 1000);
  if (info.aud !== SETTINGS.CLIENT_ID) throw apiError_('Sign-in was not issued for this tool.', 'auth');
  if (String(info.email_verified) !== 'true') throw apiError_('Your Google email address is not verified.', 'forbidden');
  if (Number(info.exp) < now) throw apiError_('Your sign-in has expired. Please sign in again.', 'auth');

  var email = String(info.email || '').toLowerCase();
  var domain = email.split('@')[1] || '';
  var domains = SETTINGS.ALLOWED_DOMAINS.map(function (d) { return String(d).toLowerCase().replace(/^@/, ''); });
  var emails = SETTINGS.ALLOWED_EMAILS.map(function (x) { return String(x).toLowerCase(); });
  var allowed = (domain && domains.indexOf(domain) > -1) || emails.indexOf(email) > -1 || staffEmails_().indexOf(email) > -1;
  if (!allowed) {
    throw apiError_('The account ' + email + ' is not on the staff access list. Ask the person who manages the tool to add it, or sign in with a different Google account.', 'forbidden');
  }
  var user = { email: email, name: info.name || email };
  cache.put(key, JSON.stringify(user), Math.max(1, Math.min(300, Number(info.exp) - now)));
  return user;
}

/** Active addresses from the Staff access tab, cached for five minutes. */
function staffEmails_() {
  var cache = CacheService.getScriptCache();
  var hit = cache.get('staff_emails');
  if (hit) return JSON.parse(hit);
  var sh = SpreadsheetApp.getActive().getSheetByName(SHEETS.ACCESS);
  var list = [];
  if (sh && sh.getLastRow() > 1) {
    sh.getRange(2, 1, sh.getLastRow() - 1, 4).getValues().forEach(function (r) {
      var em = String(r[0] || '').trim().toLowerCase();
      if (em && String(r[3] || 'Yes').trim().toLowerCase() !== 'no') list.push(em);
    });
  }
  cache.put('staff_emails', JSON.stringify(list), 300);
  return list;
}

/** Runs when the Sheet is edited: changes to Staff access apply straight away. */
function onEdit(e) {
  try {
    if (e && e.range && e.range.getSheet().getName() === SHEETS.ACCESS) CacheService.getScriptCache().remove('staff_emails');
  } catch (err) {}
}

function apiError_(msg, code) { var e = new Error(msg); e.code = code; return e; }

/* ---------------- Setup ---------------- */

function setup() {
  var ss = SpreadsheetApp.getActive();
  makeSheet_(ss, SHEETS.AUDITS, HEADERS.Audits);
  makeSheet_(ss, SHEETS.RESPONSES, HEADERS.Responses);
  makeSheet_(ss, SHEETS.FOLLOWUPS, HEADERS.FollowUps);
  var lists = makeSheet_(ss, SHEETS.LISTS, HEADERS.Lists);
  var access = makeSheet_(ss, SHEETS.ACCESS, HEADERS.Access);
  if (access.getLastRow() < 2) {
    var owner = '';
    try { owner = Session.getEffectiveUser().getEmail(); } catch (e) {}
    if (owner) access.getRange(2, 1, 1, 5).setValues([[owner, 'Tool owner', 'Administrator', 'Yes', 'Added automatically by setup']]);
  }
  access.getRange('D2:D').setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(['Yes', 'No'], true).build());
  access.getRange('A1').setNote('Only people listed here with Active = Yes can sign in. Use the exact Google account email they sign in with.');
  access.setColumnWidth(1, 260); access.setColumnWidth(5, 260);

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
  ss.setActiveSheet(ss.getSheetByName(SHEETS.LISTS));
  SpreadsheetApp.getActive().toast('Setup complete. Add your teachers and monitors in the Lists tab.', 'Curriculum Monitoring', 8);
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

  sh.getRange('A1').setValue('Marian RC Secondary School: Curriculum Monitoring Dashboard')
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
  SpreadsheetApp.getActive().toast('Dashboard rebuilt', 'Curriculum Monitoring', 4);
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
  SpreadsheetApp.getActive().toast('PDF rebuilt for ' + id, 'Curriculum Monitoring', 5);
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

  h += '<div class="foot">Generated ' + Utilities.formatDate(new Date(), tz, 'd MMM yyyy, HH:mm') + ' from the Marian Curriculum Monitoring tool.</div>';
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

/** Crest for the PDF, read from the website and kept for six hours. */
function logoDataUri_() {
  var cache = CacheService.getScriptCache();
  var hit = cache.get('crest_png');
  if (hit) return hit;
  try {
    var res = UrlFetchApp.fetch(SETTINGS.SITE_URL + 'icons/crest.png', { muteHttpExceptions: true });
    if (res.getResponseCode() !== 200) return '';
    var uri = 'data:image/png;base64,' + Utilities.base64Encode(res.getContent());
    if (uri.length < 95000) cache.put('crest_png', uri, 21600);
    return uri;
  } catch (e) { return ''; }
}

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
