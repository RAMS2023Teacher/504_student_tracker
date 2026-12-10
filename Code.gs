/**
 * Student Tracker — a Google Sheets + Apps Script web app.
 *
 * Special ed teachers / case managers / paras ask gen ed teachers what they are seeing:
 * strengths, weaknesses, and which accommodations they are using.
 * Teachers get an email, answer a short form, and the results are charted over time.
 * All data lives in this spreadsheet. Only people listed on the Staff tab can open the app.
 *
 * Install: see README.md (paste Code.gs + App.html, run "Set up", deploy as web app).
 */

// ---------------------------------------------------------------------------
// Sheet layout
// ---------------------------------------------------------------------------

const SHEETS = {
  Settings: ['Key', 'Value'],
  Staff: ['Email', 'Name', 'Role', 'Subject', 'Active'],
  Students: ['Student ID', 'Name', 'Grade', 'Accommodations', 'Teachers', 'Team',
    'Check-in Every (days)', 'Last Check-in', 'Next Meeting', 'Meeting Requested For', 'Active', 'Notes'],
  Requests: ['Request ID', 'Created', 'Created By', 'Student ID', 'Teacher Email', 'Status',
    'Due', 'Note', 'Type', 'Reminders Sent', 'Last Reminder', 'Responded At'],
  Responses: ['Response ID', 'Request ID', 'Timestamp', 'Student ID', 'Teacher Email', 'Subject',
    'Average', 'Ratings', 'Accommodations', 'Strengths', 'Weaknesses', 'Other Supports', 'Current Grade',
    'Follow Up', 'Follow Up Done'],
  // Pick-lists: Type is Accommodation, Strength or Weakness. Category is only used for accommodations.
  'Quick Lists': ['Type', 'Category', 'Text'],
};

// Starting pick-lists. Accommodations are drawn from the Holliston DCAP (2026) secondary-level lists;
// the Assessment group and the strength / weakness phrases are common starting points. Edit them in Staff & settings.
const DEFAULT_ACCOMMODATIONS = {
  'Environment & seating': ['Preferential seating', 'Flexible seating options', 'Quiet or low-distraction workspace for independent work',
    'Noise-reducing headphones during independent work', 'Movement or stretch breaks', 'Advance notice of schedule changes',
    'Flexible lighting when feasible', 'Access to a calm-down or regulation space'],
  'Instruction': ['Directions given verbally and visually', 'Directions clarified or simplified', 'Preview and review of key vocabulary and concepts',
    'Modeling and demonstration of processes', 'Exemplars (examples and non-examples)', 'Sentence starters',
    'Assignments chunked into manageable parts', 'Long-term assignments broken into smaller steps', 'Extra processing time / adjusted pacing',
    'Frequent checks for understanding', 'Cues and prompts to stay on task', 'Graphic organizers', 'Guided notes or copy of class notes',
    'Checklists, study guides, and rubrics', 'Mnemonic aids', 'Small-group instruction or re-teaching', 'Reduced task length (same objectives)',
    'Extra set of textbooks or resources'],
  'Assistive technology': ['Word processing for written work', 'Calculator', 'Audiobooks / text read aloud', 'Speech-to-text',
    'Spell check and grammar check', 'Word prediction software', 'Translation tools or multilingual glossary'],
  'Assessment': ['Extended time on assessments', 'Extended time on projects and writing assignments', 'Tests in a small group or separate setting',
    'Test directions read aloud or clarified', 'Tests broken into shorter sections'],
  'Organization & executive skills': ['Step-by-step written or visual instructions', 'Assignment checklists', 'Daily review of assignments / agenda check',
    'Color-coded materials or folders', 'Google Classroom used to organize assignments', 'Homework calendar (RAMS)',
    'Help organizing materials and workspace', 'Task-initiation support (highlight the starting point)', 'Timers or visual cues to manage time',
    'Scheduled check-ins during work periods', 'Self-monitoring and goal-setting support'],
  'Social-emotional & behavior': ['Scheduled regulation breaks', 'Counselor check-ins', 'Mentor or trusted-adult check-ins',
    'Individual behavior support plan', 'Frequent, private feedback on goals', 'Positive reinforcement system', 'Peer connection or lunch group'],
};
const DEFAULT_STRENGTHS = ['Participates in class discussions', 'Asks for help when needed', 'Works well with peers', 'Completes classwork on time',
  'Turns in homework consistently', 'Follows directions', 'Stays focused during independent work', 'Shows effort and perseverance',
  'Organized with materials', 'Advocates for self', 'Positive attitude', 'Strong verbal skills', 'Strong written work', 'Kind and respectful',
  'Creative thinker', 'Uses accommodations independently'];
const DEFAULT_WEAKNESSES = ['Trouble getting started on tasks', 'Missing or late assignments', 'Difficulty staying focused', 'Needs frequent reminders',
  'Rushes through work', 'Difficulty with multi-step directions', 'Disorganized with materials', 'Reluctant to ask for help',
  'Reluctant to participate', 'Difficulty working with peers', 'Easily frustrated', 'Struggles with written work', 'Struggles with reading tasks',
  'Struggles on tests and quizzes', 'Frequently absent or late', 'Off-task on Chromebook', 'Does not use accommodations offered'];

const DEFAULT_SETTINGS = {
  'School Name': 'Our School',
  'Rating Areas': 'Academic progress, Work completion, Engagement, Self-regulation',
  'Response Due (days)': 5,
  'Reminder After (days)': 3,
  'Request Info Before Meeting (days)': 10,
  'Max Reminders': 2,
  'Student Name In Emails': 'first-initial', // first-initial | full | initials
  'Notify Requester On Response': 'Yes',
  'Pause Automation': 'No',
  'Admins See All Students': 'No', // No = an admin manages staff and settings but sees only students whose team they are on
  'Only Admins Add People': 'Yes', // Yes = only people an admin has already added can be put on a student
  'Backups To Keep': 30,
  'Allowed Email Domain': '',
  'Block Emails Containing': '', // e.g. "student, 20" - any address containing one of these can never be given access
  'Web App URL': '',
};

const ROLES = ['Admin', 'Special Ed Teacher', 'Teacher'];
const MAX_TEXT = 4000;

// ---------------------------------------------------------------------------
// Spreadsheet menu + setup
// ---------------------------------------------------------------------------

function onOpen() {
  SpreadsheetApp.getUi().createMenu('Student Tracker')
    .addItem('1. Set up (safe to run again)', 'setup')
    .addItem('2. Show web app link', 'showAppUrl')
    .addSeparator()
    .addItem('Send me a test email', 'sendTestEmail')
    .addItem('Run reminders + scheduled check-ins now', 'dailyJob')
    .addItem('Back up now', 'backupFromMenu')
    .addSeparator()
    .addItem('Load sample data', 'loadSampleData')
    .addItem('Remove sample data', 'removeSampleData')
    .addToUi();
}

function setup() {
  setupCore_();
  installTrigger_();
  try { backup_(true); } catch (err) { /* reported on the Staff & settings page */ }
  SpreadsheetApp.getUi().alert('Student Tracker is set up.\n\n' +
    'You are listed as Admin on the Staff tab.\n' +
    'Next: Deploy > New deployment > Web app (Execute as: Me, Access: Anyone within your school domain), ' +
    'then open the link once.\n\nKeep this spreadsheet private - share the web app link, not the sheet.');
}

/** Creates any missing tabs/columns/settings and makes the installer an Admin. */
function setupCore_() {
  const ss = ss_();
  Object.keys(SHEETS).forEach(function (name) {
    let sh = ss.getSheetByName(name);
    if (!sh) sh = ss.insertSheet(name);
    const want = SHEETS[name];
    const lastCol = sh.getLastColumn();
    const have = lastCol ? sh.getRange(1, 1, 1, lastCol).getValues()[0].map(String) : [];
    const missing = want.filter(function (h) { return have.indexOf(h) < 0; });
    if (missing.length) {
      sh.getRange(1, have.length + 1, 1, missing.length).setValues([missing]);
    }
    sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, have.length + missing.length).setFontWeight('bold');
  });
  resetMemo_();

  const me = norm_(Session.getEffectiveUser().getEmail());
  const existing = {};
  readTable_('Settings').forEach(function (r) { existing[r.Key] = true; });
  Object.keys(DEFAULT_SETTINGS).forEach(function (k) {
    if (existing[k]) return;
    let v = DEFAULT_SETTINGS[k];
    if (k === 'Allowed Email Domain') v = me.split('@')[1] || '';
    appendRow_('Settings', { Key: k, Value: v });
  });

  if (!readTable_('Quick Lists').length) {
    const rows = [];
    Object.keys(DEFAULT_ACCOMMODATIONS).forEach(function (c) { DEFAULT_ACCOMMODATIONS[c].forEach(function (t) { rows.push(['Accommodation', c, t]); }); });
    DEFAULT_STRENGTHS.forEach(function (t) { rows.push(['Strength', '', t]); });
    DEFAULT_WEAKNESSES.forEach(function (t) { rows.push(['Weakness', '', t]); });
    writeLists_(rows);
  }

  const staff = readTable_('Staff');
  if (me && !staff.some(function (s) { return norm_(s.Email) === me; })) {
    appendRow_('Staff', { Email: me, Name: nameFromEmail_(me), Role: 'Admin', Subject: '', Active: 'Yes' });
  }
}

function installTrigger_() {
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === 'dailyJob') ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('dailyJob').timeBased().everyDays(1).atHour(7).create();
}

function showAppUrl() {
  const url = appUrl_();
  SpreadsheetApp.getUi().alert(url
    ? 'Web app link (share this with staff):\n\n' + url
    : 'No web app yet. In the Apps Script editor choose Deploy > New deployment > Web app, then open the link once.');
}

function sendTestEmail() {
  const me = Session.getEffectiveUser().getEmail();
  sendMail_(me, 'Student Tracker test email',
    emailShell_('Test email', '<p>Email is working. Teachers will get messages that look like this.</p>', appUrl_(), 'Open Student Tracker'));
  SpreadsheetApp.getUi().alert('Sent a test email to ' + me);
}

// ---------------------------------------------------------------------------
// Web app entry
// ---------------------------------------------------------------------------

function doGet(e) {
  try {
    const url = ScriptApp.getService().getUrl();
    if (url && /\/exec$/.test(url) && setting_('Web App URL') !== url) saveSettingValue_('Web App URL', url);
  } catch (err) { /* not fatal */ }
  // Speed: put the person's data straight into the page so it appears without a second request.
  let html = HtmlService.createHtmlOutputFromFile('App').getContent();
  try {
    const boot = JSON.stringify({ data: api_data(), params: (e && e.parameter) || {} })
      .replace(/</g, '\\u003c').replace(/\u2028|\u2029/g, ' ');
    html = html.replace('/*BOOT*/null', function () { return boot; });
  } catch (err) { /* the page will ask for its data instead */ }
  return HtmlService.createHtmlOutput(html)
    .setTitle('Student Tracker')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

// ---------------------------------------------------------------------------
// API (called from App.html with google.script.run). Every call re-checks who is signed in.
// ---------------------------------------------------------------------------

/** Everything the signed-in person is allowed to see. */
function api_data() {
  const email = norm_(Session.getActiveUser().getEmail());
  if (!email) return { error: 'NOT_SIGNED_IN' };
  const staffRows = readTable_('Staff');
  const row = staffRows.find(function (s) { return norm_(s.Email) === email && isYes_(s.Active); });
  if (!row || blocked_(email)) return { error: 'NO_ACCESS', email: email };
  const me = { email: email, name: String(row.Name || nameFromEmail_(email)), role: role_(row.Role), subject: String(row.Subject || '') };
  const isAdmin = me.role === 'Admin';

  const access = {}; // studentId -> 'team' | 'teacher'
  const students = [];
  readTable_('Students').map(toStudent_).forEach(function (s) {
    const level = accessLevel_(me, s);
    if (!level) return;
    if (level === 'teacher' && !s.active) return;
    access[s.id] = level;
    delete s._row;
    delete s.lastCheckInDate; // Date objects cannot be returned to the browser
    if (level === 'team') {
      s.access = 'team';
      s.alsoTeacher = s.teachers.indexOf(email) >= 0;
      students.push(s);
    } else {
      students.push({ id: s.id, name: s.name, grade: s.grade, accommodations: s.accommodations, active: true, access: 'teacher', alsoTeacher: true });
    }
  });

  const seeRow = function (studentId, teacher) {
    const level = access[studentId];
    return level === 'team' || (level === 'teacher' && norm_(teacher) === email);
  };
  const requests = readTable_('Requests').map(toRequest_).filter(function (r) { return seeRow(r.studentId, r.teacher); });
  const responses = readTable_('Responses').map(toResponse_).filter(function (r) { return seeRow(r.studentId, r.teacher); });

  const staff = {};
  staffRows.forEach(function (s) {
    staff[norm_(s.Email)] = { name: String(s.Name || nameFromEmail_(s.Email)), subject: String(s.Subject || '') };
  });

  const out = {
    me: me,
    school: String(setting_('School Name')),
    areas: areas_(),
    canAddStudents: isAdmin || me.role === 'Special Ed Teacher',
    canInvite: isAdmin || !isYes_(setting_('Only Admins Add People')),
    students: students,
    requests: requests,
    responses: responses,
    lists: lists_ready_(),
    staff: staff,
  };
  if (out.canAddStudents) {
    // The staff list a special ed teacher picks a student's teachers and team from.
    out.directory = staffRows.filter(function (s) { return isYes_(s.Active); }).map(function (s) {
      return { email: norm_(s.Email), name: String(s.Name || nameFromEmail_(s.Email)), subject: String(s.Subject || ''), role: role_(s.Role) };
    });
  }
  if (isAdmin) {
    out.staffList = staffRows.map(function (s) {
      return { email: norm_(s.Email), name: String(s.Name || ''), role: role_(s.Role), subject: String(s.Subject || ''), active: isYes_(s.Active) };
    });
    out.settings = allSettings_();
    out.sheetUrl = ss_().getUrl();
    out.backup = backupStatus_();
  }
  return out;
}

/** A teacher submits a check-in (answering a request, or unprompted with studentId). */
function api_submitResponse(p) {
  const me = me_();
  p = p || {};
  return withLock_(function () {
    let student, request = null;
    const students = readTable_('Students').map(toStudent_);
    if (p.requestId) {
      request = readTable_('Requests').find(function (r) { return String(r['Request ID']) === String(p.requestId); });
      if (!request) throw new Error('That check-in request could not be found.');
      if (norm_(request['Teacher Email']) !== me.email) throw new Error('That check-in was sent to a different teacher.');
      if (request.Status !== 'Pending') throw new Error('That check-in has already been ' + String(request.Status).toLowerCase() + '.');
      student = students.find(function (s) { return s.id === String(request['Student ID']); });
    } else {
      student = students.find(function (s) { return s.id === String(p.studentId); });
      if (student && student.teachers.indexOf(me.email) < 0) student = null;
    }
    if (!student) throw new Error('You are not listed as a teacher for that student.');

    const ratings = {};
    let sum = 0, n = 0;
    areas_().forEach(function (a) {
      const v = Number((p.ratings || {})[a]);
      if (v >= 1 && v <= 5 && Math.floor(v) === v) { ratings[a] = v; sum += v; n++; }
    });
    if (!n) throw new Error('Please rate at least one area.');
    const acc = {};
    student.accommodations.forEach(function (a) {
      const v = (p.accommodations || {})[a];
      if (v && (v.used || v.helping)) acc[a] = { used: text_(v.used, 40), helping: text_(v.helping, 40) };
    });
    const average = Math.round((sum / n) * 100) / 100;
    const now = new Date();
    const followUp = !!p.followUp;
    appendRow_('Responses', {
      'Response ID': Utilities.getUuid(), 'Request ID': request ? request['Request ID'] : '', Timestamp: now,
      'Student ID': student.id, 'Teacher Email': me.email, Subject: me.subject, Average: average,
      Ratings: JSON.stringify(ratings), Accommodations: JSON.stringify(acc),
      Strengths: text_(p.strengths), Weaknesses: text_(p.weaknesses), 'Other Supports': text_(p.otherSupports), 'Current Grade': text_(p.grade, 40),
      'Follow Up': followUp ? 'Yes' : 'No', 'Follow Up Done': '',
    });
    if (request) updateRow_('Requests', request._row, { Status: 'Responded', 'Responded At': now });

    try { notifyOnResponse_(student, me, request, average, followUp); } catch (err) { /* response is saved regardless */ }
    return { ok: true };
  });
}

/** Team member asks teachers for check-ins. p = {studentIds:[], teachers:[] (optional), note} */
function api_sendRequests(p) {
  const me = me_();
  p = p || {};
  return withLock_(function () {
    const students = readTable_('Students').map(toStudent_).filter(function (s) {
      return (p.studentIds || []).indexOf(s.id) >= 0 && s.active && accessLevel_(me, s) === 'team';
    });
    if (!students.length) throw new Error('Choose at least one student you manage.');
    const only = (p.teachers && p.teachers.length) ? p.teachers.map(norm_) : null;
    return sendRequests_(students, { by: me.email, byName: me.name, note: text_(p.note, 1000), type: 'Manual', only: only });
  });
}

function api_requestAction(p) {
  const me = me_();
  return withLock_(function () {
    const req = readTable_('Requests').find(function (r) { return String(r['Request ID']) === String(p.requestId); });
    if (!req) throw new Error('Request not found.');
    const student = teamStudent_(me, req['Student ID']);
    if (req.Status !== 'Pending') throw new Error('That request is no longer pending.');
    if (p.action === 'cancel') {
      updateRow_('Requests', req._row, { Status: 'Cancelled' });
    } else if (p.action === 'remind') {
      sendTeacherEmail_(norm_(req['Teacher Email']), [{ student: student, requestId: req['Request ID'], due: req.Due }],
        { reminder: true, byName: me.name, by: me.email, note: String(req.Note || '') });
      updateRow_('Requests', req._row, { 'Reminders Sent': (Number(req['Reminders Sent']) || 0) + 1, 'Last Reminder': new Date() });
    } else throw new Error('Unknown action.');
    return { ok: true };
  });
}

function api_resolveFollowUp(responseId) {
  const me = me_();
  return withLock_(function () {
    const r = readTable_('Responses').find(function (x) { return String(x['Response ID']) === String(responseId); });
    if (!r) throw new Error('Response not found.');
    teamStudent_(me, r['Student ID']);
    updateRow_('Responses', r._row, { 'Follow Up Done': isYes_(r['Follow Up Done']) ? '' : 'Yes' });
    return { ok: true };
  });
}

/** Add or edit a student. Anyone typed into Teachers/Team is added to Staff automatically. */
function api_saveStudent(p) {
  const me = me_();
  p = p || {};
  if (me.role !== 'Admin' && me.role !== 'Special Ed Teacher') throw new Error('Only special ed teachers and admins can edit students.');
  return withLock_(function () {
    const rows = readTable_('Students');
    const existing = p.id ? rows.find(function (r) { return String(r['Student ID']) === String(p.id); }) : null;
    if (p.id && !existing) throw new Error('Student not found.');
    if (existing && accessLevel_(me, toStudent_(existing)) !== 'team') throw new Error('You are not on this student\'s team.');
    const name = text_(p.name, 120).trim();
    if (!name) throw new Error('Student name is required.');
    const teachers = checkEmails_(p.teachers);
    const team = checkEmails_(p.team);
    if (!seesAll_(me) && team.indexOf(me.email) < 0) team.push(me.email); // whoever creates a student stays on its team
    if (me.role !== 'Admin' && isYes_(setting_('Only Admins Add People'))) {
      const known = {};
      readTable_('Staff').forEach(function (r) { if (isYes_(r.Active)) known[norm_(r.Email)] = true; });
      const unknown = teachers.concat(team).filter(function (e) { return !known[e]; });
      if (unknown.length) throw new Error('Not on the staff list yet: ' + unknown.join(', ') + '. Ask an admin to add them first.');
    }
    const days = Math.max(0, Math.min(365, Math.floor(Number(p.checkInDays) || 0)));
    const obj = {
      Name: name, Grade: text_(p.grade, 20),
      Accommodations: lines_(p.accommodations).join('\n'),
      Teachers: teachers.join(', '), Team: team.join(', '),
      'Check-in Every (days)': days || '', 'Next Meeting': /^\d{4}-\d{2}-\d{2}$/.test(String(p.meeting || '')) ? p.meeting : '', Active: p.active === false ? 'No' : 'Yes', Notes: text_(p.notes),
    };
    let id = p.id;
    if (existing) updateRow_('Students', existing._row, obj);
    else {
      id = 'S-' + Utilities.getUuid().slice(0, 8);
      obj['Student ID'] = id;
      appendRow_('Students', obj);
    }
    const added = ensureStaff_(teachers, 'Teacher').concat(ensureStaff_(team, 'Special Ed Teacher'));
    return { ok: true, id: id, added: added };
  });
}

function api_saveStaff(p) {
  const me = me_();
  if (me.role !== 'Admin') throw new Error('Admins only.');
  return withLock_(function () {
    const email = checkEmails_([p.email])[0];
    if (!email) throw new Error('Enter an email address.');
    const role = role_(p.role);
    const active = p.active !== false;
    if (email === me.email && (role !== 'Admin' || !active)) throw new Error('You cannot remove your own admin access.');
    const obj = { Email: email, Name: text_(p.name, 120) || nameFromEmail_(email), Role: role, Subject: text_(p.subject, 80), Active: active ? 'Yes' : 'No' };
    const row = readTable_('Staff').find(function (s) { return norm_(s.Email) === email; });
    if (row) updateRow_('Staff', row._row, obj); else appendRow_('Staff', obj);
    return { ok: true };
  });
}

/** Admin pastes a list of people. One per line: email, optional name, optional subject (comma or tab separated). */
function api_addStaffBulk(p) {
  const me = me_();
  if (me.role !== 'Admin') throw new Error('Admins only.');
  p = p || {};
  return withLock_(function () {
    const role = role_(p.role);
    const have = staffMap_();
    const rows = [];
    let skipped = 0;
    String(p.text || '').split(/\r?\n/).forEach(function (line) {
      const parts = line.split(/[,\t]/).map(function (x) { return x.trim(); });
      if (!parts[0]) return;
      const email = checkEmails_([parts[0]])[0];
      if (have[email]) { skipped++; return; }
      have[email] = true;
      rows.push({ Email: email, Name: text_(parts[1], 120) || nameFromEmail_(email), Role: role, Subject: text_(parts[2], 80), Active: 'Yes' });
    });
    appendRows_('Staff', rows);
    return { ok: true, added: rows.length, skipped: skipped };
  });
}

/** Admin replaces the pick-lists. p = {accommodations: 'Category | text' per line, strengths: one per line, weaknesses: one per line} */
function api_saveLists(p) {
  const me = me_();
  if (me.role !== 'Admin') throw new Error('Admins only.');
  p = p || {};
  return withLock_(function () {
    const rows = [];
    lines_(String(p.accommodations || '').split(/\r?\n/)).forEach(function (line) {
      const i = line.indexOf('|');
      const cat = i >= 0 ? line.slice(0, i).trim() : 'Other';
      const text = (i >= 0 ? line.slice(i + 1) : line).trim();
      if (text) rows.push(['Accommodation', cat || 'Other', text]);
    });
    lines_(String(p.strengths || '').split(/\r?\n/)).forEach(function (t) { rows.push(['Strength', '', t]); });
    lines_(String(p.weaknesses || '').split(/\r?\n/)).forEach(function (t) { rows.push(['Weakness', '', t]); });
    writeLists_(rows);
    return { ok: true };
  });
}

function writeLists_(rows) {
  const sh = sheet_('Quick Lists');
  const last = sh.getLastRow();
  if (last > 1) sh.deleteRows(2, last - 1);
  if (rows.length) sh.getRange(2, 1, rows.length, 3).setValues(rows.map(function (r) { return r.map(safeCell_); }));
  forget_('Quick Lists');
}

function lists_ready_() {
  const out = { accommodations: [], strengths: [], weaknesses: [] };
  readTable_('Quick Lists').forEach(function (r) {
    const text = String(r.Text || '').trim();
    const type = norm_(r.Type);
    if (!text) return;
    if (type === 'accommodation') out.accommodations.push({ category: String(r.Category || 'Other'), text: text });
    else if (type === 'strength') out.strengths.push(text);
    else if (type === 'weakness') out.weaknesses.push(text);
  });
  return out;
}

function api_saveSettings(p) {
  const me = me_();
  if (me.role !== 'Admin') throw new Error('Admins only.');
  return withLock_(function () {
    Object.keys(DEFAULT_SETTINGS).forEach(function (k) {
      if (p && Object.prototype.hasOwnProperty.call(p, k)) saveSettingValue_(k, text_(p[k], 500));
    });
    return { ok: true };
  });
}

// ---------------------------------------------------------------------------
// Sending requests, reminders, notifications
// ---------------------------------------------------------------------------

function sendRequests_(students, opt) {
  const url = appUrl_();
  if (!url) throw new Error('The web app link is not known yet. Open the web app once (or set "Web App URL" in Settings).');
  const pending = {};
  readTable_('Requests').forEach(function (r) {
    if (r.Status === 'Pending') pending[r['Student ID'] + '|' + norm_(r['Teacher Email'])] = true;
  });
  const now = new Date();
  const due = opt.due || addDays_(now, Number(setting_('Response Due (days)')) || 5);
  const byTeacher = {};
  let created = 0, skipped = 0;
  startBatch_();
  students.forEach(function (s) {
    s.teachers.forEach(function (t) {
      if (opt.only && opt.only.indexOf(t) < 0) return;
      if (pending[s.id + '|' + t]) { skipped++; return; }
      const id = Utilities.getUuid();
      appendRow_('Requests', {
        'Request ID': id, Created: now, 'Created By': opt.by, 'Student ID': s.id, 'Teacher Email': t,
        Status: 'Pending', Due: due, Note: opt.note || '', Type: opt.type, 'Reminders Sent': 0,
      });
      (byTeacher[t] = byTeacher[t] || []).push({ student: s, requestId: id, due: due });
      created++;
    });
    updateRow_('Students', s._row, { 'Last Check-in': now });
  });
  flushBatch_();
  Object.keys(byTeacher).forEach(function (t) { sendTeacherEmail_(t, byTeacher[t], opt); });
  return { ok: true, created: created, skipped: skipped, emails: Object.keys(byTeacher).length };
}

/** One email per teacher listing every student they are being asked about. */
function sendTeacherEmail_(teacher, items, opt) {
  const url = appUrl_();
  const staff = staffMap_();
  const hello = staff[teacher] ? staff[teacher].name.split(' ')[0] : '';
  const who = opt.byName || 'Student Tracker';
  const list = items.map(function (it) {
    return '<li style="margin:6px 0"><a href="' + url + '?r=' + encodeURIComponent(it.requestId) + '">' +
      esc_(emailName_(it.student.name)) + '</a>' + (it.student.grade ? ' &middot; grade ' + esc_(it.student.grade) : '') + '</li>';
  }).join('');
  const due = items[0].due ? fmtDate_(items[0].due) : '';
  let body = '<p>Hi' + (hello ? ' ' + esc_(hello) : '') + ',</p>';
  body += opt.reminder
    ? '<p>A friendly reminder: a quick student check-in is still waiting for you.</p>'
    : '<p>' + esc_(who) + ' is asking what you are seeing in class: strengths, weaknesses, and which accommodations you are using. It takes about two minutes per student.</p>';
  body += '<ul style="padding-left:20px">' + list + '</ul>';
  if (opt.note) body += '<p style="border-left:3px solid #cbd5e1;padding:4px 10px;color:#334155"><b>Note:</b> ' + esc_(opt.note) + '</p>';
  if (due) body += '<p>Please respond by <b>' + esc_(due) + '</b>.</p>';
  body += '<p style="color:#64748b;font-size:13px">You will be asked to sign in with your school Google account. ' +
    (opt.by ? 'You can also reply to this email to reach ' + esc_(who) + ' directly.' : '') + '</p>';
  const n = items.length;
  const subject = (opt.reminder ? 'Reminder: ' : '') + 'Student check-in requested for ' + (n === 1 ? emailName_(items[0].student.name) : n + ' students');
  sendMail_(teacher, subject, emailShell_('Student check-in', body, url, 'Open my check-ins'), opt.by);
}

function notifyOnResponse_(student, teacher, request, average, followUp) {
  const url = appUrl_();
  const flagged = followUp || average < 2.5;
  let to = [];
  if (flagged) to = student.team.slice();
  const by = request ? norm_(request['Created By']) : '';
  if (by && by.indexOf('@') > 0 && isYes_(setting_('Notify Requester On Response')) && to.indexOf(by) < 0) to.push(by);
  to = to.filter(function (e) { return e !== teacher.email; });
  if (!to.length) return;
  let body = '<p><b>' + esc_(teacher.name) + '</b> submitted a check-in for <b>' + esc_(emailName_(student.name)) + '</b>.</p>' +
    '<p>Average rating: <b>' + average.toFixed(1) + ' / 5</b></p>';
  if (followUp) body += '<p><b>The teacher asked for a follow-up conversation.</b></p>';
  else if (flagged) body += '<p><b>This check-in shows some concern.</b></p>';
  body += '<p style="color:#64748b;font-size:13px">Comments are not included in email. Open the app to read them.</p>';
  const subject = (flagged ? 'Follow-up needed: ' : 'Check-in received: ') + emailName_(student.name);
  sendMail_(to.join(','), subject, emailShell_('Check-in received', body, url + '?s=' + encodeURIComponent(student.id), 'View student'));
}

/** Runs every morning: reminders, requests ahead of upcoming meetings, then recurring check-ins. */
function dailyJob() {
  // Back up first, every day, even on weekends or while emails are paused.
  try { backup_(false); } catch (err) { PropertiesService.getScriptProperties().setProperty('backupError', String(err && err.message || err)); }
  if (isYes_(setting_('Pause Automation'))) return;
  const now = new Date();
  const day = Number(Utilities.formatDate(now, tz_(), 'u')); // 1 = Monday ... 7 = Sunday
  if (day >= 6) return;
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const students = readTable_('Students').map(toStudent_);
    const byId = {};
    students.forEach(function (s) { byId[s.id] = s; });

    // 1) Reminders
    const after = Number(setting_('Reminder After (days)')) || 0;
    const max = Number(setting_('Max Reminders')) || 0;
    if (after > 0 && max > 0) {
      const byTeacher = {};
      readTable_('Requests').forEach(function (r) {
        if (r.Status !== 'Pending') return;
        const s = byId[String(r['Student ID'])];
        if (!s || !s.active) return;
        const sent = Number(r['Reminders Sent']) || 0;
        const last = r['Last Reminder'] || r.Created;
        if (r.Created && daysBetween_(r.Created, now) > 30) { updateRow_('Requests', r._row, { Status: 'No response' }); return; }
        if (sent >= max || !last || daysBetween_(last, now) < after) return;
        const t = norm_(r['Teacher Email']);
        (byTeacher[t] = byTeacher[t] || []).push({ student: s, requestId: r['Request ID'], due: r.Due });
        updateRow_('Requests', r._row, { 'Reminders Sent': sent + 1, 'Last Reminder': now });
      });
      Object.keys(byTeacher).forEach(function (t) { sendTeacherEmail_(t, byTeacher[t], { reminder: true }); });
    }

    // 2) Upcoming meetings: ask teachers for information ahead of time (once per meeting date)
    const lead = Number(setting_('Request Info Before Meeting (days)')) || 0;
    const today = Utilities.formatDate(now, tz_(), 'yyyy-MM-dd');
    if (lead > 0 && appUrl_()) {
      const staff = staffMap_();
      students.forEach(function (s) {
        if (!s.active || !s.meeting || s.meetingRequested === s.meeting || !s.teachers.length) return;
        const daysAway = Math.round((Date.parse(s.meeting) - Date.parse(today)) / 86400000);
        if (daysAway < 0 || daysAway > lead) return;
        const owner = s.team[0] || '';
        const meetingDay = new Date(Date.parse(s.meeting) + 12 * 3600000);
        sendRequests_([s], {
          by: owner || 'Scheduled', byName: owner && staff[owner] ? staff[owner].name : '', type: 'Meeting', only: null,
          note: 'A team meeting for this student is coming up on ' + fmtDate_(meetingDay) + '. Your input will be shared at the meeting.',
          due: daysAway > 2 ? addDays_(meetingDay, -1) : null,
        });
        updateRow_('Students', s._row, { 'Meeting Requested For': s.meeting });
        s.lastCheckInDate = now; // so a recurring check-in is not also sent today
      });
    }

    // 3) Scheduled check-ins
    const dueStudents = students.filter(function (s) {
      return s.active && s.checkInDays > 0 && s.teachers.length &&
        (!s.lastCheckInDate || daysBetween_(s.lastCheckInDate, now) >= s.checkInDays);
    });
    if (dueStudents.length && appUrl_()) {
      sendRequests_(dueStudents, { by: 'Scheduled', byName: '', note: '', type: 'Scheduled', only: null });
    }
  } finally {
    lock.releaseLock();
  }
}

function sendMail_(to, subject, html, replyTo) {
  const list = String(to).split(',').map(norm_).filter(function (e) { return e && e.indexOf('sample.') !== 0; });
  if (!list.length) return;
  const msg = {
    to: list.join(','), subject: subject, htmlBody: html, name: 'Student Tracker',
    body: 'Open Student Tracker to continue: ' + appUrl_(),
  };
  if (replyTo && replyTo.indexOf('@') > 0) msg.replyTo = replyTo;
  MailApp.sendEmail(msg);
}

function emailShell_(title, bodyHtml, url, buttonLabel) {
  return '<div style="font-family:Arial,Helvetica,sans-serif;font-size:15px;color:#1e293b;max-width:560px">' +
    '<div style="border-bottom:3px solid #1d4e89;padding:8px 0;margin-bottom:12px;font-size:18px;font-weight:bold;color:#1d4e89">' +
    esc_(String(setting_('School Name'))) + ' &middot; ' + esc_(title) + '</div>' + bodyHtml +
    (url ? '<p style="margin:20px 0"><a href="' + url + '" style="background:#1d4e89;color:#ffffff;padding:10px 18px;border-radius:6px;text-decoration:none;font-weight:bold">' +
      esc_(buttonLabel) + '</a></p>' : '') +
    '<p style="color:#94a3b8;font-size:12px">Student information is confidential. Please do not forward this message.</p></div>';
}

// ---------------------------------------------------------------------------
// Backups: a dated copy of the whole spreadsheet in a private Drive folder
// ---------------------------------------------------------------------------

/** Copies the spreadsheet into the backup folder. Skipped if nothing changed since the last backup (unless forced). */
function backup_(force) {
  const props = PropertiesService.getScriptProperties();
  const file = DriveApp.getFileById(ss_().getId());
  const last = Number(props.getProperty('lastBackup')) || 0;
  if (!force && last && file.getLastUpdated().getTime() <= last) return null;
  let folder = null;
  const folderId = props.getProperty('backupFolderId');
  if (folderId) { try { folder = DriveApp.getFolderById(folderId); if (folder.isTrashed()) folder = null; } catch (err) { folder = null; } }
  if (!folder) {
    folder = DriveApp.createFolder('Student Tracker backups (private)');
    props.setProperty('backupFolderId', folder.getId());
  }
  const started = Date.now();
  const name = 'Student Tracker backup ' + Utilities.formatDate(new Date(), tz_(), 'yyyy-MM-dd HH:mm');
  file.makeCopy(name, folder);
  props.setProperty('lastBackup', String(started));
  props.deleteProperty('backupError');
  // Keep only the newest copies.
  const keep = Math.max(3, Number(setting_('Backups To Keep')) || 30);
  const copies = [];
  const it = folder.getFiles();
  while (it.hasNext()) { const f = it.next(); copies.push({ f: f, t: f.getDateCreated().getTime() }); }
  copies.sort(function (a, b) { return b.t - a.t; });
  copies.slice(keep).forEach(function (c) { c.f.setTrashed(true); });
  return name;
}

function backupStatus_() {
  const props = PropertiesService.getScriptProperties();
  const last = Number(props.getProperty('lastBackup')) || 0;
  const folderId = props.getProperty('backupFolderId');
  return {
    last: last ? new Date(last).toISOString() : '',
    error: props.getProperty('backupError') || '',
    folderUrl: folderId ? 'https://drive.google.com/drive/folders/' + folderId : '',
  };
}

function backupFromMenu() {
  const name = backup_(true);
  SpreadsheetApp.getUi().alert('Saved "' + name + '" in the Drive folder "Student Tracker backups (private)".');
}

function api_backupNow() {
  const me = me_();
  if (me.role !== 'Admin') throw new Error('Admins only.');
  try { backup_(true); } catch (err) {
    throw new Error('Backup failed: ' + (err && err.message || err) + ' — in the spreadsheet choose Student Tracker > Set up to approve Drive access, then try again.');
  }
  return { ok: true, data: api_data() };
}

// ---------------------------------------------------------------------------
// Access helpers
// ---------------------------------------------------------------------------

function me_() {
  const email = norm_(Session.getActiveUser().getEmail());
  const row = email && readTable_('Staff').find(function (s) { return norm_(s.Email) === email && isYes_(s.Active); });
  if (!row || blocked_(email)) throw new Error('You do not have access. Ask an admin to add ' + (email || 'your school email') + '.');
  return { email: email, name: String(row.Name || nameFromEmail_(email)), role: role_(row.Role), subject: String(row.Subject || '') };
}

/** 'team' = sees everything for the student; 'teacher' = sees only their own check-ins. */
function accessLevel_(me, student) {
  if (seesAll_(me) || student.team.indexOf(me.email) >= 0) return 'team';
  if (student.teachers.indexOf(me.email) >= 0) return 'teacher';
  return null;
}

/** Admins manage people and settings. They only see every student if "Admins See All Students" is switched on. */
function seesAll_(me) { return me.role === 'Admin' && isYes_(setting_('Admins See All Students')); }

function teamStudent_(me, studentId) {
  const row = readTable_('Students').find(function (r) { return String(r['Student ID']) === String(studentId); });
  const s = row && toStudent_(row);
  if (!s || accessLevel_(me, s) !== 'team') throw new Error('You are not on this student\'s team.');
  return s;
}

function checkEmails_(list) {
  const domain = norm_(setting_('Allowed Email Domain'));
  const out = [];
  emails_(Array.isArray(list) ? list.join(',') : list).forEach(function (e) {
    if (!/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(e)) throw new Error('"' + e + '" is not a valid email address.');
    if (domain && e.split('@')[1] !== domain) throw new Error(e + ' is not a @' + domain + ' address.');
    if (blocked_(e)) throw new Error(e + ' looks like a student address and cannot be given access.');
    if (out.indexOf(e) < 0) out.push(e);
  });
  return out;
}

/** True if the address matches the "Block Emails Containing" setting (used to keep student accounts out). */
function blocked_(email) {
  const parts = String(setting_('Block Emails Containing') || '').split(',').map(norm_).filter(String);
  return parts.some(function (p) { return email.indexOf(p) >= 0; });
}

function ensureStaff_(emails, role) {
  const have = staffMap_();
  const added = [];
  emails.forEach(function (e) {
    if (have[e]) return;
    added.push(e);
    appendRow_('Staff', { Email: e, Name: nameFromEmail_(e), Role: role, Subject: '', Active: 'Yes' });
    have[e] = true;
  });
  return added;
}

function staffMap_() {
  const m = {};
  readTable_('Staff').forEach(function (s) { m[norm_(s.Email)] = { name: String(s.Name || nameFromEmail_(s.Email)), subject: String(s.Subject || '') }; });
  return m;
}

// ---------------------------------------------------------------------------
// Row <-> object conversion
// ---------------------------------------------------------------------------

function toStudent_(r) {
  return {
    id: String(r['Student ID']), name: String(r.Name || ''), grade: String(r.Grade === 0 ? '0' : (r.Grade || '')),
    accommodations: lines_(r.Accommodations), teachers: emails_(r.Teachers), team: emails_(r.Team),
    checkInDays: Number(r['Check-in Every (days)']) || 0, lastCheckIn: iso_(r['Last Check-in']),
    lastCheckInDate: r['Last Check-in'] || null,
    meeting: dateStr_(r['Next Meeting']), meetingRequested: dateStr_(r['Meeting Requested For']),
    active: isYes_(r.Active), notes: String(r.Notes || ''), _row: r._row,
  };
}

function toRequest_(r) {
  return {
    id: String(r['Request ID']), created: iso_(r.Created), by: String(r['Created By'] || ''),
    studentId: String(r['Student ID']), teacher: norm_(r['Teacher Email']), status: String(r.Status || ''),
    due: iso_(r.Due), note: String(r.Note || ''), type: String(r.Type || ''),
    reminders: Number(r['Reminders Sent']) || 0, respondedAt: iso_(r['Responded At']),
  };
}

function toResponse_(r) {
  return {
    id: String(r['Response ID']), requestId: String(r['Request ID'] || ''), at: iso_(r.Timestamp),
    studentId: String(r['Student ID']), teacher: norm_(r['Teacher Email']), subject: String(r.Subject || ''),
    average: Number(r.Average) || 0, ratings: json_(r.Ratings), accommodations: json_(r.Accommodations),
    strengths: String(r.Strengths || ''), weaknesses: String(r.Weaknesses || ''), otherSupports: String(r['Other Supports'] || ''), grade: String(r['Current Grade'] || ''),
    followUp: isYes_(r['Follow Up']), followUpDone: isYes_(r['Follow Up Done']),
  };
}

// ---------------------------------------------------------------------------
// Sheet helpers
// ---------------------------------------------------------------------------

// Speed: every spreadsheet read is slow, so each tab is read at most once per request and remembered in MEMO_.
// Anything that writes to a tab forgets that tab, so later reads in the same request are fresh.
let MEMO_ = {};
let BATCH_ = null; // when set, appendRow_ queues rows so they can be written in one go
function resetMemo_() { MEMO_ = {}; }

function ss_() { return MEMO_.ss || (MEMO_.ss = SpreadsheetApp.getActiveSpreadsheet()); }
function tz_() { return MEMO_.tz || (MEMO_.tz = ss_().getSpreadsheetTimeZone() || 'America/New_York'); }

function sheet_(name) {
  MEMO_.sheets = MEMO_.sheets || {};
  if (MEMO_.sheets[name]) return MEMO_.sheets[name];
  const sh = ss_().getSheetByName(name);
  if (!sh) throw new Error('The "' + name + '" tab is missing. In the spreadsheet choose Student Tracker > Set up.');
  return (MEMO_.sheets[name] = sh);
}

function headers_(name) {
  MEMO_.headers = MEMO_.headers || {};
  if (!MEMO_.headers[name]) {
    const sh = sheet_(name);
    MEMO_.headers[name] = sh.getRange(1, 1, 1, Math.max(1, sh.getLastColumn())).getValues()[0].map(String);
  }
  return MEMO_.headers[name];
}

function forget_(name) { if (MEMO_.tables) delete MEMO_.tables[name]; }

function readTable_(name) {
  MEMO_.tables = MEMO_.tables || {};
  if (MEMO_.tables[name]) return MEMO_.tables[name].slice();
  const values = sheet_(name).getDataRange().getValues();
  const out = [];
  if (values.length >= 2) {
    const headers = values[0].map(String);
    MEMO_.headers = MEMO_.headers || {};
    MEMO_.headers[name] = headers;
    for (let i = 1; i < values.length; i++) {
      const row = values[i];
      if (row.every(function (c) { return c === '' || c === null; })) continue;
      const o = { _row: i + 1 };
      headers.forEach(function (h, c) { if (h) o[h] = row[c]; });
      out.push(o);
    }
  }
  MEMO_.tables[name] = out;
  return out.slice();
}

function appendRow_(name, obj) {
  if (BATCH_) { (BATCH_[name] = BATCH_[name] || []).push(obj); return; }
  appendRows_(name, [obj]);
}

/** Adds many rows with a single write (much faster than one at a time). */
function appendRows_(name, objs) {
  if (!objs.length) return;
  const sh = sheet_(name);
  const headers = headers_(name);
  const rows = objs.map(function (obj) { return headers.map(function (h) { return safeCell_(obj[h]); }); });
  if (rows.length === 1) sh.appendRow(rows[0]);
  else {
    const start = sh.getLastRow() + 1;
    const short = start + rows.length - 1 - sh.getMaxRows();
    if (short > 0) sh.insertRowsAfter(sh.getMaxRows(), short);
    sh.getRange(start, 1, rows.length, headers.length).setValues(rows);
  }
  forget_(name);
}

function startBatch_() { BATCH_ = {}; }
function flushBatch_() {
  const queued = BATCH_ || {};
  BATCH_ = null;
  Object.keys(queued).forEach(function (name) { appendRows_(name, queued[name]); });
}

/** Changes some cells of one row with a single read and a single write. */
function updateRow_(name, rowNum, obj) {
  const sh = sheet_(name);
  const headers = headers_(name);
  const range = sh.getRange(rowNum, 1, 1, headers.length);
  const row = range.getValues()[0];
  let changed = false;
  Object.keys(obj).forEach(function (k) {
    const c = headers.indexOf(k);
    if (c >= 0) { row[c] = obj[k]; changed = true; }
  });
  if (changed) range.setValues([row.map(safeCell_)]);
  forget_(name);
}

/** Stops typed text such as "=IMPORTDATA(...)" from being treated as a spreadsheet formula. */
function safeCell_(v) {
  if (v === undefined || v === null) return '';
  if (typeof v === 'string' && /^[=+\-@]/.test(v)) return "'" + v;
  return v;
}

function setting_(key) {
  const row = readTable_('Settings').find(function (r) { return r.Key === key; });
  return row && row.Value !== '' ? row.Value : DEFAULT_SETTINGS[key];
}

function allSettings_() {
  const out = {};
  Object.keys(DEFAULT_SETTINGS).forEach(function (k) { out[k] = String(setting_(k)); });
  return out;
}

function saveSettingValue_(key, value) {
  const row = readTable_('Settings').find(function (r) { return r.Key === key; });
  if (row) updateRow_('Settings', row._row, { Value: value }); else appendRow_('Settings', { Key: key, Value: value });
}

function appUrl_() {
  const saved = String(setting_('Web App URL') || '');
  if (saved) return saved;
  try { return ScriptApp.getService().getUrl() || ''; } catch (err) { return ''; }
}

function areas_() {
  const list = String(setting_('Rating Areas')).split(',').map(function (s) { return s.trim(); }).filter(String);
  return list.length ? list.slice(0, 6) : ['Overall'];
}

function withLock_(fn) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const res = fn();
    // Send the refreshed data back with the answer so the browser does not have to ask again.
    if (res && typeof res === 'object') res.data = api_data();
    return res;
  } finally { lock.releaseLock(); }
}

// ---------------------------------------------------------------------------
// Small utilities
// ---------------------------------------------------------------------------

function norm_(v) { return String(v === undefined || v === null ? '' : v).trim().toLowerCase(); }
function isYes_(v) { return v === true || /^(y|yes|true|1)$/i.test(String(v).trim()); }
function role_(v) {
  if (norm_(v) === 'case manager') return 'Special Ed Teacher'; // older name for the same role
  const m = ROLES.filter(function (r) { return norm_(r) === norm_(v); });
  return m[0] || 'Teacher';
}
function emails_(v) { return String(v || '').split(/[\s,;]+/).map(norm_).filter(String); }
function lines_(v) {
  const arr = Array.isArray(v) ? v : String(v || '').split(/\r?\n/);
  const out = [];
  arr.forEach(function (s) { s = String(s).trim().slice(0, 200); if (s && out.indexOf(s) < 0) out.push(s); });
  return out;
}
function text_(v, max) { return String(v === undefined || v === null ? '' : v).slice(0, max || MAX_TEXT); }
function json_(v) { try { return JSON.parse(v) || {}; } catch (err) { return {}; } }
function iso_(v) { return v instanceof Date && !isNaN(v) ? v.toISOString() : ''; }
/** A sheet cell holding a date (or 'yyyy-MM-dd' text) -> 'yyyy-MM-dd'. */
function dateStr_(v) {
  if (v instanceof Date && !isNaN(v)) return Utilities.formatDate(v, tz_(), 'yyyy-MM-dd');
  const m = String(v || '').match(/^\d{4}-\d{2}-\d{2}/);
  return m ? m[0] : '';
}
function addDays_(d, n) { return new Date(d.getTime() + n * 86400000); }
function daysBetween_(a, b) { return (new Date(b).getTime() - new Date(a).getTime()) / 86400000; }
function fmtDate_(d) { return Utilities.formatDate(new Date(d), tz_(), 'EEE, MMM d'); }
function esc_(s) {
  return String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
}
function nameFromEmail_(e) {
  return String(e).split('@')[0].split(/[._-]+/).filter(String)
    .map(function (p) { return p.charAt(0).toUpperCase() + p.slice(1); }).join(' ');
}
/** How a student is named in email (Settings > Student Name In Emails). */
function emailName_(name) {
  const mode = norm_(setting_('Student Name In Emails'));
  const parts = String(name).trim().split(/\s+/);
  if (mode === 'full') return String(name);
  if (mode === 'initials') return parts.map(function (p) { return p.charAt(0).toUpperCase() + '.'; }).join('');
  if (parts.length < 2) return String(name);
  return parts[0] + ' ' + parts[parts.length - 1].charAt(0).toUpperCase() + '.';
}

// ---------------------------------------------------------------------------
// Sample data (made-up students) so you can try the app before adding real ones
// ---------------------------------------------------------------------------

function loadSampleData() {
  setupCore_();
  removeSampleData();
  const me = norm_(Session.getEffectiveUser().getEmail());
  const domain = me.split('@')[1] || 'example.org';
  const subjects = ['Math', 'ELA', 'Science', 'Social Studies'];
  const teachers = subjects.map(function (s) { return 'sample.' + s.toLowerCase().replace(/\s+/g, '') + '@' + domain; });
  teachers.forEach(function (t, i) {
    appendRow_('Staff', { Email: t, Name: 'Sample ' + subjects[i] + ' Teacher', Role: 'Teacher', Subject: subjects[i], Active: 'Yes' });
  });
  const kids = [
    ['Avery Example', '6', ['Extended time (1.5x) on tests', 'Preferential seating', 'Chunked assignments'], 3.2, 0.14],
    ['Jordan Sample', '7', ['Movement breaks', 'Copy of class notes', 'Extended time (1.5x) on tests'], 4.0, -0.2],
    ['Riley Placeholder', '7', ['Check for understanding', 'Reduced distraction testing space'], 2.4, 0.02],
    ['Casey Demo', '8', ['Use of a calculator', 'Preferential seating', 'Agenda check at end of day'], 3.8, 0.03],
  ];
  const areas = areas_();
  startBatch_();
  let seed = 7;
  const rnd = function () { seed = (seed * 1103515245 + 12345) % 2147483648; return seed / 2147483648; };
  const usedOpts = ['Regularly', 'Regularly', 'Sometimes', 'Rarely'];
  const helpOpts = ['Yes', 'Yes', 'Somewhat', 'Not yet'];
  const now = new Date();
  kids.forEach(function (k, ki) {
    const id = 'SAMPLE-' + (ki + 1);
    appendRow_('Students', {
      'Student ID': id, Name: k[0], Grade: k[1], Accommodations: k[2].join('\n'),
      'Next Meeting': ki < 2 ? Utilities.formatDate(addDays_(now, ki === 0 ? 20 : 45), tz_(), 'yyyy-MM-dd') : '',
      Teachers: teachers.concat(ki === 0 ? [me] : []).join(', '), Team: me, Active: 'Yes', Notes: 'Made-up sample student.',
    });
    for (let round = 6; round >= 0; round--) {
      const when = addDays_(now, -round * 14 - 2);
      teachers.forEach(function (t, ti) {
        const reqId = Utilities.getUuid();
        const answered = rnd() > 0.15 && round > 0 || (round === 0 && ti < 2);
        const req = {
          'Request ID': reqId, Created: when, 'Created By': me, 'Student ID': id, 'Teacher Email': t,
          Status: answered ? 'Responded' : (round > 0 ? 'No response' : 'Pending'), Due: addDays_(when, 5), Note: '', Type: 'Manual', 'Reminders Sent': 0,
        };
        if (!answered) { appendRow_('Requests', req); return; }
        const at = addDays_(when, 1 + Math.floor(rnd() * 4));
        req['Responded At'] = at;
        appendRow_('Requests', req);
        const ratings = {};
        let sum = 0;
        areas.forEach(function (a, ai) {
          const base = k[3] + (6 - round) * k[4] + (ti - 1.5) * 0.25 + (ai - 1.5) * 0.2 + (rnd() - 0.5) * 1.2;
          const v = Math.max(1, Math.min(5, Math.round(base)));
          ratings[a] = v; sum += v;
        });
        const acc = {};
        k[2].forEach(function (a) { acc[a] = { used: usedOpts[Math.floor(rnd() * 4)], helping: helpOpts[Math.floor(rnd() * 4)] }; });
        const avg = Math.round((sum / areas.length) * 100) / 100;
        appendRow_('Responses', {
          'Response ID': Utilities.getUuid(), 'Request ID': reqId, Timestamp: at, 'Student ID': id, 'Teacher Email': t,
          Subject: subjects[ti], Average: avg, Ratings: JSON.stringify(ratings), Accommodations: JSON.stringify(acc),
          Strengths: ['Strong in class discussion; asks good questions.', 'Works well with a partner and helps others.', 'Creative problem solver, especially hands-on.', 'Keeps trying when work is hard.'][ti],
          Weaknesses: avg < 3.6 ? ['Has trouble getting started on written work.', 'Missing assignments; loses track of due dates.', 'Loses focus during longer independent tasks.', 'Rushes and skips directions.'][(ti + round) % 4] : '',
          'Other Supports': round % 3 === 0 && ti === 1 ? 'Sentence starters and a graphic organizer for writing.' : '',
          'Current Grade': ['A-', 'B+', 'B', 'C+', 'C'][Math.max(0, Math.min(4, 5 - Math.round(avg)))],
          'Follow Up': avg < 2.3 ? 'Yes' : 'No', 'Follow Up Done': round > 2 && avg < 2.3 ? 'Yes' : '',
        });
      });
    }
  });
  // One pending request addressed to you, so you can try the teacher form.
  appendRow_('Requests', {
    'Request ID': Utilities.getUuid(), Created: now, 'Created By': me, 'Student ID': 'SAMPLE-1', 'Teacher Email': me,
    Status: 'Pending', Due: addDays_(now, 5), Note: 'This is a sample request so you can try the form.', Type: 'Manual', 'Reminders Sent': 0,
  });
  flushBatch_();
}

function removeSampleData() {
  const drop = function (name, test) {
    const sh = sheet_(name);
    readTable_(name).reverse().forEach(function (r) { if (test(r)) sh.deleteRow(r._row); });
    forget_(name);
  };
  drop('Responses', function (r) { return String(r['Student ID']).indexOf('SAMPLE-') === 0; });
  drop('Requests', function (r) { return String(r['Student ID']).indexOf('SAMPLE-') === 0; });
  drop('Students', function (r) { return String(r['Student ID']).indexOf('SAMPLE-') === 0; });
  drop('Staff', function (r) { return norm_(r.Email).indexOf('sample.') === 0; });
}
