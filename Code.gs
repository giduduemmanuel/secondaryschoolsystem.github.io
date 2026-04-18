// ============================================================
//  School Manager – Primary School Report Card System
//  FILE: Code.gs  (Google Apps Script Backend)
//  Version: 2.0
//  Description: All server-side logic, sheet operations,
//               authentication, and web app entry point.
//
//  HOW TO DEPLOY:
//  1. Open Google Sheets → Extensions → Apps Script
//  2. Paste this file as Code.gs
//  3. Paste index.html as a new HTML file named "index"
//  4. Run setupSpreadsheet() ONCE from the editor to create sheets
//  5. Deploy → New Deployment → Web App
//     - Execute as: Me
//     - Who has access: Anyone (or Anyone within your organisation)
// ============================================================

// ─────────────────────────────────────────
//  SHEET NAME CONSTANTS
// ─────────────────────────────────────────
const SHEETS = {
  SCHOOL      : 'SchoolDetails',
  CLASSES     : 'Classes',
  STREAMS     : 'Streams',
  SUBJECTS    : 'Subjects',
  TEACHERS    : 'Teachers',
  USERS       : 'Users',
  GRADES      : 'GradeComments',
  LOGS        : 'SystemLogs',
  ARCHIVED    : 'ArchivedLearners',
  STREAM_SUBJ : 'StreamSubjects',
  SUBJECT_ENROLLMENTS: 'SubjectEnrollments',
  DEADLINES   : 'Deadlines',
  CONFIG      : 'SystemConfig',
};

// ─────────────────────────────────────────
//  S5/S6 POINTS SCALE (static core scale)
//  A=6, B=5, C=4, D=3, E=2
//  Stored in SystemConfig as JSON
// ─────────────────────────────────────────

/**
 * getCorePointsScale – returns static core points scale object
 * { A:6, B:5, C:4, D:3, E:2 }
 * This is hardcoded per spec and cannot be changed by admin.
 */
function getCorePointsScale() {
  return { A: 6, B: 5, C: 4, D: 3, E: 2 };
}

/**
 * getElectiveGradeScale – returns the admin-configured elective pass grade.
 * Returns { passGrade: 'C4', passScore: 50 }  (example defaults)
 * An elective earns 1 point if the learner's grade meets/exceeds passGrade.
 */
function getElectiveGradeScale() {
  const sh   = getSheet(SHEETS.CONFIG);
  const data = sh.getDataRange().getValues();
  const defaults = { passGrade: 'C4', passScore: 50 };
  for (let i = 1; i < data.length; i++) {
    if (data[i][0] === 'electiveGradeScale') {
      try { return Object.assign(defaults, JSON.parse(data[i][1])); } catch(e) {}
    }
  }
  return defaults;
}

/**
 * saveElectiveGradeScale – saves { passGrade, passScore } to SystemConfig.
 */
function saveElectiveGradeScale(scale) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(30000);
    const sh   = getSheet(SHEETS.CONFIG);
    const data = sh.getDataRange().getValues();
    for (let i = 1; i < data.length; i++) {
      if (data[i][0] === 'electiveGradeScale') {
        sh.getRange(i + 1, 2).setValue(JSON.stringify(scale));
        return { success: true };
      }
    }
    sh.appendRow(['electiveGradeScale', JSON.stringify(scale)]);
    return { success: true };
  } catch (e) {
    return { success: false, message: 'Save failed: ' + e.message };
  } finally {
    lock.releaseLock();
  }
}

/**
 * getS5S6Classes – returns the list of class names treated as S5/S6
 * (admin-configurable, stored in SystemConfig).
 */
function getS5S6Classes() {
  const sh   = getSheet(SHEETS.CONFIG);
  const data = sh.getDataRange().getValues();
  const defaults = ['S5', 'S6', 'Senior 5', 'Senior 6'];
  for (let i = 1; i < data.length; i++) {
    if (data[i][0] === 's5s6Classes') {
      try { return JSON.parse(data[i][1]); } catch(e) {}
    }
  }
  return defaults;
}

/**
 * saveS5S6Classes – saves the list of class names treated as S5/S6.
 */
function saveS5S6Classes(classList) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(30000);
    const sh   = getSheet(SHEETS.CONFIG);
    const data = sh.getDataRange().getValues();
    for (let i = 1; i < data.length; i++) {
      if (data[i][0] === 's5s6Classes') {
        sh.getRange(i + 1, 2).setValue(JSON.stringify(classList));
        return { success: true };
      }
    }
    sh.appendRow(['s5s6Classes', JSON.stringify(classList)]);
    return { success: true };
  } catch (e) {
    return { success: false, message: 'Save failed: ' + e.message };
  } finally {
    lock.releaseLock();
  }
}

// ─────────────────────────────────────────
//  NEXT TERM DATE CONFIG
// ─────────────────────────────────────────

/**
 * getNextTermDate – returns the configured next term start date or null.
 */
function getNextTermDate() {
  const sh   = getSheet(SHEETS.CONFIG);
  const data = sh.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (data[i][0] === 'nextTermDate') {
      const value = data[i][1];
      if (!value) return null;
      if (value instanceof Date) {
        return Utilities.formatDate(value, Session.getScriptTimeZone(), 'yyyy-MM-dd');
      }
      return String(value).trim() || null;
    }
  }
  return null;
}

/**
 * saveNextTermDate – saves the next term start date to SystemConfig.
 */
function saveNextTermDate(dateString) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(30000);
    const sh   = getSheet(SHEETS.CONFIG);
    const data = sh.getDataRange().getValues();
    for (let i = 1; i < data.length; i++) {
      if (data[i][0] === 'nextTermDate') {
        sh.getRange(i + 1, 2).setValue(dateString || '');
        return { success: true };
      }
    }
    sh.appendRow(['nextTermDate', dateString || '']);
    return { success: true };
  } catch (e) {
    return { success: false, message: 'Save failed: ' + e.message };
  } finally {
    lock.releaseLock();
  }
}

// ─────────────────────────────────────────
//  WEB APP ENTRY POINT
// ─────────────────────────────────────────

function doGet(e) {
  return HtmlService
    .createHtmlOutputFromFile('index')
    .setTitle('School Manager – Report Card System')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

// ─────────────────────────────────────────
//  ONE-TIME SETUP  (run manually once)
// ─────────────────────────────────────────

function setupSpreadsheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  function getOrCreate(name, headers) {
    let sh = ss.getSheetByName(name);
    if (!sh) {
      sh = ss.insertSheet(name);
      sh.getRange(1, 1, 1, headers.length).setValues([headers]);
      sh.getRange(1, 1, 1, headers.length)
        .setBackground('#F4620F').setFontColor('#ffffff').setFontWeight('bold');
    }
    return sh;
  }

  getOrCreate(SHEETS.SCHOOL,      ['Key', 'Value']);
  getOrCreate(SHEETS.CLASSES,     ['ClassID', 'ClassName']);
  getOrCreate(SHEETS.STREAMS,     ['StreamID', 'ClassID', 'StreamName']);
  getOrCreate(SHEETS.SUBJECTS,    ['SubjectID', 'SubjectName', 'Code', 'Category', 'Active']);
  getOrCreate(SHEETS.TEACHERS,    ['TeacherID', 'Name', 'UserID', 'Email', 'Initials', 'Subjects', 'Classes', 'Streams', 'Active']);
  getOrCreate(SHEETS.USERS,       ['UserID', 'PasswordHash', 'Role', 'Name']);
  getOrCreate(SHEETS.GRADES,      ['MinScore', 'MaxScore', 'Grade', 'Comment']);
  getOrCreate(SHEETS.LOGS,        ['LogID', 'Timestamp', 'UserID', 'Name', 'Action', 'Detail']);
  getOrCreate(SHEETS.ARCHIVED,    ['LearnerID', 'Name', 'Class', 'Stream', 'Sex', 'Year', 'Term', 'Email', 'Combination', 'ArchivedOn']);
  getOrCreate(SHEETS.STREAM_SUBJ, ['ClassID', 'Stream', 'Subjects']);
  getOrCreate(SHEETS.SUBJECT_ENROLLMENTS, ['ClassID', 'Stream', 'Subject', 'LearnerID']);
  getOrCreate(SHEETS.DEADLINES,   ['ClassID', 'Deadline', 'Locked']);
  getOrCreate(SHEETS.CONFIG,      ['Key', 'Value']);

  // Seed default admin user
  const usersSh = ss.getSheetByName(SHEETS.USERS);
  if (usersSh.getLastRow() < 2) {
    usersSh.appendRow(['admin', hashPassword('admin123'), 'admin', 'Admin User']);
  }

  // Seed default grade scale
  const gradesSh = ss.getSheetByName(SHEETS.GRADES);
  if (gradesSh.getLastRow() < 2) {
    [
      [90, 100, 'D1', 'Excellent work! You are doing great!'],
      [75,  89, 'D2', 'Outstanding performance! Keep it up!'],
      [65,  74, 'C3', 'Good work. Keep improving!'],
      [55,  64, 'C4', 'Fair performance. More effort needed.'],
      [45,  54, 'C5', 'Below average. Please work harder.'],
      [35,  44, 'P6', 'Pass. Needs more effort.'],
      [ 0,  34, 'F9', 'Fail. Must work much harder.'],
    ].forEach(row => gradesSh.appendRow(row));
  }

  try {
    SpreadsheetApp.getUi().alert('School Manager setup complete! All sheets created.');
  } catch (err) {
    Logger.log('School Manager setup complete! All sheets created.');
  }
}

// ─────────────────────────────────────────
//  MODULE 1: AUTHENTICATION
// ─────────────────────────────────────────

function login(uid, pwd) {
  const sh = getSheet(SHEETS.USERS);
  const data = sh.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (data[i][0] === uid && data[i][1] === hashPassword(pwd)) {
      addLog(uid, data[i][3], 'Login', uid + ' logged in');
      return { success: true, uid: data[i][0], role: data[i][2], name: data[i][3] };
    }
  }
  return { success: false, message: 'Invalid User ID or password' };
}

function hashPassword(pwd) {
  const bytes = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, pwd);
  return bytes.map(b => ('0' + (b & 0xFF).toString(16)).slice(-2)).join('');
}

function createUser(uid, pwd, role, name) {
  const sh = getSheet(SHEETS.USERS);
  const data = sh.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (data[i][0] === uid) return { success: false, message: 'User ID already exists' };
  }
  sh.appendRow([uid, hashPassword(pwd), role, name]);
  return { success: true };
}

function resetPassword(uid, newPwd) {
  const sh = getSheet(SHEETS.USERS);
  const data = sh.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (data[i][0] === uid) {
      sh.getRange(i + 1, 2).setValue(hashPassword(newPwd));
      return { success: true };
    }
  }
  return { success: false, message: 'User not found' };
}

function getUsers() {
  const sh = getSheet(SHEETS.USERS);
  const data = sh.getDataRange().getValues();
  const users = [];
  for (let i = 1; i < data.length; i++) {
    users.push({
      uid: data[i][0],
      role: data[i][2],
      name: data[i][3]
    });
  }
  return users;
}

function updateUser(uid, role, name) {
  const sh = getSheet(SHEETS.USERS);
  const data = sh.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (data[i][0] === uid) {
      sh.getRange(i + 1, 3).setValue(role);
      sh.getRange(i + 1, 4).setValue(name);
      return { success: true };
    }
  }
  return { success: false, message: 'User not found' };
}

function deleteUser(uid) {
  const sh = getSheet(SHEETS.USERS);
  const data = sh.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (data[i][0] === uid) {
      sh.deleteRow(i + 1);
      return { success: true };
    }
  }
  return { success: false, message: 'User not found' };
}

// ─────────────────────────────────────────
//  MODULE 2: SCHOOL DETAILS
// ─────────────────────────────────────────

function getSchoolDetails() {
  const sh = getSheet(SHEETS.SCHOOL);
  const data = sh.getDataRange().getValues();
  const result = {};
  for (let i = 1; i < data.length; i++) result[data[i][0]] = data[i][1];
  return result;
}

function saveSchoolDetails(details) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(30000);
    const sh = getSheet(SHEETS.SCHOOL);
    const lastRow = sh.getLastRow();
    if (lastRow > 1) sh.getRange(2, 1, lastRow - 1, 2).clearContent();
    const rows = Object.entries(details).map(([k, v]) => [k, v]);
    if (rows.length) sh.getRange(2, 1, rows.length, 2).setValues(rows);
    return { success: true };
  } catch (e) {
    return { success: false, message: 'Save failed: ' + e.message };
  } finally {
    lock.releaseLock();
  }
}

function saveLogo(base64Data) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(30000);
    const sh = getSheet(SHEETS.SCHOOL);
    const data = sh.getDataRange().getValues();
    for (let i = 1; i < data.length; i++) {
      if (data[i][0] === 'logoBase64') {
        sh.getRange(i + 1, 2).setValue(base64Data);
        return { success: true };
      }
    }
    sh.appendRow(['logoBase64', base64Data]);
    return { success: true };
  } catch (e) {
    return { success: false, message: 'Save failed: ' + e.message };
  } finally {
    lock.releaseLock();
  }
}

// ─────────────────────────────────────────
//  MODULE 3: CLASSES & STREAMS
// ─────────────────────────────────────────

function getClasses() {
  const clsSh   = getSheet(SHEETS.CLASSES);
  const strSh   = getSheet(SHEETS.STREAMS);
  const classes = sheetToObjects(clsSh, ['id', 'name']);
  const streams = sheetToObjects(strSh, ['id', 'classId', 'name']);
  return classes.map(c => ({
    ...c,
    streams: streams.filter(s => s.classId === c.id).map(s => s.name)
  }));
}

function addClass(classId, className) {
  getSheet(SHEETS.CLASSES).appendRow([classId, className]);
  return { success: true };
}

function addStream(streamId, classId, streamName) {
  getSheet(SHEETS.STREAMS).appendRow([streamId, classId, streamName]);
  return { success: true };
}

function deleteClass(classId) {
  deleteRowWhere(SHEETS.CLASSES, 0, classId);
  deleteRowWhere(SHEETS.STREAMS, 1, classId);
  return { success: true };
}

// ─────────────────────────────────────────
//  MODULE 4: SUBJECTS
// ─────────────────────────────────────────

function getSubjects() {
  return sheetToObjects(getSheet(SHEETS.SUBJECTS), ['id', 'name', 'code', 'category', 'active'])
    .map(s => ({ ...s, active: s.active === true || s.active === 'TRUE' }));
}

function addSubject(id, name, code, category) {
  getSheet(SHEETS.SUBJECTS).appendRow([id, name, code, category, true]);
  return { success: true };
}

function toggleSubject(subjectId, active) {
  const sh = getSheet(SHEETS.SUBJECTS);
  const data = sh.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (data[i][0] === subjectId) { sh.getRange(i + 1, 5).setValue(active); break; }
  }
  return { success: true };
}

function deleteSubject(subjectId) {
  deleteRowWhere(SHEETS.SUBJECTS, 0, subjectId);
  return { success: true };
}

function updateSubject(subjectId, name, code, category) {
  const sh = getSheet(SHEETS.SUBJECTS);
  const data = sh.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (data[i][0] === subjectId) {
      sh.getRange(i + 1, 2).setValue(name);
      sh.getRange(i + 1, 3).setValue(code);
      sh.getRange(i + 1, 4).setValue(category);
      return { success: true };
    }
  }
  return { success: false, message: 'Subject not found' };
}

// ─────────────────────────────────────────
//  MODULE 5: TEACHERS
// ─────────────────────────────────────────

function getTeachers() {
  return sheetToObjects(getSheet(SHEETS.TEACHERS),
    ['id', 'name', 'uid', 'email', 'initials', 'subjects', 'classes', 'streams', 'active'])
    .map(t => ({
      ...t,
      active:   t.active === true || t.active === 'TRUE',
      initials: t.initials ? String(t.initials).toUpperCase() : '',
      subjects: t.subjects ? String(t.subjects).split('|') : [],
      classes:  t.classes  ? String(t.classes).split('|')  : [],
      streams:  t.streams  ? String(t.streams).split('|')  : [],
    }));
}

function addTeacher(teacher) {
  getSheet(SHEETS.TEACHERS).appendRow([
    teacher.id, teacher.name, teacher.uid, teacher.email,
    (teacher.initials || '').toUpperCase(),
    teacher.subjects.join('|'),
    teacher.classes.join('|'),
    teacher.streams.join('|'),
    true
  ]);
  return createUser(teacher.uid, teacher.password, 'teacher', teacher.name);
}

function deleteTeacher(teacherId) {
  deleteRowWhere(SHEETS.TEACHERS, 0, teacherId);
  return { success: true };
}

function updateTeacher(teacher) {
  const sh = getSheet(SHEETS.TEACHERS);
  const data = sh.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (data[i][0] === teacher.id) {
      sh.getRange(i + 1, 2).setValue(teacher.name);
      sh.getRange(i + 1, 3).setValue(teacher.uid);
      sh.getRange(i + 1, 4).setValue(teacher.email);
      sh.getRange(i + 1, 5).setValue((teacher.initials || '').toUpperCase());
      sh.getRange(i + 1, 6).setValue(teacher.subjects.join('|'));
      sh.getRange(i + 1, 7).setValue(teacher.classes.join('|'));
      sh.getRange(i + 1, 8).setValue(teacher.streams.join('|'));
      return { success: true };
    }
  }
  return { success: false, message: 'Teacher not found' };
}

/**
 * getTeacherInitials – returns initials for a teacher assigned to a subject/class/stream.
 * Used by the frontend to resolve Tr. column on report cards.
 * Returns: { subjectName: 'SN', ... } map for all subjects provided.
 */
function getTeacherInitialsMap(subjects, className, stream) {
  const teachers = getTeachers();
  const result   = {};
  subjects.forEach(subj => {
    // 1. Exact: subject + class + stream
    let t = teachers.find(t =>
      t.subjects.includes(subj) && t.classes.includes(className) && t.streams.includes(stream));
    // 2. Subject + class (any stream)
    if (!t) t = teachers.find(t =>
      t.subjects.includes(subj) && t.classes.includes(className));
    // 3. Subject only
    if (!t) t = teachers.find(t => t.subjects.includes(subj));
    if (t) {
      result[subj] = t.initials
        ? t.initials.toUpperCase()
        : t.name.split(' ').map(n => n[0]).join('').toUpperCase();
    } else {
      result[subj] = '—';
    }
  });
  return result;
}

// ─────────────────────────────────────────
//  MODULE 6: LEARNERS
// ─────────────────────────────────────────

function getLearnerSheetName(className) {
  return 'Learners_' + className.replace(/\s+/g, '_');
}

function ensureLearnerSheet(className) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const name = getLearnerSheetName(className);
  let sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    const headers = ['LearnerID', 'Name', 'Class', 'Stream', 'Sex', 'Year', 'Term', 'Email', 'Combination', 'Archived'];
    sh.getRange(1, 1, 1, headers.length).setValues([headers]);
    sh.getRange(1, 1, 1, headers.length)
      .setBackground('#F4620F').setFontColor('#ffffff').setFontWeight('bold');
  }
  return sh;
}

function getLearnersByClass(className) {
  const sh = ensureLearnerSheet(className);
  return sheetToObjects(sh, ['id','name','class','stream','sex','year','term','email','combination','archived'])
    .filter(l => l.archived !== true && l.archived !== 'TRUE');
}

function getAllLearners() {
  const classes = getClasses();
  let all = [];
  classes.forEach(c => {
    try { all = all.concat(getLearnersByClass(c.name)); } catch(e) {}
  });
  return all;
}

function addLearner(learner) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(30000);
    const sh = ensureLearnerSheet(learner.class);
    sh.appendRow([
      learner.id, learner.name, learner.class, learner.stream,
      learner.sex, learner.year, learner.term, learner.email || '', learner.combination || '', false
    ]);
    return { success: true };
  } catch (e) {
    return { success: false, message: 'Save failed: ' + e.message };
  } finally {
    lock.releaseLock();
  }
}

function updateLearner(learner) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(30000);
    const sh = ensureLearnerSheet(learner.class);
    const data = sh.getDataRange().getValues();
    for (let i = 1; i < data.length; i++) {
      if (String(data[i][0]) === String(learner.id)) {
        sh.getRange(i + 1, 2).setValue(learner.name);
        sh.getRange(i + 1, 4).setValue(learner.stream);
        sh.getRange(i + 1, 5).setValue(learner.sex);
        sh.getRange(i + 1, 6).setValue(learner.year);
        sh.getRange(i + 1, 7).setValue(learner.term);
        sh.getRange(i + 1, 8).setValue(learner.email || '');
        sh.getRange(i + 1, 9).setValue(learner.combination || '');
        return { success: true };
      }
    }
    return { success: false, message: 'Learner not found' };
  } catch (e) {
    return { success: false, message: 'Save failed: ' + e.message };
  } finally {
    lock.releaseLock();
  }
}

function archiveLearner(learnerId, className) {
  const sh   = ensureLearnerSheet(className);
  const data = sh.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][0]) === String(learnerId)) {
      const archivedOn = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'dd/MM/yyyy');
      getSheet(SHEETS.ARCHIVED)
        .appendRow([...data[i].slice(0, 9), archivedOn]);
      sh.deleteRow(i + 1);
      addLog('system', 'System', 'Learner Deleted', 'Archived: ' + data[i][1] + ' from ' + className);
      return { success: true };
    }
  }
  return { success: false, message: 'Learner not found in ' + className };
}

function getArchivedLearners() {
  const sh   = getSheet(SHEETS.ARCHIVED);
  const data = sh.getDataRange().getValues();
  if (data.length < 2) return [];
  const keys = ['id','name','class','stream','sex','year','term','email','combination','archivedOn'];
  return data.slice(1)
    .map(row => {
      const obj = {};
      keys.forEach((k, i) => { obj[k] = row[i] !== undefined ? String(row[i]) : ''; });
      return obj;
    })
    .filter(l => l.id && l.id !== '')   // skip blank rows
    .reverse();                          // newest archived first
}

function restoreArchivedLearner(learnerId) {
  const archSh = getSheet(SHEETS.ARCHIVED);
  const data   = archSh.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][0]) === String(learnerId)) {
      const learnerName = data[i][1];
      addLearner({
        id:     data[i][0], name: data[i][1], class:  data[i][2],
        stream: data[i][3], sex:  data[i][4],
        year:   String(data[i][5]), term: String(data[i][6]), email: data[i][7]
      });
      archSh.deleteRow(i + 1);
      addLog('system', 'System', 'Learner Restored', 'Restored: ' + learnerName);
      return { success: true };
    }
  }
  return { success: false, message: 'Archived learner not found' };
}

function permanentDeleteLearner(learnerId) {
  deleteRowWhere(SHEETS.ARCHIVED, 0, learnerId);
  return { success: true };
}

// ─────────────────────────────────────────
//  MODULE 7: MARKS ENTRY
// ─────────────────────────────────────────

function getMarksSheetName(className, subjectName) {
  return 'Marks_' + className.replace(/\s+/g,'_') + '_' + subjectName.replace(/[\s\/]+/g,'_');
}

function ensureMarksSheet(className, subjectName) {
  const ss   = SpreadsheetApp.getActiveSpreadsheet();
  const name = getMarksSheetName(className, subjectName);
  let sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    const headers = ['LearnerID','Name','Class','Stream','Year','Term','ExamLevel','A1Score','ExamScore','Total'];
    sh.getRange(1, 1, 1, headers.length).setValues([headers]);
    sh.getRange(1, 1, 1, headers.length)
      .setBackground('#F4620F').setFontColor('#ffffff').setFontWeight('bold');
  }
  return sh;
}

/**
 * saveMarks – batch save marks for one subject/class/stream/exam combination.
 * marksArray: [{ learnerId, name, a1, exam, total }]
 */
function saveMarks(className, subjectName, stream, year, term, examLevel, marksArray) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(30000); // Wait up to 30 seconds for the lock
    const sh   = ensureMarksSheet(className, subjectName);
    const data = sh.getDataRange().getValues();

    // Map existing rows by composite key
    const keyMap = {};
    for (let i = 1; i < data.length; i++) {
      const k = [data[i][0], data[i][3], data[i][4], data[i][5], data[i][6]].join('|');
      keyMap[k] = i + 1;
    }

    marksArray.forEach(m => {
      const k    = [m.learnerId, stream, year, term, examLevel].join('|');
      const row  = [m.learnerId, m.name, className, stream, year, term, examLevel, m.a1, m.exam, m.total];
      if (keyMap[k]) {
        sh.getRange(keyMap[k], 1, 1, 10).setValues([row]);
      } else {
        sh.appendRow(row);
      }
    });
    return { success: true };
  } catch (e) {
    return { success: false, message: 'Save failed: ' + e.message };
  } finally {
    lock.releaseLock();
  }
}

/**
 * saveMarksOverwrite – replace all existing marks rows for the given stream/year/term/examLevel
 */
function saveMarksOverwrite(className, subjectName, stream, year, term, examLevel, marksArray) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(30000);
    const sh = ensureMarksSheet(className, subjectName);
    const data = sh.getDataRange().getValues();
    const header = data[0] || ['LearnerID','Name','Class','Stream','Year','Term','ExamLevel','A1Score','ExamScore','Total'];

    const filtered = [header].concat(data.slice(1).filter(row => {
      return !(row[3] === stream && String(row[4]) === String(year) && String(row[5]) === String(term) && row[6] === examLevel);
    }));

    const rowsToWrite = filtered.concat(marksArray.map(m => [m.learnerId, m.name, className, stream, year, term, examLevel, m.a1, m.exam, m.total]));
    sh.clearContents();
    sh.getRange(1, 1, rowsToWrite.length, header.length).setValues(rowsToWrite);

    const totalRows = sh.getMaxRows();
    if (totalRows > rowsToWrite.length) {
      sh.deleteRows(rowsToWrite.length + 1, totalRows - rowsToWrite.length);
    }

    return { success: true };
  } catch (e) {
    return { success: false, message: 'Save failed: ' + e.message };
  } finally {
    lock.releaseLock();
  }
}

/**
 * getMarks – fetch marks for a class/subject/stream/year/term/examLevel.
 * Returns: { learnerId: { a1, exam, total } }
 */
function getMarks(className, subjectName, stream, year, term, examLevel) {
  const sh   = ensureMarksSheet(className, subjectName);
  const data = sh.getDataRange().getValues();
  const result = {};
  for (let i = 1; i < data.length; i++) {
    if (data[i][3] === stream &&
        String(data[i][4]) === String(year)  &&
        String(data[i][5]) === String(term)  &&
        data[i][6] === examLevel) {
      result[String(data[i][0])] = {
        a1:    Number(data[i][7]) || 0,
        exam:  Number(data[i][8]) || 0,
        total: Number(data[i][9]) || 0
      };
    }
  }
  return result;
}

function getSubjectEnrollment(classId, stream, subjectName) {
  const sh   = getSheet(SHEETS.SUBJECT_ENROLLMENTS);
  const data = sh.getDataRange().getValues();
  const enrolled = [];
  for (let i = 1; i < data.length; i++) {
    if (data[i][0] === classId && data[i][1] === stream && data[i][2] === subjectName) {
      enrolled.push(String(data[i][3]));
    }
  }
  return enrolled;
}

function saveSubjectEnrollment(classId, stream, subjectName, learnerIds) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(30000);
    const sh   = getSheet(SHEETS.SUBJECT_ENROLLMENTS);
    const data = sh.getDataRange().getValues();
    const rowsToDelete = [];
    for (let i = 1; i < data.length; i++) {
      if (data[i][0] === classId && data[i][1] === stream && data[i][2] === subjectName) {
        rowsToDelete.push(i + 1);
      }
    }
    for (let i = rowsToDelete.length - 1; i >= 0; i--) {
      sh.deleteRow(rowsToDelete[i]);
    }
    learnerIds.forEach(id => sh.appendRow([classId, stream, subjectName, id]));
    return { success: true };
  } catch (e) {
    return { success: false, message: 'Save failed: ' + e.message };
  } finally {
    lock.releaseLock();
  }
}

function getSubjectEnrolledLearners(className, stream, subjectName) {
  const classObj = getClasses().find(c => c.name === className);
  if (!classObj) return [];
  const learners = getLearnersByClass(className).filter(l => l.stream === stream);
  const enrolledIds = getSubjectEnrollment(classObj.id, stream, subjectName);
  return learners.filter(l => enrolledIds.includes(l.id));
}

// ─────────────────────────────────────────
//  MODULE 8: REPORT CARD  (PDF + Email)
// ─────────────────────────────────────────

/**
 * generateReportPDF – saves HTML as PDF in Drive and returns URL.
 * Called from the frontend with the rendered HTML string.
 */
function generateReportPDF(reportHtml, filename) {
  try {
    const blob = Utilities.newBlob(reportHtml, 'text/html', filename + '.html');
    const pdfBlob = blob.getAs('application/pdf').setName(filename + '.pdf');
    const file = DriveApp.createFile(pdfBlob);
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    return { success: true, url: file.getDownloadUrl() };
  } catch (e) {
    return { success: false, message: e.message };
  }
}

function emailReport(toEmail, learnerName, reportHtml, customMessage) {
  try {
    const pdfBlob = Utilities.newBlob(reportHtml, 'text/html')
      .getAs('application/pdf').setName('Report_' + learnerName + '.pdf');
    MailApp.sendEmail({
      to: toEmail,
      subject: 'Academic Report Card – ' + learnerName,
      body: customMessage ||
        'Dear Parent/Guardian,\n\nPlease find attached the academic report card for ' +
        learnerName + '.\n\nRegards,\nSchool Administration',
      attachments: [pdfBlob]
    });
    return { success: true };
  } catch (e) {
    return { success: false, message: e.message };
  }
}

/**
 * sendTeacherNotification – sends a notification email to specified teachers
 * @param {string[]} teacherIds - Array of teacher IDs to send to, or ['all'] for all teachers
 * @param {string} subject - Email subject
 * @param {string} message - Email body
 * @param {string} senderName - Name of the admin sending the notification
 * @returns {object} - { success: boolean, sent: number, failed: number, errors: [] }
 */
function sendTeacherNotification(teacherIds, subject, message, senderName) {
  try {
    const teachers = getTeachers().filter(t => t.active);
    let recipients = [];

    if (teacherIds.includes('all')) {
      recipients = teachers;
    } else {
      recipients = teachers.filter(t => teacherIds.includes(t.id));
    }

    if (recipients.length === 0) {
      return { success: false, message: 'No active teachers found with the specified IDs' };
    }

    let sent = 0;
    let failed = 0;
    const errors = [];

    recipients.forEach(teacher => {
      if (!teacher.email || teacher.email.trim() === '') {
        failed++;
        errors.push(`Teacher ${teacher.name}: No email address`);
        return;
      }

      try {
        const personalizedMessage = `Dear ${teacher.name},\n\n${message}\n\nRegards,\n${senderName}\nSchool Administration`;

        MailApp.sendEmail({
          to: teacher.email,
          subject: subject,
          body: personalizedMessage
        });
        sent++;
      } catch (e) {
        failed++;
        errors.push(`Teacher ${teacher.name}: ${e.message}`);
      }
    });

    // Log the notification
    addLog('system', senderName, 'Teacher Notification',
      `Sent notification "${subject}" to ${sent} teachers (${failed} failed)`);

    return {
      success: true,
      sent: sent,
      failed: failed,
      errors: errors,
      total: recipients.length
    };
  } catch (e) {
    return { success: false, message: 'Failed to send notifications: ' + e.message };
  }
}

// ─────────────────────────────────────────
//  MODULE 9: PROMOTION
// ─────────────────────────────────────────

function promoteLearners(learnerIds, fromClass, toClass) {
  const fromSh = ensureLearnerSheet(fromClass);
  const data   = fromSh.getDataRange().getValues();
  const toMove = [];
  const rowsToDelete = [];

  for (let i = 1; i < data.length; i++) {
    if (learnerIds.indexOf(String(data[i][0])) !== -1) {
      toMove.push([...data[i]]);
      rowsToDelete.push(i + 1);
    }
  }
  rowsToDelete.reverse().forEach(r => fromSh.deleteRow(r));

  const toSh = ensureLearnerSheet(toClass);
  toMove.forEach(row => { row[2] = toClass; toSh.appendRow(row); });

  addLog('system', 'System', 'Promotion',
    'Promoted ' + toMove.length + ' learners from ' + fromClass + ' to ' + toClass);
  return { success: true, count: toMove.length };
}

// ─────────────────────────────────────────
//  MODULE 10: GRADE CONFIG + PERFORMANCE
// ─────────────────────────────────────────

function getGrades() {
  return sheetToObjects(getSheet(SHEETS.GRADES), ['min','max','grade','comment'])
    .map(g => ({ ...g, min: Number(g.min), max: Number(g.max) }));
}

/**
 * getPerformanceCategory – returns performance label based on average score
 * 80-100 = "Exceptional"
 * 70-79  = "Outstanding"
 * 60-69  = "Satisfactory"
 * 50-59  = "Basic"
 * 0-49   = "Elementary"
 */
function getPerformanceCategory(avg) {
  avg = Number(avg) || 0;
  if (avg >= 80) return 'Exceptional';
  if (avg >= 70) return 'Outstanding';
  if (avg >= 60) return 'Satisfactory';
  if (avg >= 50) return 'Basic';
  return 'Elementary';
}

function saveGrades(gradesArray) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(30000);
    const sh      = getSheet(SHEETS.GRADES);
    const lastRow = sh.getLastRow();
    if (lastRow > 1) sh.getRange(2, 1, lastRow - 1, 4).clearContent();
    if (gradesArray.length) {
      sh.getRange(2, 1, gradesArray.length, 4)
        .setValues(gradesArray.map(g => [g.min, g.max, g.grade, g.comment]));
    }
    return { success: true };
  } catch (e) {
    return { success: false, message: 'Save failed: ' + e.message };
  } finally {
    lock.releaseLock();
  }
}

// ─────────────────────────────────────────
//  MODULE 11 & 13: STREAM SUBJECTS + DEADLINES
// ─────────────────────────────────────────

function getStreamSubjects(classId, stream) {
  const sh   = getSheet(SHEETS.STREAM_SUBJ);
  const data = sh.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (data[i][0] === classId && data[i][1] === stream) {
      return data[i][2] ? String(data[i][2]).split('|') : [];
    }
  }
  return null;
}

function saveStreamSubjects(classId, stream, subjects) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(30000);
    const sh   = getSheet(SHEETS.STREAM_SUBJ);
    const data = sh.getDataRange().getValues();
    for (let i = 1; i < data.length; i++) {
      if (data[i][0] === classId && data[i][1] === stream) {
        sh.getRange(i + 1, 3).setValue(subjects.join('|'));
        return { success: true };
      }
    }
    sh.appendRow([classId, stream, subjects.join('|')]);
    return { success: true };
  } catch (e) {
    return { success: false, message: 'Save failed: ' + e.message };
  } finally {
    lock.releaseLock();
  }
}

function getDeadlines() {
  return sheetToObjects(getSheet(SHEETS.DEADLINES), ['classId','deadline','locked'])
    .map(d => ({ ...d, locked: d.locked === true || d.locked === 'TRUE' }));
}

function setDeadline(classId, deadline, locked) {
  const sh   = getSheet(SHEETS.DEADLINES);
  const data = sh.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (data[i][0] === classId) {
      sh.getRange(i + 1, 2, 1, 2).setValues([[deadline, locked]]);
      return { success: true };
    }
  }
  sh.appendRow([classId, deadline, locked]);
  return { success: true };
}

// ─────────────────────────────────────────
//  MODULE 12: SYSTEM LOGS
// ─────────────────────────────────────────

function addLog(uid, name, action, detail) {
  const sh = getSheet(SHEETS.LOGS);
  const id = sh.getLastRow();
  sh.appendRow([id, new Date().toLocaleString(), uid, name, action, detail]);
}

function getLogs(filterUid, filterAction) {
  const data = getSheet(SHEETS.LOGS).getDataRange().getValues();
  return data.slice(1)
    .filter(r =>
      (!filterUid    || r[2] === filterUid) &&
      (!filterAction || r[4] === filterAction))
    .map(r => ({ id: r[0], time: r[1], uid: r[2], name: r[3], action: r[4], detail: r[5] }))
    .reverse();
}

function getFilteredLogs(filterUid, filterAction, fromDate, toDate) {
  const data = getSheet(SHEETS.LOGS).getDataRange().getValues();
  return data.slice(1)
    .filter(r => {
      // Basic filters
      if (filterUid && r[2] !== filterUid) return false;
      if (filterAction && r[4] !== filterAction) return false;
      
      // Date filters
      if (fromDate || toDate) {
        try {
          // Parse the timestamp (assuming format: "4/11/2026, 10:30:15 AM")
          const logDateStr = r[1].split(',')[0]; // Get date part
          const logDate = new Date(logDateStr);
          
          if (fromDate) {
            const from = new Date(fromDate + 'T00:00:00');
            if (logDate < from) return false;
          }
          
          if (toDate) {
            const to = new Date(toDate + 'T23:59:59');
            if (logDate > to) return false;
          }
        } catch (e) {
          // If date parsing fails, include the log
        }
      }
      
      return true;
    })
    .map(r => ({ id: r[0], time: r[1], uid: r[2], name: r[3], action: r[4], detail: r[5] }))
    .reverse();
}

// ─────────────────────────────────────────
//  MODULE 13b: REPORT EXAM LEVELS CONFIG
//  Stores which exam levels (A1,BOT,MOT,EOT) appear on report cards
// ─────────────────────────────────────────

/**
 * getReportExamLevels – returns object { A1:bool, BOT:bool, MOT:bool, EOT:bool }
 */
function getReportExamLevels() {
  const sh   = getSheet(SHEETS.CONFIG);
  const data = sh.getDataRange().getValues();
  const defaults = { A1: true, BOT: true, MOT: true, EOT: true };
  for (let i = 1; i < data.length; i++) {
    if (data[i][0] === 'reportExamLevels') {
      try { return Object.assign(defaults, JSON.parse(data[i][1])); } catch(e) {}
    }
  }
  return defaults;
}

/**
 * saveReportExamLevels – saves { A1:bool, BOT:bool, MOT:bool, EOT:bool }
 */
function saveReportExamLevels(levels) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(30000);
    const sh   = getSheet(SHEETS.CONFIG);
    const data = sh.getDataRange().getValues();
    for (let i = 1; i < data.length; i++) {
      if (data[i][0] === 'reportExamLevels') {
        sh.getRange(i + 1, 2).setValue(JSON.stringify(levels));
        return { success: true };
      }
    }
    sh.appendRow(['reportExamLevels', JSON.stringify(levels)]);
    return { success: true };
  } catch (e) {
    return { success: false, message: 'Save failed: ' + e.message };
  } finally {
    lock.releaseLock();
  }
}

/**
 * getMarkRanges – returns the allowed min/max for each exam level.
 * Structure: { A1:{min,max,decimals,enabled}, BOT:{...}, MOT:{...}, EOT:{...} }
 */
function getMarkRanges() {
  const sh   = getSheet(SHEETS.CONFIG);
  const data = sh.getDataRange().getValues();
  const defaults = {
    A1:  { min:0, max:20,  decimals:false, enabled:true, label:'A1',  desc:'Continuous Assessment' },
    BOT: { min:0, max:100, decimals:false, enabled:true, label:'BOT', desc:'Beginning of Term' },
    MOT: { min:0, max:100, decimals:false, enabled:true, label:'MOT', desc:'Middle of Term' },
    EOT: { min:0, max:100, decimals:false, enabled:true, label:'EOT', desc:'End of Term' },
  };
  for (let i = 1; i < data.length; i++) {
    if (data[i][0] === 'markRanges') {
      try { return Object.assign(defaults, JSON.parse(data[i][1])); } catch(e) {}
    }
  }
  return defaults;
}

/**
 * saveMarkRanges – persists the mark range config object to SystemConfig sheet.
 */
function saveMarkRanges(ranges) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(30000);
    // Server-side validation before persisting
    const levels = ['A1','BOT','MOT','EOT'];
    for (const lv of levels) {
      if (!ranges[lv]) continue;
      if (ranges[lv].max <= ranges[lv].min) {
        return { success: false, message: lv + ': max must be greater than min' };
      }
    }
    const sh   = getSheet(SHEETS.CONFIG);
    const data = sh.getDataRange().getValues();
    for (let i = 1; i < data.length; i++) {
      if (data[i][0] === 'markRanges') {
        sh.getRange(i + 1, 2).setValue(JSON.stringify(ranges));
        return { success: true };
      }
    }
    sh.appendRow(['markRanges', JSON.stringify(ranges)]);
    return { success: true };
  } catch (e) {
    return { success: false, message: 'Save failed: ' + e.message };
  } finally {
    lock.releaseLock();
  }
}


// ─────────────────────────────────────────
//  TEACHER & HEAD TEACHER COMMENTS CONFIG
// ─────────────────────────────────────────

/**
 * getTeacherComments – returns performance-based comments for class & head teachers
 * Structure: [
 *   { key: 'Exceptional', min: 80, max: 100, classTeacher: '...', headTeacher: '...' },
 *   { key: 'Outstanding', min: 70, max: 79, classTeacher: '...', headTeacher: '...' },
 *   { key: 'Satisfactory', min: 60, max: 69, classTeacher: '...', headTeacher: '...' },
 *   { key: 'Basic', min: 50, max: 59, classTeacher: '...', headTeacher: '...' },
 *   { key: 'Elementary', min: 0, max: 49, classTeacher: '...', headTeacher: '...' }
 * ]
 */
function getTeacherComments() {
  const sh   = getSheet(SHEETS.CONFIG);
  const data = sh.getDataRange().getValues();
  const defaults = [
    { key: 'Exceptional', min: 80, max: 100, classTeacher: 'Outstanding performance! Keep up this excellent work.', headTeacher: 'Exceptional achievement. Well done!' },
    { key: 'Outstanding', min: 70, max: 79, classTeacher: 'Very good performance. Continue to maintain high standards.', headTeacher: 'Excellent work. Maintain this momentum.' },
    { key: 'Satisfactory', min: 60, max: 69, classTeacher: 'Good work. You can do better with more effort.', headTeacher: 'Satisfactory performance. More effort needed.' },
    { key: 'Basic', min: 50, max: 59, classTeacher: 'Fair performance. Focus and study harder.', headTeacher: 'Basic performance. Needs improvement.' },
    { key: 'Elementary', min: 0, max: 49, classTeacher: 'Hard work needed. Seek help from teachers immediately.', headTeacher: 'Significant improvement required. Consult with teachers.' }
  ];

  const normalize = comments => {
    if (!comments) return defaults;
    if (Array.isArray(comments)) {
      return defaults.map(def => Object.assign({}, def, comments.find(c => c.key === def.key) || {}));
    }
    if (typeof comments === 'object') {
      return defaults.map(def => ({
        key: def.key,
        min: def.min,
        max: def.max,
        classTeacher: (comments[def.key] && comments[def.key].classTeacher) || def.classTeacher,
        headTeacher: (comments[def.key] && comments[def.key].headTeacher) || def.headTeacher
      }));
    }
    return defaults;
  };

  for (let i = 1; i < data.length; i++) {
    if (data[i][0] === 'teacherComments') {
      try {
        const saved = JSON.parse(data[i][1]);
        return normalize(saved);
      } catch (e) {
        return defaults;
      }
    }
  }
  return defaults;
}

/**
 * saveTeacherComments – persists teacher comments config to SystemConfig sheet
 */
function saveTeacherComments(comments) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(30000);
    const sh   = getSheet(SHEETS.CONFIG);
    const data = sh.getDataRange().getValues();
    for (let i = 1; i < data.length; i++) {
      if (data[i][0] === 'teacherComments') {
        sh.getRange(i + 1, 2).setValue(JSON.stringify(comments));
        return { success: true };
      }
    }
    sh.appendRow(['teacherComments', JSON.stringify(comments)]);
    return { success: true };
  } catch (e) {
    return { success: false, message: 'Save failed: ' + e.message };
  } finally {
    lock.releaseLock();
  }
}

// ─────────────────────────────────────────
//  BACKUP UTILITY
// ─────────────────────────────────────────

function backupSpreadsheet() {
  const ss   = SpreadsheetApp.getActiveSpreadsheet();
  const copy = ss.copy('School Manager Backup – ' + new Date().toLocaleDateString());
  return { success: true, url: copy.getUrl() };
}

// ─────────────────────────────────────────
//  SHARED UTILITY HELPERS
// ─────────────────────────────────────────

function getSheet(name) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sh = ss.getSheetByName(name);
  if (!sh) throw new Error('Sheet "' + name + '" not found. Run setupSpreadsheet() first.');
  return sh;
}

function sheetToObjects(sh, keys) {
  const data = sh.getDataRange().getValues();
  return data.slice(1).map(row => {
    const obj = {};
    keys.forEach((k, i) => { obj[k] = (row[i] !== undefined && row[i] !== null) ? row[i] : ''; });
    return obj;
  });
}

function deleteRowWhere(sheetName, colIndex, value) {
  const sh   = getSheet(sheetName);
  const data = sh.getDataRange().getValues();
  const rows = [];
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][colIndex]) === String(value)) rows.push(i + 1);
  }
  rows.reverse().forEach(r => sh.deleteRow(r));
}

function generateId(prefix) {
  return (prefix || 'id') + '_' + Date.now() + '_' + Math.floor(Math.random() * 9999);
}

// ─────────────────────────────────────────
//  BULK MARKS ENTRY FUNCTIONS
// ─────────────────────────────────────────

/**
 * generateBulkMarksTemplate – creates CSV template for bulk marks entry
 * Returns CSV content with learner names and empty marks columns
 */
function generateBulkMarksTemplate(className, stream, subjectName, year, term, examLevel) {
  try {
    const sh = ensureMarksSheet(className, subjectName);
    const data = sh.getDataRange().getValues();
    const header = data[0] || ['LearnerID','Name','Class','Stream','Year','Term','ExamLevel','A1Score','ExamScore','Total'];
    const rows = [header];
    const existingRows = {};

    for (let i = 1; i < data.length; i++) {
      const row = data[i];
      if (String(row[3]) === String(stream) && String(row[4]) === String(year) && String(row[5]) === String(term) && String(row[6]) === String(examLevel)) {
        existingRows[String(row[0])] = row;
      }
    }

    const learners = getSubjectEnrolledLearners(className, stream, subjectName);
    if (!learners || learners.length === 0) {
      // No enrollment list available; return existing rows with headers only.
      Object.keys(existingRows).forEach(id => rows.push(existingRows[id]));
      const csv = rows.map(r => r.map(cell => String(cell).replace(/"/g, '""')).map(cell => (cell || '').toString().includes(',') ? `"${cell}"` : cell).join(',')).join('\n');
      return { success: true, csv: csv };
    }

    learners.forEach(learner => {
      const existing = existingRows[learner.id];
      if (existing) {
        rows.push(existing);
      } else {
        rows.push([learner.id, learner.name, className, stream, year, term, examLevel, '', '', '']);
      }
    });

    const csv = rows.map(r => r.map(cell => {
      const value = cell === undefined || cell === null ? '' : String(cell);
      return value.includes(',') || value.includes('"') ? `"${value.replace(/"/g, '""')}"` : value;
    }).join(',')).join('\n');

    return { success: true, csv: csv };
  } catch (e) {
    return { success: false, message: 'Failed to generate template: ' + e.message };
  }
}

/**
 * processBulkMarksUpload – processes uploaded CSV file with bulk marks
 * Validates and saves marks to the database
 */
function processBulkMarksUpload(className, stream, subjectName, year, term, examLevel, csvContent) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(30000);

    if (!csvContent || csvContent.trim() === '') {
      return { success: false, message: 'No CSV content provided.' };
    }

    // Parse CSV content
    const lines = csvContent.split('\n').filter(line => line.trim() !== '');
    if (lines.length < 2) {
      return { success: false, message: 'CSV file must contain at least a header row and one data row.' };
    }

    // Parse header and determine field positions
    const header = parseCSVLine(lines[0]).map(h => h.trim().toLowerCase());
    if (header.length < 2 || header[0] !== 'learnerid' || header[1] !== 'name') {
      return { success: false, message: 'Invalid CSV format. Expected header starting with LearnerID, Name.' };
    }

    const idx = {
      learnerId: header.indexOf('learnerid'),
      name: header.indexOf('name'),
      a1: header.indexOf('a1') !== -1 ? header.indexOf('a1') : header.indexOf('a1score'),
      exam: header.indexOf('exam') !== -1 ? header.indexOf('exam') : header.indexOf('examscore'),
      total: header.indexOf('total')
    };
    if (idx.learnerId === -1 || idx.name === -1 || idx.a1 === -1 || idx.exam === -1 || idx.total === -1) {
      return { success: false, message: 'Invalid CSV header. Required columns: LearnerID, Name, A1/A1Score, Exam/ExamScore, Total' };
    }

    const marksArray = [];
    const errors = [];
    const processedLearners = new Set();

    // Process each data row
    for (let i = 1; i < lines.length; i++) {
      const line = lines[i].trim();
      if (!line) continue;

      // Simple CSV parsing (handles quoted fields with commas)
      const fields = parseCSVLine(line);
      if (fields.length <= Math.max(idx.learnerId, idx.name, idx.a1, idx.exam, idx.total)) {
        errors.push(`Row ${i + 1}: Invalid number of columns`);
        continue;
      }

      const learnerId = (fields[idx.learnerId] || '').trim();
      const learnerName = (fields[idx.name] || '').trim();
      const a1Str = (fields[idx.a1] || '').trim();
      const examStr = (fields[idx.exam] || '').trim();
      const totalStr = (fields[idx.total] || '').trim();

      // Validate learner ID
      if (!learnerId) {
        errors.push(`Row ${i + 1}: Missing learner ID`);
        continue;
      }

      // Check for duplicate learner IDs
      if (processedLearners.has(learnerId)) {
        errors.push(`Row ${i + 1}: Duplicate learner ID ${learnerId}`);
        continue;
      }
      processedLearners.add(learnerId);

      // Parse marks
      const a1 = a1Str ? parseFloat(a1Str) : null;
      const exam = examStr ? parseFloat(examStr) : null;
      const total = totalStr ? parseFloat(totalStr) : null;

      // Validate marks
      if (a1 !== null && (isNaN(a1) || a1 < 0 || a1 > 100)) {
        errors.push(`Row ${i + 1}: Invalid A1 mark (${a1Str}) - must be a number between 0 and 100`);
        continue;
      }
      if (exam !== null && (isNaN(exam) || exam < 0 || exam > 100)) {
        errors.push(`Row ${i + 1}: Invalid Exam mark (${examStr}) - must be a number between 0 and 100`);
        continue;
      }
      if (total !== null && (isNaN(total) || total < 0 || total > 100)) {
        errors.push(`Row ${i + 1}: Invalid Total mark (${totalStr}) - must be a number between 0 and 100`);
        continue;
      }

      // Calculate total if not provided but both A1 and Exam are present
      let calculatedTotal = total;
      if (calculatedTotal === null && a1 !== null && exam !== null) {
        calculatedTotal = a1 + exam;
        if (calculatedTotal > 100) calculatedTotal = 100; // Cap at 100
      }

      marksArray.push({
        learnerId: learnerId,
        name: learnerName,
        a1: a1 || 0,
        exam: exam || 0,
        total: calculatedTotal || 0
      });
    }

    if (errors.length > 0) {
      return {
        success: false,
        message: `Validation errors found:\n${errors.join('\n')}`,
        errors: errors
      };
    }

    if (marksArray.length === 0) {
      return { success: false, message: 'No valid marks found to save.' };
    }

    // Save marks by overwriting matching rows for this stream/year/term/exam
    const result = saveMarksOverwrite(className, subjectName, stream, year, term, examLevel, marksArray);

    if (result.success) {
      // Log the bulk upload
      addLog('system', 'System', 'Bulk Marks Upload', `Uploaded ${marksArray.length} marks for ${className} ${stream} ${subjectName} (${year} Term ${term})`);

      return {
        success: true,
        message: `Successfully uploaded ${marksArray.length} marks.`,
        count: marksArray.length
      };
    } else {
      return result;
    }

  } catch (e) {
    return { success: false, message: 'Upload failed: ' + e.message };
  } finally {
    lock.releaseLock();
  }
}

/**
 * parseCSVLine – simple CSV line parser that handles quoted fields
 */
function parseCSVLine(line) {
  const fields = [];
  let current = '';
  let inQuotes = false;

  for (let i = 0; i < line.length; i++) {
    const char = line[i];

    if (char === '"') {
      if (inQuotes && line[i + 1] === '"') {
        // Escaped quote
        current += '"';
        i++; // Skip next quote
      } else {
        // Toggle quote state
        inQuotes = !inQuotes;
      }
    } else if (char === ',' && !inQuotes) {
      // Field separator
      fields.push(current);
      current = '';
    } else {
      current += char;
    }
  }

  // Add the last field
  fields.push(current);

  return fields;
}
