/**
 * DEPLOYMENT
 * Deploy as Web app  ·  Execute as: Me  ·  Who has access: Anyone
 * Spreadsheet ID: 1o6_Pnf5ofgE1Zm9F3DAahFcIJgw6tHp1DMKfv6ROXhQ
 * Authorize once on first run.
 */

var SPREADSHEET_ID = '1o6_Pnf5ofgE1Zm9F3DAahFcIJgw6tHp1DMKfv6ROXhQ';
var PASS_THRESHOLD = 33;

function doGet() {
  return HtmlService.createTemplateFromFile('Index')
    .evaluate()
    .setTitle('Student SGPA Collector')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

function getSS() {
  return SpreadsheetApp.openById(SPREADSHEET_ID);
}

function getOrCreateSheet(name, headers) {
  var ss = getSS();
  var sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    sh.getRange(1, 1, 1, headers.length).setValues([headers]);
    return sh;
  }
  if (sh.getLastRow() === 0) {
    sh.getRange(1, 1, 1, headers.length).setValues([headers]);
  }
  return sh;
}

function readObjects(sheetName) {
  var ss = getSS();
  var sh = ss.getSheetByName(sheetName);
  if (!sh || sh.getLastRow() < 2) return [];
  var values = sh.getDataRange().getValues();
  var headers = values[0].map(function (h) { return String(h).trim(); });
  var out = [];
  for (var i = 1; i < values.length; i++) {
    var row = values[i];
    var obj = {};
    for (var j = 0; j < headers.length; j++) {
      obj[headers[j]] = row[j];
    }
    obj.__rowIndex = i + 1;
    out.push(obj);
  }
  return out;
}

function headerMap(sh) {
  var headers = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0];
  var map = {};
  for (var i = 0; i < headers.length; i++) {
    map[String(headers[i]).trim()] = i + 1;
  }
  return map;
}

function normalizeEnroll(v) {
  return String(v == null ? '' : v).trim().toUpperCase();
}

function validateStudentLogin(enrollment, password) {
  var enroll = normalizeEnroll(enrollment);
  var pass = String(password == null ? '' : password).trim();
  var users = readObjects('Users');
  var matched = null;
  for (var i = 0; i < users.length; i++) {
    var e = normalizeEnroll(users[i]['EnrollmentNo']);
    if (e === enroll) { matched = users[i]; break; }
  }
  if (!matched) {
    return { success: false, message: 'Enrollment number not found.' };
  }
  var storedPass = String(matched['Password'] == null ? '' : matched['Password']).trim();
  if (storedPass !== pass) {
    return { success: false, message: 'Incorrect password.' };
  }
  var name = getStudentName(enroll);
  logActivity(enroll, 'LOGIN', 'Student login successful');
  return { success: true, enrollment: enroll, name: name };
}

function validateAdminLogin(username, password) {
  var u = String(username == null ? '' : username).trim();
  var p = String(password == null ? '' : password).trim();
  if (u === 'Admin' && p === 'Admin123') {
    logActivity('ADMIN', 'LOGIN', 'Admin login successful');
    return { success: true };
  }
  return { success: false, message: 'Invalid admin credentials.' };
}

function getStudentName(enrollment) {
  var enroll = normalizeEnroll(enrollment);
  var students = readObjects('Students');
  for (var i = 0; i < students.length; i++) {
    if (normalizeEnroll(students[i]['Enrollment No']) === enroll) {
      return String(students[i]['Student Name'] || '').trim();
    }
  }
  return '';
}

function getSubjectsBySemester(semester) {
  var sem = String(semester).trim();
  var subjects = readObjects('Subjects');
  var out = [];
  for (var i = 0; i < subjects.length; i++) {
    if (String(subjects[i]['Semester']).trim() === sem) {
      out.push({
        code: String(subjects[i]['SubjectCode'] || '').trim(),
        name: String(subjects[i]['SubjectName'] || '').trim()
      });
    }
  }
  return out;
}

function generateId(prefix) {
  return prefix + '_' + Math.floor(Math.random() * 900000 + 100000);
}

function computeAcademicHealth(cgpaArray) {
  var vals = [];
  for (var i = 0; i < cgpaArray.length; i++) {
    var v = cgpaArray[i];
    if (v !== '' && v !== null && v !== undefined && !isNaN(parseFloat(v))) {
      vals.push(parseFloat(v));
    }
  }
  if (vals.length === 0) return { avg: null, health: 'AVERAGE' };
  var sum = 0;
  for (var k = 0; k < vals.length; k++) sum += vals[k];
  var avg = sum / vals.length;
  var health;
  if (avg >= 8.5) health = 'OUTSTANDING';
  else if (avg >= 7) health = 'GOOD';
  else if (avg >= 5.5) health = 'AVERAGE';
  else health = 'POOR';
  return { avg: avg, health: health };
}

function submitResult(payload) {
  var enroll = normalizeEnroll(payload.enrollment);
  var name = String(payload.name || '').trim();
  var session = String(payload.session || '').trim();
  var currentSem = String(payload.currentSemester || '').trim();
  var cgpa = payload.cgpa || [];
  var resultStatus = payload.resultStatus === 'ATKT' ? 'ATKT/REPEATER' : 'PASS';
  var atktList = payload.atkt || [];
  var now = new Date();

  var approvalStatus = (resultStatus === 'PASS') ? 'PASS' : 'PENDING';

  var resultsSheet = getOrCreateSheet('Results',
    ['ResultID', 'EnrollmentNo', 'StudentName', 'Semester', 'Session', 'ResultStatus', 'ApprovalStatus', 'SubmittedOn']);
  resultsSheet.appendRow([
    generateId('RESULT'), enroll, name, currentSem, session, resultStatus, approvalStatus, now
  ]);

  var atktSheet = getOrCreateSheet('ATKT',
    ['ATKTID', 'Enrollment', 'StudentName', 'Semester', 'SubjectCode', 'SubjectName',
      'OriginalMarks', 'AttemptCount', 'Attempt1Marks', 'Attempt2Marks', 'Attempt3Marks', 'Session', 'FinalStatus']);
  var activeAtkt = 0;
  var totalAtkt = 0;
  if (resultStatus === 'ATKT/REPEATER') {
    for (var a = 0; a < atktList.length; a++) {
      var item = atktList[a];
      var attempts = parseInt(item.attempts, 10) || 1;
      var m1 = (item.attempt1 === '' || item.attempt1 == null) ? '' : parseFloat(item.attempt1);
      var m2 = attempts >= 2 ? ((item.attempt2 === '' || item.attempt2 == null) ? '' : parseFloat(item.attempt2)) : '';
      var m3 = attempts >= 3 ? ((item.attempt3 === '' || item.attempt3 == null) ? '' : parseFloat(item.attempt3)) : '';
      var orig = (item.original === '' || item.original == null) ? '' : parseFloat(item.original);

      var allFilled = true;
      if (m1 === '') allFilled = false;
      if (attempts >= 2 && m2 === '') allFilled = false;
      if (attempts >= 3 && m3 === '') allFilled = false;

      var finalStatus = allFilled ? 'CLEARED' : 'ATKT';

      atktSheet.appendRow([
        generateId('ATKT'), enroll, name, item.semester, item.subjectCode, item.subjectName,
        orig, attempts, m1, m2, m3, session, finalStatus
      ]);
      totalAtkt++;
      if (!allFilled) activeAtkt++;
    }
  }

  var healthInfo = computeAcademicHealth(cgpa);
  var currentStatus = resultStatus === 'PASS' ? 'PASS' : 'ATKT/REPEATER';

  upsertAcademicStatus(enroll, name, cgpa, activeAtkt, totalAtkt, currentStatus, healthInfo.health);
  refreshDashboard();
  logActivity(enroll, 'SUBMIT', 'Result submitted · sem=' + currentSem + ' · status=' + currentStatus + ' · ATKT=' + totalAtkt);

  return {
    success: true,
    enrollment: enroll,
    name: name,
    session: session,
    currentSemester: currentSem,
    cgpa: cgpa,
    resultStatus: currentStatus,
    activeATKT: activeAtkt,
    totalATKT: totalAtkt,
    academicHealth: healthInfo.health
  };
}
function upsertAcademicStatus(enroll, name, cgpa, activeAtkt, totalAtkt, currentStatus, health) {
  var sh = getOrCreateSheet('AcademicStatus',
    ['EnrollmentNo', 'StudentName', 'Sem1CGPA', 'Sem2CGPA', 'Sem3CGPA', 'Sem4CGPA', 'Sem5CGPA', 'Sem6CGPA',
      'TotalATKT', 'ActiveATKT', 'CurrentStatus', 'AcademicHealth']);
  var values = sh.getDataRange().getValues();
  var headers = values[0].map(function (h) { return String(h).trim(); });

  function findCol() {
    for (var a = 0; a < arguments.length; a++) {
      var idx = headers.indexOf(arguments[a]);
      if (idx !== -1) return idx;
    }
    return -1;
  }

  var cEnroll = findCol('EnrollmentNo');
  if (cEnroll === -1) cEnroll = 0;
  var cName = findCol('StudentName');
  var semCols = [];
  for (var s = 1; s <= 6; s++) {
    semCols.push(findCol('Sem' + s + 'CGPA', 'Sem' + s + 'SGPA'));
  }
  var cTotal = findCol('TotalATKT');
  var cActive = findCol('ActiveATKT');
  var cStatus = findCol('CurrentStatus');
  var cHealth = findCol('AcademicHealth');

  var targetRow = -1;
  for (var i = 1; i < values.length; i++) {
    if (normalizeEnroll(values[i][cEnroll]) === enroll) { targetRow = i + 1; break; }
  }

  var width = headers.length;
  var row = (targetRow === -1) ? new Array(width).fill('') : values[targetRow - 1].slice();
  while (row.length < width) row.push('');

  function cell(v) { return (v === '' || v === null || v === undefined) ? '' : v; }

  row[cEnroll] = enroll;
  if (cName !== -1) row[cName] = name;
  for (var k = 0; k < 6; k++) {
    if (semCols[k] !== -1) row[semCols[k]] = cell(cgpa[k]);
  }
  if (cTotal !== -1) row[cTotal] = totalAtkt;
  if (cActive !== -1) row[cActive] = activeAtkt;
  if (cStatus !== -1) row[cStatus] = currentStatus;
  if (cHealth !== -1) row[cHealth] = health;

  if (targetRow === -1) {
    sh.appendRow(row);
  } else {
    sh.getRange(targetRow, 1, 1, width).setValues([row]);
  }
}

function getStudentProfile(enrollment) {
  var enroll = normalizeEnroll(enrollment);
  var ss = getSS();
  var sh = ss.getSheetByName('AcademicStatus');
  if (!sh || sh.getLastRow() < 2) {
    return { success: false, message: 'No submission found for ' + enroll };
  }
  var values = sh.getDataRange().getValues();
  var headers = values[0].map(function (h) { return String(h).trim(); });
  function colIndex(name) { return headers.indexOf(name); }
  function colIndexAny() {
    for (var a = 0; a < arguments.length; a++) {
      var idx = headers.indexOf(arguments[a]);
      if (idx !== -1) return idx;
    }
    return -1;
  }
  var eCol = colIndex('EnrollmentNo');
  if (eCol === -1) eCol = 0;

  var found = null;
  for (var i = 1; i < values.length; i++) {
    if (normalizeEnroll(values[i][eCol]) === enroll) { found = values[i]; break; }
  }
  if (!found) {
    return { success: false, message: 'No submission found for ' + enroll };
  }

  function val(name) {
    var idx = colIndex(name);
    return idx === -1 ? '' : found[idx];
  }
  function cgpaVal(semNum) {
    var idx = colIndexAny('Sem' + semNum + 'CGPA', 'Sem' + semNum + 'SGPA');
    if (idx === -1) return '';
    var v = found[idx];
    return (v === '' || v === null || v === undefined) ? '' : v;
  }

  var name = String(val('StudentName') || '').trim() || getStudentName(enroll);
  var cgpa = [cgpaVal(1), cgpaVal(2), cgpaVal(3), cgpaVal(4), cgpaVal(5), cgpaVal(6)];
  var healthInfo = computeAcademicHealth(cgpa);
  var activeAtkt = parseInt(val('ActiveATKT'), 10) || 0;
  var totalAtkt = parseInt(val('TotalATKT'), 10) || 0;
  var health = String(val('AcademicHealth') || healthInfo.health || 'AVERAGE');
  var status = String(val('CurrentStatus') || '');

  var profile = readObjects('Results');
  var session = '';
  var currentSem = '';
  for (var r = profile.length - 1; r >= 0; r--) {
    if (normalizeEnroll(profile[r]['EnrollmentNo']) === enroll) {
      session = String(profile[r]['Session'] || '');
      currentSem = String(profile[r]['Semester'] || '');
      break;
    }
  }

  var recs = buildRecommendations(health, activeAtkt);
  var dangerZone = (health === 'POOR') || (activeAtkt >= 3);

  return {
    success: true,
    enrollment: enroll,
    name: name,
    cgpa: cgpa,
    avgCGPA: healthInfo.avg,
    currentStatus: status,
    session: session,
    currentSemester: currentSem,
    activeATKT: activeAtkt,
    totalATKT: totalAtkt,
    academicHealth: health,
    dangerZone: dangerZone,
    recommendations: recs
  };
}
function buildRecommendations(health, activeAtkt) {
  var recs = [];
  if (activeAtkt >= 3 || health === 'POOR') {
    recs.push('Recommend mentoring + a structured ATKT clearance plan.');
  }
  if (health === 'OUTSTANDING') {
    recs.push('Eligible for honours / scholarship consideration.');
  } else if (health === 'GOOD') {
    recs.push('On track — maintain consistency.');
  } else if (health === 'AVERAGE') {
    recs.push('Focus on weaker subjects to improve CGPA.');
  }
  if (activeAtkt > 0 && activeAtkt < 3) {
    recs.push('Clear pending ATKT (' + activeAtkt + ' active) before the next semester.');
  }
  if (recs.length === 0) recs.push('Maintain current academic trajectory.');
  return recs;
}

function getSubmissionProgress() {
  var students = readObjects('Students');
  var total = students.length;
  var status = readObjects('AcademicStatus');
  var seen = {};
  for (var i = 0; i < status.length; i++) {
    var e = normalizeEnroll(status[i]['EnrollmentNo']);
    if (e) seen[e] = true;
  }
  var submitted = 0;
  for (var k in seen) { if (seen.hasOwnProperty(k)) submitted++; }
  var pct = total > 0 ? Math.round((submitted / total) * 100) : 0;
  return { submitted: submitted, total: total, percent: pct };
}

function getClassToppers() {
  var rows = readObjects('AcademicStatus');
  var list = [];
  for (var i = 0; i < rows.length; i++) {
    var enroll = normalizeEnroll(rows[i]['EnrollmentNo']);
    if (!enroll) continue;
    var cgpa = [
      rows[i]['Sem1CGPA'], rows[i]['Sem2CGPA'], rows[i]['Sem3CGPA'],
      rows[i]['Sem4CGPA'], rows[i]['Sem5CGPA'], rows[i]['Sem6CGPA']
    ];
    var info = computeAcademicHealth(cgpa);
    if (info.avg === null) continue;
    list.push({ enrollment: enroll, name: getStudentName(enroll), avg: info.avg });
  }
  list.sort(function (a, b) { return b.avg - a.avg; });
  return list.slice(0, 5);
}

function refreshDashboard() {
  var sh = getOrCreateSheet('Dashboard', ['Metric', 'Value']);
  var students = readObjects('Students');
  var status = readObjects('AcademicStatus');
  var totalStudents = students.length;
  var submitted = status.length;
  var passCount = 0, atktCount = 0, totalActiveAtkt = 0;
  var healthBands = { POOR: 0, AVERAGE: 0, GOOD: 0, OUTSTANDING: 0 };
  for (var i = 0; i < status.length; i++) {
    var cs = String(status[i]['CurrentStatus'] || '');
    if (cs === 'PASS') passCount++;
    else if (cs.indexOf('ATKT') !== -1) atktCount++;
    totalActiveAtkt += parseInt(status[i]['ActiveATKT'], 10) || 0;
    var h = String(status[i]['AcademicHealth'] || '').toUpperCase();
    if (healthBands.hasOwnProperty(h)) healthBands[h]++;
  }
  var metrics = [
    ['Metric', 'Value'],
    ['Total Students', totalStudents],
    ['Submitted', submitted],
    ['Pending', totalStudents - submitted],
    ['Pass Count', passCount],
    ['ATKT/Repeater Count', atktCount],
    ['Total Active ATKT', totalActiveAtkt],
    ['Outstanding', healthBands.OUTSTANDING],
    ['Good', healthBands.GOOD],
    ['Average', healthBands.AVERAGE],
    ['Poor', healthBands.POOR]
  ];
  sh.clearContents();
  sh.getRange(1, 1, metrics.length, 2).setValues(metrics);
}

function logActivity(enrollment, action, details) {
  try {
    var sh = getOrCreateSheet('Logs', ['DateTime', 'EnrollmentNo', 'Action', 'Details']);
    sh.appendRow([new Date(), normalizeEnroll(enrollment), action, details]);
  } catch (e) {}
}