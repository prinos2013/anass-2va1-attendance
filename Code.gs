/**
 * ASSIN NSUTA SHS - 2V/A 1 ATTENDANCE MANAGEMENT SYSTEM
 * Google Apps Script backend (HTML Service).
 *
 * IMPORTANT:
 * 1. Set Script Property INITIAL_ADMIN_PASSWORD before running initializeSystem().
 * 2. Deploy as a Web App, Execute as: Me.
 * 3. Choose an access setting appropriate for your school's Google accounts.
 * 4. All data-changing and data-reading functions verify a server-side session.
 */

const CONFIG = {
  CLASS_NAME: '2V/A 1',
  SCHOOL_NAME: 'Assin Nsuta Senior High School',
  TIME_ZONE: 'Africa/Accra', // Ghana local time (UTC+0)
  ATTENDANCE_SHEET: 'AttendanceLog',
  TEACHERS_SHEET: 'TeacherAccounts',
  AUDIT_SHEET: 'AttendanceAudit',
  SUMMARY_SHEET: 'WeeklySummary',
  HOLIDAYS_SHEET: 'SchoolHolidays',
  SESSION_SECONDS: 21600, // 6 hours; CacheService maximum
  PASSWORD_ITERATIONS: 5000
};

function doGet() {
  ensureGhanaTimezone_();
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle(CONFIG.SCHOOL_NAME + ' - ' + CONFIG.CLASS_NAME + ' Attendance')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

/**
 * Run once from the Apps Script editor after setting the
 * INITIAL_ADMIN_PASSWORD Script Property.
 * Creates sheets and the first administrator if one does not exist.
 */
function initializeSystem() {
  const props = PropertiesService.getScriptProperties();
  const initialPassword = props.getProperty('INITIAL_ADMIN_PASSWORD');
  if (!initialPassword || initialPassword.length < 12) {
    throw new Error('Set Script Property INITIAL_ADMIN_PASSWORD to a strong password of at least 12 characters, then run initializeSystem() again.');
  }

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  ensureSheet_(ss, CONFIG.ATTENDANCE_SHEET,
    ['Timestamp', 'Class Name', 'Week', 'Date', 'Student Name', 'Status']);
  ensureSheet_(ss, CONFIG.TEACHERS_SHEET,
    ['Username', 'Salt', 'Password Hash', 'Role', 'Active', 'Must Change Password', 'Created At']);
  ensureSheet_(ss, CONFIG.AUDIT_SHEET,
    ['Timestamp', 'Username', 'Class Name', 'Date', 'Student Name', 'Old Status', 'New Status', 'Action']);
  ensureSheet_(ss, CONFIG.SUMMARY_SHEET,
    ['Student Name', 'Total Present', 'Total Absent', 'Total Late', 'Attendance Rate']);

  const teacherSheet = ss.getSheetByName(CONFIG.TEACHERS_SHEET);
  const rows = teacherSheet.getDataRange().getValues();
  const adminExists = rows.slice(1).some(r =>
    String(r[0]).toLowerCase() === 'admin' && String(r[3]).toLowerCase() === 'admin'
  );

  if (!adminExists) {
    const salt = Utilities.getUuid();
    teacherSheet.appendRow([
      'admin', salt, hashPassword_(initialPassword, salt),
      'admin', true, true, new Date()
    ]);
  }

  return 'System initialized. Sign in as admin using the temporary password stored in Script Properties. You will be required to change it.';
}

/**
 * Keep spreadsheet timestamps aligned with Ghana local time.
 * This changes the spreadsheet display timezone, not the saved attendance dates.
 */
function ensureGhanaTimezone_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) return;
  if (ss.getSpreadsheetTimeZone() !== CONFIG.TIME_ZONE) {
    ss.setSpreadsheetTimeZone(CONFIG.TIME_ZONE);
  }

  // Display audit timestamps clearly in Ghana local date and time.
  [CONFIG.ATTENDANCE_SHEET, CONFIG.AUDIT_SHEET].forEach(function(sheetName) {
    const sh = ss.getSheetByName(sheetName);
    if (sh) sh.getRange('A:A').setNumberFormat('dd/MM/yyyy HH:mm:ss');
  });
}

function ensureSheet_(ss, name, headers) {
  let sh = ss.getSheetByName(name);
  if (!sh) sh = ss.insertSheet(name);
  if (sh.getLastRow() === 0) sh.appendRow(headers);
  return sh;
}

/* ------------------------- AUTHENTICATION ------------------------- */

function login(username, password) {
  username = cleanUsername_(username);
  password = String(password || '');
  if (!username || !password) throw new Error('Enter your username and password.');

  const sh = SpreadsheetApp.getActive().getSheetByName(CONFIG.TEACHERS_SHEET);
  if (!sh || sh.getLastRow() < 2) throw new Error('The system has not been initialized. Contact the administrator.');

  const values = sh.getDataRange().getValues();
  const rowIndex = values.findIndex((r, i) => i > 0 && cleanUsername_(r[0]) === username);
  if (rowIndex < 1) throw new Error('Invalid username or password.');

  const row = values[rowIndex];
  if (row[4] !== true) throw new Error('This account is inactive. Contact the administrator.');
  const expected = String(row[2]);
  const actual = hashPassword_(password, String(row[1]));
  if (!constantTimeEqual_(expected, actual)) throw new Error('Invalid username or password.');

  const token = Utilities.getUuid() + Utilities.getUuid();
  const session = {
    username: String(row[0]),
    role: String(row[3]),
    mustChangePassword: row[5] === true
  };
  CacheService.getScriptCache().put('session_' + token, JSON.stringify(session), CONFIG.SESSION_SECONDS);

  return {
    token: token,
    username: session.username,
    role: session.role,
    mustChangePassword: session.mustChangePassword,
    expiresInSeconds: CONFIG.SESSION_SECONDS
  };
}

function logout(token) {
  if (token) CacheService.getScriptCache().remove('session_' + String(token));
  return { success: true };
}

function changeOwnPassword(token, currentPassword, newPassword) {
  const session = requireSession_(token);
  currentPassword = String(currentPassword || '');
  newPassword = String(newPassword || '');
  validateNewPassword_(newPassword);

  const sh = SpreadsheetApp.getActive().getSheetByName(CONFIG.TEACHERS_SHEET);
  const values = sh.getDataRange().getValues();
  const idx = values.findIndex((r, i) => i > 0 && cleanUsername_(r[0]) === cleanUsername_(session.username));
  if (idx < 1) throw new Error('Account not found.');
  const row = values[idx];
  if (!constantTimeEqual_(String(row[2]), hashPassword_(currentPassword, String(row[1])))) {
    throw new Error('Current password is incorrect.');
  }

  const salt = Utilities.getUuid();
  sh.getRange(idx + 1, 2, 1, 5).setValues([[
    salt, hashPassword_(newPassword, salt), row[3], row[4], false
  ]]);
  const updated = Object.assign({}, session, { mustChangePassword: false });
  CacheService.getScriptCache().put('session_' + token, JSON.stringify(updated), CONFIG.SESSION_SECONDS);
  return { success: true, message: 'Password changed successfully.' };
}

function requireSession_(token) {
  if (!token) throw new Error('Your session has expired. Please sign in again.');
  const raw = CacheService.getScriptCache().get('session_' + String(token));
  if (!raw) throw new Error('Your session has expired. Please sign in again.');
  const session = JSON.parse(raw);
  // Refresh the session expiry after activity.
  CacheService.getScriptCache().put('session_' + String(token), raw, CONFIG.SESSION_SECONDS);
  return session;
}

function requireAdmin_(token) {
  const session = requireSession_(token);
  if (session.role !== 'admin') throw new Error('Administrator permission is required.');
  return session;
}

function hashPassword_(password, salt) {
  const pepper = PropertiesService.getScriptProperties().getProperty('PASSWORD_PEPPER') || '';
  let value = salt + '|' + password + '|' + pepper;
  for (let i = 0; i < CONFIG.PASSWORD_ITERATIONS; i++) {
    const bytes = Utilities.computeDigest(
      Utilities.DigestAlgorithm.SHA_256,
      value,
      Utilities.Charset.UTF_8
    );
    value = Utilities.base64EncodeWebSafe(bytes);
  }
  return value;
}

function constantTimeEqual_(a, b) {
  if (a.length !== b.length) return false;
  let diff = 0;
  for (let i = 0; i < a.length; i++) diff |= a.charCodeAt(i) ^ b.charCodeAt(i);
  return diff === 0;
}

function cleanUsername_(value) {
  return String(value || '').trim().toLowerCase().replace(/[^a-z0-9._-]/g, '');
}

function validateNewPassword_(password) {
  if (password.length < 12) throw new Error('Use a password with at least 12 characters.');
  if (password.length > 200) throw new Error('Password is too long.');
}

/* ------------------------- TEACHER MANAGEMENT ------------------------- */

function createTeacher(token, username, temporaryPassword) {
  requireAdmin_(token);
  username = cleanUsername_(username);
  temporaryPassword = String(temporaryPassword || '');
  if (username.length < 3) throw new Error('Username must contain at least 3 valid characters.');
  validateNewPassword_(temporaryPassword);

  const sh = SpreadsheetApp.getActive().getSheetByName(CONFIG.TEACHERS_SHEET);
  const values = sh.getDataRange().getValues();
  if (values.slice(1).some(r => cleanUsername_(r[0]) === username)) {
    throw new Error('That username already exists.');
  }
  const salt = Utilities.getUuid();
  sh.appendRow([username, salt, hashPassword_(temporaryPassword, salt), 'teacher', true, true, new Date()]);
  return { success: true, message: 'Teacher account created. Give the teacher the temporary password securely; they must change it at first login.' };
}

function listTeachers(token) {
  requireAdmin_(token);
  const sh = SpreadsheetApp.getActive().getSheetByName(CONFIG.TEACHERS_SHEET);
  if (!sh || sh.getLastRow() < 2) return [];
  return sh.getDataRange().getValues().slice(1).map(r => ({
    username: String(r[0]),
    role: String(r[3]),
    active: r[4] === true,
    mustChangePassword: r[5] === true
  }));
}

function setTeacherActive(token, username, active) {
  requireAdmin_(token);
  username = cleanUsername_(username);
  if (username === 'admin') throw new Error('The primary administrator account cannot be deactivated here.');
  const sh = SpreadsheetApp.getActive().getSheetByName(CONFIG.TEACHERS_SHEET);
  const values = sh.getDataRange().getValues();
  const idx = values.findIndex((r, i) => i > 0 && cleanUsername_(r[0]) === username);
  if (idx < 1) throw new Error('Teacher account not found.');
  sh.getRange(idx + 1, 5).setValue(active === true);
  return { success: true };
}

function resetTeacherPassword(token, username, temporaryPassword) {
  requireAdmin_(token);
  username = cleanUsername_(username);
  temporaryPassword = String(temporaryPassword || '');
  validateNewPassword_(temporaryPassword);
  const sh = SpreadsheetApp.getActive().getSheetByName(CONFIG.TEACHERS_SHEET);
  const values = sh.getDataRange().getValues();
  const idx = values.findIndex((r, i) => i > 0 && cleanUsername_(r[0]) === username);
  if (idx < 1) throw new Error('Teacher account not found.');
  const salt = Utilities.getUuid();
  sh.getRange(idx + 1, 2, 1, 5).setValues([[
    salt, hashPassword_(temporaryPassword, salt), values[idx][3], values[idx][4], true
  ]]);
  return { success: true, message: 'Password reset. The teacher must change it at next login.' };
}

/* ------------------------- HOLIDAY MANAGEMENT ------------------------- */

function ensureHolidaySheet_() {
  return ensureSheet_(SpreadsheetApp.getActive(), CONFIG.HOLIDAYS_SHEET,
    ['Date', 'Holiday Name', 'Description', 'Created By', 'Created At', 'Updated By', 'Updated At']);
}

function getHolidayMap_() {
  const sh = SpreadsheetApp.getActive().getSheetByName(CONFIG.HOLIDAYS_SHEET);
  const map = {};
  if (!sh || sh.getLastRow() < 2) return map;
  sh.getRange(2, 1, sh.getLastRow() - 1, 7).getValues().forEach(r => {
    const date = normalizeDate_(r[0]);
    if (date) map[date] = {
      date: date,
      name: String(r[1] || ''),
      description: String(r[2] || ''),
      createdBy: String(r[3] || ''),
      createdAt: r[4] instanceof Date ? r[4].toISOString() : String(r[4] || ''),
      updatedBy: String(r[5] || ''),
      updatedAt: r[6] instanceof Date ? r[6].toISOString() : String(r[6] || '')
    };
  });
  return map;
}

function listHolidays(token) {
  requireSession_(token);
  const map = getHolidayMap_();
  return Object.keys(map).sort().map(date => map[date]);
}

function getHolidayForDate(token, dateValue) {
  requireSession_(token);
  const date = normalizeDate_(dateValue);
  if (!date) throw new Error('Select a valid date.');
  return getHolidayMap_()[date] || null;
}

function saveHoliday(token, payload) {
  const session = requireAdmin_(token);
  payload = payload || {};
  const date = normalizeDate_(payload.date);
  const name = String(payload.name || '').trim();
  const description = String(payload.description || '').trim();
  if (!date) throw new Error('Select a valid holiday date.');
  if (!name) throw new Error('Enter the holiday name or reason.');
  if (name.length > 120) throw new Error('Holiday name must not exceed 120 characters.');
  if (description.length > 500) throw new Error('Description must not exceed 500 characters.');

  const lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) throw new Error('The holiday register is busy. Please try again.');
  try {
    const sh = ensureHolidaySheet_();
    const last = sh.getLastRow();
    const values = last >= 2 ? sh.getRange(2, 1, last - 1, 7).getValues() : [];
    const now = new Date();
    let rowIndex = -1;
    let createdBy = session.username;
    let createdAt = now;
    values.forEach((r, i) => {
      if (normalizeDate_(r[0]) === date) {
        rowIndex = i + 2;
        createdBy = String(r[3] || session.username);
        createdAt = r[4] || now;
      }
    });
    const row = [date, name, description, createdBy, createdAt, session.username, now];
    if (rowIndex > 0) sh.getRange(rowIndex, 1, 1, 7).setValues([row]);
    else sh.appendRow(row);
    return {success:true, updated:rowIndex > 0, message:rowIndex > 0 ? 'Holiday updated successfully.' : 'Holiday recorded successfully.'};
  } finally {
    lock.releaseLock();
  }
}

function deleteHoliday(token, dateValue) {
  requireAdmin_(token);
  const date = normalizeDate_(dateValue);
  if (!date) throw new Error('Select a valid holiday date.');
  const sh = SpreadsheetApp.getActive().getSheetByName(CONFIG.HOLIDAYS_SHEET);
  if (!sh || sh.getLastRow() < 2) throw new Error('No holiday records were found.');
  const values = sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues();
  for (let i = values.length - 1; i >= 0; i--) {
    if (normalizeDate_(values[i][0]) === date) {
      sh.deleteRow(i + 2);
      return {success:true, message:'Holiday removed. Attendance records, if any, have not been deleted.'};
    }
  }
  throw new Error('That holiday could not be found.');
}

/* ------------------------- ATTENDANCE ------------------------- */

function saveAttendance(token, payload) {
  ensureGhanaTimezone_();
  const session = requireSession_(token);
  if (session.mustChangePassword) throw new Error('Change your temporary password before recording attendance.');

  payload = payload || {};
  const week = String(payload.week || '').trim();
  const date = normalizeDate_(payload.date);
  const records = payload.records;

  if (!week) throw new Error('Enter the week.');
  if (!date) throw new Error('Select a valid attendance date.');
  const holiday = getHolidayMap_()[date];
  if (holiday) throw new Error('Attendance cannot be submitted for ' + date + ' because it is registered as a holiday: ' + holiday.name + '.');
  if (!Array.isArray(records) || records.length === 0) throw new Error('There are no attendance records to save.');

  const allowed = ['Present', 'Absent', 'Late'];
  const cleaned = [];
  const seen = {};
  records.forEach(r => {
    const name = String((r && r.name) || '').trim();
    const status = String((r && r.status) || '').trim();
    if (!name) throw new Error('A student name is missing.');
    if (allowed.indexOf(status) === -1) throw new Error('Every student must be marked Present, Absent or Late.');
    const key = name.toLowerCase();
    if (seen[key]) throw new Error('Duplicate student in this submission: ' + name);
    seen[key] = true;
    cleaned.push({ name: name, status: status });
  });

  const lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) throw new Error('The attendance sheet is busy. Please try again.');
  try {
    const ss = SpreadsheetApp.getActive();
    const log = ensureSheet_(ss, CONFIG.ATTENDANCE_SHEET,
      ['Timestamp', 'Class Name', 'Week', 'Date', 'Student Name', 'Status']);
    const audit = ensureSheet_(ss, CONFIG.AUDIT_SHEET,
      ['Timestamp', 'Username', 'Class Name', 'Date', 'Student Name', 'Old Status', 'New Status', 'Action']);

    const last = log.getLastRow();
    const values = last >= 2 ? log.getRange(2, 1, last - 1, 6).getValues() : [];
    const byStudent = {};
    values.forEach((r, i) => {
      if (String(r[1]) === CONFIG.CLASS_NAME && normalizeDate_(r[3]) === date) {
        const key = String(r[4] || '').trim().toLowerCase();
        if (key) {
          if (!byStudent[key]) byStudent[key] = [];
          byStudent[key].push({ row: i + 2, status: String(r[5] || '') });
        }
      }
    });

    const now = new Date();
    let inserted = 0, updated = 0, unchanged = 0;
    const auditRows = [];
    const deleteRows = [];

    cleaned.forEach(rec => {
      const key = rec.name.toLowerCase();
      const matches = byStudent[key] || [];
      if (matches.length === 0) {
        log.appendRow([now, CONFIG.CLASS_NAME, week, date, rec.name, rec.status]);
        inserted++;
        auditRows.push([now, session.username, CONFIG.CLASS_NAME, date, rec.name, '', rec.status, 'NEW RECORD']);
      } else {
        const first = matches[0];
        const oldStatus = first.status;
        log.getRange(first.row, 1, 1, 6).setValues([[
          now, CONFIG.CLASS_NAME, week, date, rec.name, rec.status
        ]]);
        if (oldStatus !== rec.status) {
          updated++;
          auditRows.push([now, session.username, CONFIG.CLASS_NAME, date, rec.name, oldStatus, rec.status, 'STATUS UPDATED']);
        } else {
          unchanged++;
        }
        // Collapse duplicate historical rows for this same student/class/date.
        matches.slice(1).forEach(m => deleteRows.push(m.row));
      }
    });

    deleteRows.sort((a, b) => b - a).forEach(row => log.deleteRow(row));
    if (auditRows.length) {
      audit.getRange(audit.getLastRow() + 1, 1, auditRows.length, 8).setValues(auditRows);
    }
    return {
      success: true,
      inserted: inserted,
      updated: updated,
      unchanged: unchanged,
      message: 'Attendance saved. New: ' + inserted + ', updated: ' + updated + ', unchanged: ' + unchanged + '.'
    };
  } finally {
    lock.releaseLock();
  }
}

function getAttendanceForDate(token, dateValue) {
  requireSession_(token);
  const date = normalizeDate_(dateValue);
  if (!date) throw new Error('Select a valid date.');
  const sh = SpreadsheetApp.getActive().getSheetByName(CONFIG.ATTENDANCE_SHEET);
  if (!sh || sh.getLastRow() < 2) return {};
  const values = sh.getRange(2, 1, sh.getLastRow() - 1, 6).getValues();
  const result = {};
  values.forEach(r => {
    if (String(r[1]) === CONFIG.CLASS_NAME && normalizeDate_(r[3]) === date) {
      result[String(r[4]).trim()] = String(r[5]);
    }
  });
  return result;
}

function getDashboardData(token, period, roster) {
  requireSession_(token);
  const sh = SpreadsheetApp.getActive().getSheetByName(CONFIG.ATTENDANCE_SHEET);
  const values = (!sh || sh.getLastRow() < 2) ? [] :
    sh.getRange(2, 1, sh.getLastRow() - 1, 6).getValues();

  const month = String(period || '').trim(); // optional YYYY-MM
  const holidayMap = getHolidayMap_();
  const latest = {};
  values.forEach(r => {
    if (String(r[1]) !== CONFIG.CLASS_NAME) return;
    const date = normalizeDate_(r[3]);
    if (!date || holidayMap[date] || (month && date.slice(0, 7) !== month)) return;
    const name = String(r[4] || '').trim();
    if (!name) return;
    const key = date + '|' + name.toLowerCase();
    const stamp = r[0] instanceof Date ? r[0].getTime() : 0;
    if (!latest[key] || stamp >= latest[key].stamp) {
      latest[key] = { name: name, date: date, status: String(r[5] || ''), stamp: stamp };
    }
  });

  // Use the supplied class roster so students with no saved record still
  // appear and their missing sessions reduce the rate, just as in Reports
  // and Performance. Older clients may omit roster; then recorded names are used.
  const names = [];
  const seen = {};
  (Array.isArray(roster) ? roster : []).forEach(value => {
    const name = String(value || '').trim();
    const key = name.toLowerCase();
    if (name && !seen[key]) { seen[key] = true; names.push(name); }
  });
  if (!names.length) {
    Object.keys(latest).forEach(key => {
      const name = latest[key].name;
      const lower = name.toLowerCase();
      if (!seen[lower]) { seen[lower] = true; names.push(name); }
    });
  }

  const dateSet = {};
  Object.keys(latest).forEach(key => { dateSet[latest[key].date] = true; });
  const dates = Object.keys(dateSet).sort();
  const sessionCount = dates.length;
  const byName = {};
  names.forEach(name => {
    byName[name.toLowerCase()] = {
      name: name, present: 0, absent: 0, late: 0,
      recorded: 0, missing: sessionCount, sessions: sessionCount, total: 0, rate: 0
    };
  });

  Object.keys(latest).forEach(key => {
    const rec = latest[key];
    const row = byName[rec.name.toLowerCase()];
    if (!row) return;
    if (rec.status === 'Present') row.present++;
    else if (rec.status === 'Absent') row.absent++;
    else if (rec.status === 'Late') row.late++;
    row.recorded++;
  });

  const list = names.map(name => {
    const row = byName[name.toLowerCase()];
    row.total = row.recorded; // retained for compatibility with the current interface
    row.missing = Math.max(0, sessionCount - row.recorded);
    row.rate = sessionCount
      ? Math.round(((row.present + row.late) / sessionCount) * 1000) / 10
      : 0;
    return row;
  });

  const totals = list.reduce((a, row) => {
    a.present += row.present;
    a.absent += row.absent;
    a.late += row.late;
    a.records += row.recorded;
    a.missing += row.missing;
    return a;
  }, { present: 0, absent: 0, late: 0, records: 0, missing: 0 });

  totals.expected = names.length * sessionCount;
  totals.attendanceRate = totals.expected
    ? Math.round(((totals.present + totals.late) / totals.expected) * 1000) / 10
    : 0;

  const ranked = list.slice().sort((a, b) =>
    b.absent - a.absent || a.rate - b.rate || a.name.localeCompare(b.name)
  );

  return {
    students: list.sort((a, b) => a.name.localeCompare(b.name)),
    absentees: ranked,
    totals: totals,
    sessions: sessionCount,
    attendanceRate: totals.attendanceRate
  };
}
function emptyDashboard_() {
  return {
    students: [], absentees: [],
    totals: { present: 0, absent: 0, late: 0, records: 0 },
    sessions: 0, attendanceRate: 0
  };
}

function getAttendanceHistory(token, studentName) {
  requireSession_(token);
  const wanted = String(studentName || '').trim().toLowerCase();
  if (!wanted) throw new Error('Enter a student name.');
  const sh = SpreadsheetApp.getActive().getSheetByName(CONFIG.ATTENDANCE_SHEET);
  if (!sh || sh.getLastRow() < 2) return [];
  const values = sh.getRange(2, 1, sh.getLastRow() - 1, 6).getValues();
  const unique = {};
  values.forEach(r => {
    if (String(r[1]) !== CONFIG.CLASS_NAME || String(r[4] || '').trim().toLowerCase() !== wanted) return;
    const date = normalizeDate_(r[3]);
    if (!date) return;
    const stamp = r[0] instanceof Date ? r[0].getTime() : 0;
    const old = unique[date];
    if (!old || stamp >= old.stamp) unique[date] = { date: date, week: String(r[2]), status: String(r[5]), stamp: stamp };
  });
  return Object.keys(unique).sort().reverse().map(d => unique[d]);
}


/**
 * Read-only date-range attendance report. Latest timestamp wins for duplicate
 * student/date rows, matching the dashboard's reporting behaviour.
 */
function getAttendanceReport(token, startValue, endValue, roster) {
  requireSession_(token);
  const startDate = normalizeDate_(startValue);
  const endDate = normalizeDate_(endValue);
  if (!startDate || !endDate) throw new Error('Select both the report start date and end date.');
  if (startDate > endDate) throw new Error('The report start date cannot be after the end date.');
  if (!Array.isArray(roster) || roster.length === 0) throw new Error('The class roster was not supplied.');

  const names = [];
  const seenNames = {};
  roster.forEach(value => {
    const name = String(value || '').trim();
    const key = name.toLowerCase();
    if (name && !seenNames[key]) { seenNames[key] = true; names.push(name); }
  });

  const sh = SpreadsheetApp.getActive().getSheetByName(CONFIG.ATTENDANCE_SHEET);
  const values = (!sh || sh.getLastRow() < 2) ? [] :
    sh.getRange(2, 1, sh.getLastRow() - 1, 6).getValues();

  const holidayMap = getHolidayMap_();
  const latest = {};
  values.forEach(r => {
    if (String(r[1]) !== CONFIG.CLASS_NAME) return;
    const date = normalizeDate_(r[3]);
    if (!date || holidayMap[date] || date < startDate || date > endDate) return;
    const name = String(r[4] || '').trim();
    const key = name.toLowerCase();
    if (!name || !seenNames[key]) return;
    const stamp = r[0] instanceof Date ? r[0].getTime() : 0;
    const id = date + '|' + key;
    if (!latest[id] || stamp >= latest[id].stamp) {
      latest[id] = {date:date, name:name, status:String(r[5] || ''), stamp:stamp};
    }
  });

  const dateSet = {};
  Object.keys(latest).forEach(id => { dateSet[latest[id].date] = true; });
  const dates = Object.keys(dateSet).sort();
  const byName = {};
  names.forEach(name => byName[name.toLowerCase()] = {
    name:name, present:0, absent:0, late:0, recorded:0, missing:0,
    sessions:dates.length, rate:0
  });

  Object.keys(latest).forEach(id => {
    const rec = latest[id], row = byName[rec.name.toLowerCase()];
    if (!row) return;
    if (rec.status === 'Present') row.present++;
    else if (rec.status === 'Absent') row.absent++;
    else if (rec.status === 'Late') row.late++;
    row.recorded++;
  });

  const rows = names.map(name => {
    const row = byName[name.toLowerCase()];
    row.missing = Math.max(0, dates.length - row.recorded);
    row.rate = dates.length ? Math.round(((row.present + row.late) / dates.length) * 1000) / 10 : 0;
    return row;
  });

  const totals = rows.reduce((a, r) => {
    a.present += r.present; a.absent += r.absent; a.late += r.late;
    a.recorded += r.recorded; a.missing += r.missing;
    return a;
  }, {present:0, absent:0, late:0, recorded:0, missing:0});

  totals.expected = names.length * dates.length;
  totals.attendanceRate = totals.expected
    ? Math.round(((totals.present + totals.late) / totals.expected) * 1000) / 10 : 0;

  return {
    className:CONFIG.CLASS_NAME, schoolName:CONFIG.SCHOOL_NAME,
    startDate:startDate, endDate:endDate, dates:dates, sessions:dates.length,
    rows:rows, totals:totals,
    frequentAbsentees:rows.filter(r => r.absent >= 3)
      .sort((a,b) => b.absent - a.absent || a.name.localeCompare(b.name))
  };
}

function normalizeDate_(value) {
  if (value instanceof Date && !isNaN(value.getTime())) {
    return Utilities.formatDate(value, CONFIG.TIME_ZONE, 'yyyy-MM-dd');
  }
  const s = String(value || '').trim();
  if (/^\d{4}-\d{2}-\d{2}$/.test(s)) return s;
  const d = new Date(s);
  if (isNaN(d.getTime())) return '';
  return Utilities.formatDate(d, CONFIG.TIME_ZONE, 'yyyy-MM-dd');
}

/**
 * RESET ATTENDANCE FOR A NEW ATTENDANCE PERIOD
 * Only clears attendance records for the configured class.
 * Creates a backup before deleting anything.
 * Preserves teachers, students, holidays and audit records.
 */
function resetAttendanceForNewTerm() {
  
  const lock = LockService.getScriptLock();

  if (!lock.tryLock(20000)) {
    throw new Error('System is busy. Please try again.');
  }

  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName(CONFIG.ATTENDANCE_SHEET);

    if (!sheet || sheet.getLastRow() < 2) {
      return 'There are no attendance records to clear.';
    }

    const lastRow = sheet.getLastRow();
    const data = sheet.getRange(2, 1, lastRow - 1, 6).getValues();

    // Identify records belonging to this class only.
    const rowsToClear = [];

    data.forEach((row, index) => {
      if (String(row[1]).trim() === CONFIG.CLASS_NAME) {
        rowsToClear.push(index + 2);
      }
    });

    if (rowsToClear.length === 0) {
      return 'No attendance records were found for ' +
        CONFIG.CLASS_NAME + '.';
    }

    // Create a complete backup before deleting records.
    const timestamp = Utilities.formatDate(
      new Date(),
      Session.getScriptTimeZone(),
      'yyyyMMdd_HHmmss'
    );

    let backupName = 'AttendanceBackup_' + timestamp;
    let suffix = 1;

    while (ss.getSheetByName(backupName)) {
      backupName = 'AttendanceBackup_' + timestamp + '_' + suffix++;
    }

    sheet.copyTo(ss).setName(backupName);

    // Delete matching rows in consecutive groups,
    // starting from the bottom to preserve row positions.
    const groups = [];

    rowsToClear.sort((a, b) => b - a).forEach(row => {
      const lastGroup = groups[groups.length - 1];

      if (lastGroup && row === lastGroup.start - 1) {
        lastGroup.start = row;
        lastGroup.count++;
      } else {
        groups.push({ start: row, count: 1 });
      }
    });

    groups.forEach(group => {
      sheet.deleteRows(group.start, group.count);
    });

    SpreadsheetApp.flush();

    return 'SUCCESS!\n\n' +
      rowsToClear.length + ' attendance records cleared.\n' +
      'Backup created: ' + backupName + '\n' +
      'Class: ' + CONFIG.CLASS_NAME;

  } finally {
    lock.releaseLock();
  }
}
