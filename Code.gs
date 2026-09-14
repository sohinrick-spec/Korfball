/**
 * ==========================================================================
 * 香港中學合球隊管理系統 (HK Secondary School Korfball Team Management System)
 * Backend: Google Apps Script + Google Sheets
 * ==========================================================================
 *
 * This file implements the full JSON API consumed by the frontend (index.html).
 * The frontend is a static single-page app (can be hosted anywhere, e.g.
 * GitHub Pages) that talks to this Apps Script Web App via POST requests
 * with a JSON body. See README.md for the full API contract.
 *
 * IMPORTANT DEPLOYMENT NOTES
 * - Deploy as Web App: Execute as "Me", Access "Anyone".
 * - The frontend sends POST requests with Content-Type: text/plain
 *   (containing a JSON string) to avoid CORS pre-flight, which Apps Script
 *   Web Apps do not support. This is a well known, intentional pattern.
 * - All admin endpoints require a `token` obtained from the `adminLogin`
 *   action. Tokens are opaque, random, and stored server-side in
 *   CacheService for 4 hours.
 *
 * All server-side logic lives in this file plus SheetSetup.gs (one-time
 * initialization). Nothing here trusts the frontend: every admin action is
 * re-validated against the token cache, and every write revalidates
 * business rules (duplicate registration, deadlines, team membership, etc).
 * ==========================================================================
 */

// --------------------------------------------------------------------------
// CONFIG
// --------------------------------------------------------------------------

var TZ = 'Asia/Hong_Kong';
var TOKEN_TTL_SECONDS = 4 * 60 * 60; // 4 hour admin session

var SHEET_NAMES = {
  REGISTRATION: 'Registration',
  FINAL_PLAYERS: 'FinalPlayers',
  TOURNAMENT: 'Tournament',
  TOURNAMENT_REG: 'TournamentRegistrations',
  ADMIN: 'Admin',
  ATTENDANCE: 'Attendance',
  SETTINGS: 'Settings'
};

// --------------------------------------------------------------------------
// ENTRY POINTS
// --------------------------------------------------------------------------

function doGet(e) {
  return jsonOut({ ok: true, message: '合球隊管理系統 API is running.' });
}

function doPost(e) {
  var lock = LockService.getScriptLock();
  var result;
  try {
    lock.waitLock(15000); // prevent concurrent writes / race conditions
    var body = {};
    try {
      body = JSON.parse(e.postData.contents);
    } catch (err) {
      return jsonOut({ ok: false, error: '無效的請求格式 (Invalid request body)' });
    }
    var action = body.action;
    if (!action) return jsonOut({ ok: false, error: '缺少 action 參數' });

    var handlers = {
      // ---- Public: Team Registration ----
      registerTeam: handleRegisterTeam,
      checkTeamRegistrationStatus: handleCheckTeamRegistrationStatus,

      // ---- Public: Tournament Registration ----
      getOpenTournaments: handleGetOpenTournaments,
      registerTournament: handleRegisterTournament,
      checkTournamentRegistration: handleCheckTournamentRegistration,
      cancelTournamentRegistration: handleCancelTournamentRegistration,

      // ---- Admin Auth ----
      adminLogin: handleAdminLogin,

      // ---- Admin Dashboard ----
      getDashboardStats: withAuth(handleGetDashboardStats),

      // ---- Admin: Registrations & Jersey Allocation ----
      getRegistrations: withAuth(handleGetRegistrations),
      allocateJerseyNumbers: withAuth(handleAllocateJerseyNumbers),

      // ---- Admin: Final Players ----
      getFinalPlayers: withAuth(handleGetFinalPlayers),
      updateFinalPlayer: withAuth(handleUpdateFinalPlayer),

      // ---- Admin: Tournament Management ----
      getTournamentsAdmin: withAuth(handleGetTournamentsAdmin),
      createTournament: withAuth(handleCreateTournament),
      updateTournament: withAuth(handleUpdateTournament),
      deleteTournament: withAuth(handleDeleteTournament),
      getTournamentPlayers: withAuth(handleGetTournamentPlayers),

      // ---- Admin: Attendance ----
      getAttendanceRoster: withAuth(handleGetAttendanceRoster),
      saveAttendance: withAuth(handleSaveAttendance),
      getAttendanceDates: withAuth(handleGetAttendanceDates),

      // ---- Admin: Annual Statistics ----
      getAnnualStats: withAuth(handleGetAnnualStats),

      // ---- Admin: Academic Year Management ----
      archiveAcademicYear: withAuth(handleArchiveAcademicYear),
      getCurrentYear: withAuth(handleGetCurrentYear)
    };

    var handler = handlers[action];
    if (!handler) return jsonOut({ ok: false, error: '未知的操作: ' + action });
    result = handler(body);
  } catch (err) {
    result = { ok: false, error: '伺服器錯誤: ' + err.message };
  } finally {
    lock.releaseLock();
  }
  return jsonOut(result);
}

function jsonOut(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

// --------------------------------------------------------------------------
// AUTH HELPERS
// --------------------------------------------------------------------------

function withAuth(fn) {
  return function (body) {
    var username = verifyToken(body.token);
    if (!username) return { ok: false, error: '登入已過期，請重新登入', authError: true };
    return fn(body, username);
  };
}

function hashPassword_(password, salt) {
  var raw = Utilities.computeDigest(
    Utilities.DigestAlgorithm.SHA_256,
    salt + '::' + password,
    Utilities.Charset.UTF_8
  );
  return raw.map(function (b) { return ('0' + (b & 0xFF).toString(16)).slice(-2); }).join('');
}

function createToken_(username) {
  var token = Utilities.getUuid() + '-' + Utilities.getUuid();
  CacheService.getScriptCache().put('tok_' + token, username, TOKEN_TTL_SECONDS);
  return token;
}

function verifyToken(token) {
  if (!token) return null;
  return CacheService.getScriptCache().get('tok_' + token);
}

function handleAdminLogin(body) {
  var username = String(body.username || '').trim();
  var password = String(body.password || '');
  if (!username || !password) return { ok: false, error: '請輸入用戶名及密碼' };

  var sheet = getSheet_(SHEET_NAMES.ADMIN);
  var data = sheet.getDataRange().getValues();
  for (var i = 1; i < data.length; i++) {
    if (String(data[i][0]) === username) {
      var salt = data[i][2];
      var hash = hashPassword_(password, salt);
      if (hash === data[i][1]) {
        var token = createToken_(username);
        return { ok: true, token: token, username: username };
      }
      return { ok: false, error: '密碼錯誤' };
    }
  }
  return { ok: false, error: '找不到此用戶' };
}

// --------------------------------------------------------------------------
// SHEET / DATE HELPERS
// --------------------------------------------------------------------------

function getSS_() {
  return SpreadsheetApp.getActiveSpreadsheet();
}

function getSheet_(name) {
  var sh = getSS_().getSheetByName(name);
  if (!sh) throw new Error('找不到工作表: ' + name + '（請先執行 SheetSetup.gs 的 initializeSpreadsheet()）');
  return sh;
}

function sheetToObjects_(sheet) {
  var values = sheet.getDataRange().getValues();
  if (values.length < 2) return [];
  var headers = values[0];
  var out = [];
  for (var r = 1; r < values.length; r++) {
    var row = values[r];
    if (row.join('') === '') continue; // skip blank rows
    var obj = { _row: r + 1 };
    for (var c = 0; c < headers.length; c++) obj[headers[c]] = row[c];
    out.push(obj);
  }
  return out;
}

function nowHK_() {
  return Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm:ss');
}

function todayHK_() {
  return Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd');
}

// Normalizes any date-like value (Date object, or 'yyyy-MM-dd' string) to
// a comparable 'yyyy-MM-dd' string in Hong Kong time. Empty -> ''.
function normDate_(v) {
  if (!v) return '';
  if (Object.prototype.toString.call(v) === '[object Date]') {
    return Utilities.formatDate(v, TZ, 'yyyy-MM-dd');
  }
  var s = String(v).trim();
  if (!s) return '';
  // Accept both 'yyyy-MM-dd' and full datetime strings
  var m = s.match(/(\d{4}-\d{2}-\d{2})/);
  return m ? m[1] : s;
}

function getCurrentAcademicYear_() {
  var sheet = getSheet_(SHEET_NAMES.SETTINGS);
  var data = sheet.getDataRange().getValues();
  for (var i = 1; i < data.length; i++) {
    if (data[i][0] === 'CurrentAcademicYear') return String(data[i][1]);
  }
  return '未設定';
}

function setSetting_(key, value) {
  var sheet = getSheet_(SHEET_NAMES.SETTINGS);
  var data = sheet.getDataRange().getValues();
  for (var i = 1; i < data.length; i++) {
    if (data[i][0] === key) {
      sheet.getRange(i + 1, 2).setValue(value);
      return;
    }
  }
  sheet.appendRow([key, value]);
}

// Extracts a numeric "grade" from a HK class string like "5A", "S5A", "4C" -> 5, 4
function gradeFromClass_(className) {
  var m = String(className || '').match(/(\d+)/);
  return m ? parseInt(m[1], 10) : 0;
}

// 使用「班別 + 班號」識別學生
function studentKey_(studentId, className) {
  var id = String(studentId || '').trim();
  var cls = String(className || '').trim().toUpperCase().replace(/\s+/g, '');
  return cls + '::' + id;
}

// --------------------------------------------------------------------------
// MODULE 1: TEAM REGISTRATION
// --------------------------------------------------------------------------

function handleRegisterTeam(body) {
  var d = body.data || {};
  var required = ['studentId', 'studentName', 'className', 'dob', 'jerseySize',
    'emergencyName', 'emergencyPhone'];
  for (var i = 0; i < required.length; i++) {
    if (!d[required[i]]) return { ok: false, error: '請完整填寫所有欄位' };
  }
  var prefs = [d.pref1, d.pref2, d.pref3, d.pref4, d.pref5];
  for (var p = 0; p < 5; p++) {
    if (prefs[p] === undefined || prefs[p] === null || String(prefs[p]).trim() === '') {
      return { ok: false, error: '請填寫五個球衣號碼優先選擇' };
    }
  }

  var sheet = getSheet_(SHEET_NAMES.REGISTRATION);
  var data = sheet.getDataRange().getValues();
  var studentId = String(d.studentId).trim();
  for (var r = 1; r < data.length; r++) {
if (
  studentKey_(data[r][1], data[r][3]) ===
  studentKey_(studentId, d.className)
) {      
  return { 
    ok: false, error: '你已提交過報名表，如需修改請聯絡老師。', 
    duplicate: true };
    }
  }

  var year = getCurrentAcademicYear_();
  var timestamp = nowHK_();
  sheet.appendRow([
    timestamp, studentId, d.studentName, d.className, d.dob,
    prefs[0], prefs[1], prefs[2], prefs[3], prefs[4],
    d.jerseySize, d.emergencyName, d.emergencyPhone, year, 'Pending'
  ]);

  return {
    ok: true,
    card: {
      studentName: d.studentName,
      className: d.className,
      dob: d.dob,
      preferences: prefs,
      jerseySize: d.jerseySize,
      timestamp: timestamp
    }
  };
}

function handleCheckTeamRegistrationStatus(body) {
  var studentId = String(body.studentId || '').trim();
  var className = String(body.className || '').trim();

  if (!studentId || !className) {
    return { ok: false, error: '請輸入班別及班號' };
  }

  var sheet = getSheet_(SHEET_NAMES.REGISTRATION);
  var data = sheet.getDataRange().getValues();
  var targetKey = studentKey_(studentId, className);

  for (var r = 1; r < data.length; r++) {
    if (studentKey_(data[r][1], data[r][3]) === targetKey) {
      return { ok: true, registered: true };
    }
  }

  return { ok: true, registered: false };
}
// --------------------------------------------------------------------------
// MODULE 2: TOURNAMENT REGISTRATION
// --------------------------------------------------------------------------

function handleGetOpenTournaments(body) {
  var sheet = getSheet_(SHEET_NAMES.TOURNAMENT);
  var rows = sheetToObjects_(sheet);
  var today = todayHK_();
  var open = rows.filter(function (t) {
    if (String(t.Status) !== 'Open') return false;
    var deadline = normDate_(t.Deadline);
    return !deadline || deadline >= today;
  }).map(function (t) {
    return {
      tournamentId: t.TournamentID,
      name: t.TournamentName,
      location: t.Location,
      competitionDate: normDate_(t.CompetitionDate),
      deadline: normDate_(t.Deadline),
      description: t.Description,
      maxPlayers: t.MaxPlayers
    };
  });
  return { ok: true, tournaments: open };
}

function isStudentInFinalPlayers_(studentId, className) {
  var sheet = getSheet_(SHEET_NAMES.FINAL_PLAYERS);
  var rows = sheetToObjects_(sheet);
  var targetKey = studentKey_(studentId, className);

  for (var i = 0; i < rows.length; i++) {
    if (studentKey_(rows[i].StudentID, rows[i].Class) === targetKey) {
      return rows[i];
    }
  }

  return null;
}

function handleRegisterTournament(body) {
  var d = body.data || {};
  var tournamentId = String(d.tournamentId || '').trim();
  var studentId = String(d.studentId || '').trim();
  if (!tournamentId || !studentId || !d.studentName || !d.className) {
    return { ok: false, error: '請完整填寫資料' };
  }
  if (!d.consent) return { ok: false, error: '請確認已提交家長同意書' };

var player = isStudentInFinalPlayers_(studentId, d.className);
  if (!player) {
    return { ok: false, error: '你目前不在校隊名單中，\n請先向老師登記。', notInTeam: true };
  }

  var tSheet = getSheet_(SHEET_NAMES.TOURNAMENT);
  var tournaments = sheetToObjects_(tSheet);
  var tournament = tournaments.filter(function (t) { return String(t.TournamentID) === tournamentId; })[0];
  if (!tournament || String(tournament.Status) !== 'Open') {
    return { ok: false, error: '此賽事已關閉報名' };
  }
  var deadline = normDate_(tournament.Deadline);
  if (deadline && deadline < todayHK_()) {
    return { ok: false, error: '已超過報名截止日期' };
  }

  var regSheet = getSheet_(SHEET_NAMES.TOURNAMENT_REG);
  var regs = sheetToObjects_(regSheet);
  for (var i = 0; i < regs.length; i++) {
   if (
  String(regs[i].TournamentID) === tournamentId &&
  studentKey_(regs[i].StudentID, regs[i].Class) ===
    studentKey_(studentId, d.className) &&
  regs[i].Status === 'Registered'
) {
      return { ok: false, error: '你已報名此賽事。', alreadyRegistered: true };
    }
  }

  regSheet.appendRow([
    tournamentId, studentId, d.studentName, d.className,
    d.consent ? 'Yes' : 'No', nowHK_(), 'Registered'
  ]);
  return { ok: true };
}

function handleCheckTournamentRegistration(body) {
  var tournamentId = String(body.tournamentId || '').trim();
  var studentId = String(body.studentId || '').trim();
  var className = String(body.className || '').trim();

  if (!tournamentId || !studentId || !className) {
    return { ok: false, error: '請輸入賽事、班別及班號' };
  }

  var targetKey = studentKey_(studentId, className);
  var regSheet = getSheet_(SHEET_NAMES.TOURNAMENT_REG);
  var regs = sheetToObjects_(regSheet);

  for (var i = 0; i < regs.length; i++) {
    if (
      String(regs[i].TournamentID) === tournamentId &&
      studentKey_(regs[i].StudentID, regs[i].Class) === targetKey &&
      regs[i].Status === 'Registered'
    ) {
      return { ok: true, registered: true };
    }
  }

  return { ok: true, registered: false };
}

function handleCancelTournamentRegistration(body) {
  var tournamentId = String(body.tournamentId || '').trim();
  var studentId = String(body.studentId || '').trim();
  var className = String(body.className || '').trim();

  var tSheet = getSheet_(SHEET_NAMES.TOURNAMENT);
  var tournaments = sheetToObjects_(tSheet);
  var tournament = tournaments.filter(function (t) { return String(t.TournamentID) === tournamentId; })[0];
  if (tournament) {
    var deadline = normDate_(tournament.Deadline);
    if (deadline && deadline < todayHK_()) {
      return { ok: false, error: '已超過截止日期，無法取消報名' };
    }
  }

  var regSheet = getSheet_(SHEET_NAMES.TOURNAMENT_REG);
  var data = regSheet.getDataRange().getValues();
  for (var r = 1; r < data.length; r++) {
if (
  String(data[r][0]) === tournamentId &&
  studentKey_(data[r][1], data[r][3]) ===
    studentKey_(studentId, className) &&
  data[r][6] === 'Registered'
) {      regSheet.getRange(r + 1, 7).setValue('Cancelled');
      return { ok: true };
    }
  }
  return { ok: false, error: '找不到報名紀錄' };
}

// --------------------------------------------------------------------------
// ADMIN DASHBOARD
// --------------------------------------------------------------------------

function handleGetDashboardStats(body, username) {
  var today = todayHK_();
  var attendanceSheet = getSheet_(SHEET_NAMES.ATTENDANCE);
  var attRows = sheetToObjects_(attendanceSheet).filter(function (a) {
    return normDate_(a.AttendanceDate) === today;
  });
  var present = attRows.filter(function (a) { return a.Status === 'Present'; }).length;
  var counted = attRows.filter(function (a) { return a.Status !== 'N/A'; }).length;
  var todayRate = counted > 0 ? Math.round((present / counted) * 1000) / 10 : null;

  var statsMap = computeAllAttendanceStats_();
  var statsArr = Object.keys(statsMap).map(function (k) { return statsMap[k]; })
    .filter(function (s) { return s.total > 0; });
  statsArr.sort(function (a, b) { return b.rate - a.rate; });
  var top3 = statsArr.slice(0, 3);
  var low = statsArr.filter(function (s) { return s.rate < 70; }).sort(function (a, b) { return a.rate - b.rate; });

  var tSheet = getSheet_(SHEET_NAMES.TOURNAMENT);
  var tournaments = sheetToObjects_(tSheet);
  var active = tournaments.filter(function (t) {
    var dl = normDate_(t.Deadline);
    return String(t.Status) === 'Open' && (!dl || dl >= today);
  });

  var finalPlayers = sheetToObjects_(getSheet_(SHEET_NAMES.FINAL_PLAYERS));
  var activePlayers = finalPlayers.filter(function (p) {
    var leave = normDate_(p.LeaveDate);
    return !leave || leave >= today;
  });
  var pendingConsent = activePlayers.filter(function (p) { return p.ParentConsent !== 'Yes'; }).length;

  return {
    ok: true,
    stats: {
      todayAttendanceRate: todayRate,
      top3: top3,
      lowAttendance: low,
      activeTournaments: active.map(function (t) { return { id: t.TournamentID, name: t.TournamentName }; }),
      registeredPlayers: activePlayers.length,
      pendingConsent: pendingConsent
    }
  };
}

// --------------------------------------------------------------------------
// ADMIN: REGISTRATIONS & JERSEY ALLOCATION
// --------------------------------------------------------------------------

function handleGetRegistrations(body, username) {
  var rows = sheetToObjects_(getSheet_(SHEET_NAMES.REGISTRATION));
  var pending = rows.filter(function (r) { return r.Status !== 'Allocated'; });
  return { ok: true, registrations: pending };
}

/**
 * Jersey Number Allocation Algorithm
 * ------------------------------------------------------------------------
 * Rule 1: A student's highest available preference wins.
 * Rule 2: On conflict (two students want the same number), the higher
 *         grade (S6 > S5 > S4...) gets priority.
 * Rule 3: Remaining/unresolved students get the next available number
 *         from their own preference list, or (if all 5 are taken) the
 *         smallest unused jersey number.
 *
 * Implementation: process students in descending grade order (ties broken
 * by earliest registration timestamp), each picking the first free number
 * among their 5 preferences. Because higher-grade students are processed
 * first, they always win conflicts over lower-grade students, which
 * satisfies rules 1 & 2 simultaneously without needing to "evict" anyone.
 */
function handleAllocateJerseyNumbers(body, username) {
  var ids = body.registrationIds; // array of studentId strings; if omitted, allocate all pending
  var regSheet = getSheet_(SHEET_NAMES.REGISTRATION);
  var regData = regSheet.getDataRange().getValues();
  var candidates = [];
  for (var r = 1; r < regData.length; r++) {
    var row = regData[r];
    var studentId = String(row[1]).trim();
    var status = row[14];
    if (status === 'Allocated') continue;
    if (ids && ids.length && ids.indexOf(studentId) === -1) continue;
    candidates.push({
      row: r + 1, timestamp: row[0], studentId: studentId, studentName: row[2],
      className: row[3], dob: row[4],
      prefs: [row[5], row[6], row[7], row[8], row[9]],
      jerseySize: row[10]
    });
  }
  if (!candidates.length) return { ok: false, error: '沒有待分配的報名紀錄' };

  // Existing assigned numbers must be respected too (active players only)
  var finalSheet = getSheet_(SHEET_NAMES.FINAL_PLAYERS);
  var finalRows = sheetToObjects_(finalSheet);
  var taken = {};
  finalRows.forEach(function (p) {
    var leave = normDate_(p.LeaveDate);
    if (!leave || leave >= todayHK_()) taken[String(p.AssignedJerseyNumber)] = true;
  });

  candidates.sort(function (a, b) {
    var gd = gradeFromClass_(b.className) - gradeFromClass_(a.className);
    if (gd !== 0) return gd;
    return new Date(a.timestamp) - new Date(b.timestamp);
  });

  var usedThisRun = {};
  var results = [];
  var year = getCurrentAcademicYear_();
  var joinDate = todayHK_();

  candidates.forEach(function (c) {
    var assigned = null;
    for (var p = 0; p < c.prefs.length; p++) {
      var num = String(c.prefs[p]).trim();
      if (num && !taken[num] && !usedThisRun[num]) { assigned = num; break; }
    }
    if (!assigned) {
      var n = 1;
      while (taken[String(n)] || usedThisRun[String(n)]) n++;
      assigned = String(n);
    }
    usedThisRun[assigned] = true;
    results.push({ studentId: c.studentId, studentName: c.studentName, className: c.className, assignedNumber: assigned });

    finalSheet.appendRow([
      c.studentId, c.studentName, c.className, c.dob, assigned, c.jerseySize,
      joinDate, '', 'No', '', '', '', year
    ]);
    regSheet.getRange(c.row, 15).setValue('Allocated');
  });

  return { ok: true, results: results };
}

// --------------------------------------------------------------------------
// ADMIN: FINAL PLAYERS
// --------------------------------------------------------------------------

function handleGetFinalPlayers(body, username) {
  var rows = sheetToObjects_(getSheet_(SHEET_NAMES.FINAL_PLAYERS));
  var statsMap = computeAllAttendanceStats_();
  rows.forEach(function (p) {
    var s = statsMap[String(p.StudentID)];
    p.AttendancePercent = s ? s.rate : null;
    p.JoinDate = normDate_(p.JoinDate);
    p.LeaveDate = normDate_(p.LeaveDate);
  });
  return { ok: true, players: rows };
}

function handleUpdateFinalPlayer(body, username) {
var studentId = String(body.studentId || '').trim();
var className = String(body.className || '').trim();
var fields = body.fields || {};
var targetKey = studentKey_(studentId, className);
  var sheet = getSheet_(SHEET_NAMES.FINAL_PLAYERS);
  var headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  var data = sheet.getDataRange().getValues();
  for (var r = 1; r < data.length; r++) {
if (studentKey_(data[r][0], data[r][2]) === targetKey) {
        Object.keys(fields).forEach(function (key) {
        var col = headers.indexOf(key);
        if (col >= 0) sheet.getRange(r + 1, col + 1).setValue(fields[key]);
      });
      return { ok: true };
    }
  }
  return { ok: false, error: '找不到此球員' };
}

// --------------------------------------------------------------------------
// ADMIN: TOURNAMENT MANAGEMENT
// --------------------------------------------------------------------------

function handleGetTournamentsAdmin(body, username) {
  var rows = sheetToObjects_(getSheet_(SHEET_NAMES.TOURNAMENT));
  var regRows = sheetToObjects_(getSheet_(SHEET_NAMES.TOURNAMENT_REG));
  rows.forEach(function (t) {
    t.CompetitionDate = normDate_(t.CompetitionDate);
    t.Deadline = normDate_(t.Deadline);
    t.registeredCount = regRows.filter(function (r) {
      return String(r.TournamentID) === String(t.TournamentID) && r.Status === 'Registered';
    }).length;
  });
  return { ok: true, tournaments: rows };
}

function handleCreateTournament(body, username) {
  var d = body.data || {};
  if (!d.name || !d.competitionDate || !d.deadline) return { ok: false, error: '請填寫必要欄位' };
  var sheet = getSheet_(SHEET_NAMES.TOURNAMENT);
  var id = 'T' + new Date().getTime();
  sheet.appendRow([
    id, d.name, d.location || '', d.competitionDate, d.deadline,
    d.description || '', d.maxPlayers || '', 'Open', getCurrentAcademicYear_()
  ]);
  return { ok: true, tournamentId: id };
}

function handleUpdateTournament(body, username) {
  var d = body.data || {};
  var tournamentId = String(body.tournamentId || '').trim();
  var sheet = getSheet_(SHEET_NAMES.TOURNAMENT);
  var data = sheet.getDataRange().getValues();
  for (var r = 1; r < data.length; r++) {
    if (String(data[r][0]) === tournamentId) {
      var row = r + 1;
      if (d.name !== undefined) sheet.getRange(row, 2).setValue(d.name);
      if (d.location !== undefined) sheet.getRange(row, 3).setValue(d.location);
      if (d.competitionDate !== undefined) sheet.getRange(row, 4).setValue(d.competitionDate);
      if (d.deadline !== undefined) sheet.getRange(row, 5).setValue(d.deadline);
      if (d.description !== undefined) sheet.getRange(row, 6).setValue(d.description);
      if (d.maxPlayers !== undefined) sheet.getRange(row, 7).setValue(d.maxPlayers);
      if (d.status !== undefined) sheet.getRange(row, 8).setValue(d.status);
      return { ok: true };
    }
  }
  return { ok: false, error: '找不到此賽事' };
}

function handleDeleteTournament(body, username) {
  var tournamentId = String(body.tournamentId || '').trim();
  var sheet = getSheet_(SHEET_NAMES.TOURNAMENT);
  var data = sheet.getDataRange().getValues();
  for (var r = 1; r < data.length; r++) {
    if (String(data[r][0]) === tournamentId) {
      sheet.deleteRow(r + 1);
      return { ok: true };
    }
  }
  return { ok: false, error: '找不到此賽事' };
}

function handleGetTournamentPlayers(body, username) {
  var tournamentId = String(body.tournamentId || '').trim();
  var regRows = sheetToObjects_(getSheet_(SHEET_NAMES.TOURNAMENT_REG)).filter(function (r) {
    return String(r.TournamentID) === tournamentId && r.Status === 'Registered';
  });
  var finalRows = sheetToObjects_(getSheet_(SHEET_NAMES.FINAL_PLAYERS));
  var byId = {};
finalRows.forEach(function (p) {
  byId[studentKey_(p.StudentID, p.Class)] = p;
});
  var players = regRows.map(function (r) {
var fp = byId[studentKey_(r.StudentID, r.Class)] || {};
    return {
      studentId: r.StudentID,
      studentName: r.StudentName,
      className: r.Class,
      assignedJerseyNumber: fp.AssignedJerseyNumber || '',
      dob: fp.DOB || '',
      parentConsent: fp.ParentConsent || 'No'
    };
  });
  return { ok: true, players: players };
}

// --------------------------------------------------------------------------
// ADMIN: ATTENDANCE
// --------------------------------------------------------------------------

// Returns the roster of players active on a given date, plus their current
// status for that date (defaults to 'Absent' if not yet recorded).
function handleGetAttendanceRoster(body, username) {
  var date = normDate_(body.date) || todayHK_();
  var finalRows = sheetToObjects_(getSheet_(SHEET_NAMES.FINAL_PLAYERS));
  var active = finalRows.filter(function (p) {
    var join = normDate_(p.JoinDate);
    var leave = normDate_(p.LeaveDate);
    if (join && date < join) return false;
    if (leave && date > leave) return false;
    return true;
  });

  var attRows = sheetToObjects_(getSheet_(SHEET_NAMES.ATTENDANCE)).filter(function (a) {
    return normDate_(a.AttendanceDate) === date;
  });
  var statusById = {};
attRows.forEach(function (a) {
  statusById[studentKey_(a.StudentID, a.Class)] = a.Status;
});
  var roster = active.map(function (p) {
    return {
      studentId: p.StudentID,
      studentName: p.StudentName,
      className: p.Class,
      jerseyNumber: p.AssignedJerseyNumber,
status: statusById[studentKey_(p.StudentID, p.Class)] || 'Absent'    };
  });
  return { ok: true, date: date, roster: roster };
}

function handleSaveAttendance(body, username) {
  var date = normDate_(body.date) || todayHK_();
  var records = body.records || []; // [{studentId, status}]
  var sheet = getSheet_(SHEET_NAMES.ATTENDANCE);
  var data = sheet.getDataRange().getValues();

  var indexByKey = {};
  for (var r = 1; r < data.length; r++) {
var key = normDate_(data[r][0]) + '::' +
  studentKey_(data[r][1], data[r][2]);
      indexByKey[key] = r + 1;
  }

  records.forEach(function (rec) {
var key = date + '::' +
  studentKey_(rec.studentId, rec.className);
      var timestamp = nowHK_();
    if (indexByKey[key]) {
sheet.getRange(indexByKey[key], 4).setValue(rec.status);
sheet.getRange(indexByKey[key], 5).setValue(timestamp);
    } else {
      sheet.appendRow([date, rec.studentId, rec.status, timestamp]);
    }
  });
  return { ok: true };
}

function handleGetAttendanceDates(body, username) {
  var rows = sheetToObjects_(getSheet_(SHEET_NAMES.ATTENDANCE));
  var dates = {};
  rows.forEach(function (a) { dates[normDate_(a.AttendanceDate)] = true; });
  var list = Object.keys(dates).sort().reverse();
  return { ok: true, dates: list };
}

// --------------------------------------------------------------------------
// ANNUAL ATTENDANCE STATISTICS (shared helper)
// --------------------------------------------------------------------------

// Computes attendance % for every player in FinalPlayers, respecting
// Join Date / Leave Date (dates outside that window are excluded, i.e.
// treated as N/A and never counted as absent).
function computeAllAttendanceStats_() {
  var finalRows = sheetToObjects_(getSheet_(SHEET_NAMES.FINAL_PLAYERS));
  var attRows = sheetToObjects_(getSheet_(SHEET_NAMES.ATTENDANCE));

  var byStudent = {};
  finalRows.forEach(function (p) {
    byStudent[String(p.StudentID).trim()] = {
      studentId: p.StudentID, studentName: p.StudentName, className: p.Class,
      join: normDate_(p.JoinDate), leave: normDate_(p.LeaveDate),
      present: 0, absent: 0, leaveCount: 0, na: 0, total: 0, rate: 0
    };
  });

  attRows.forEach(function (a) {
    var sid = String(a.StudentID).trim();
    var s = byStudent[sid];
    if (!s) return;
    var date = normDate_(a.AttendanceDate);
    var outsideWindow = (s.join && date < s.join) || (s.leave && date > s.leave);
    if (outsideWindow || a.Status === 'N/A') {
      s.na++;
      return;
    }
    if (a.Status === 'Present') s.present++;
    else if (a.Status === 'Absent') s.absent++;
    else if (a.Status === 'Leave') s.leaveCount++;
  });

  Object.keys(byStudent).forEach(function (sid) {
    var s = byStudent[sid];
    s.total = s.present + s.absent + s.leaveCount; // N/A excluded
    s.rate = s.total > 0 ? Math.round((s.present / s.total) * 1000) / 10 : 0;
  });

  return byStudent;
}

function handleGetAnnualStats(body, username) {
  var statsMap = computeAllAttendanceStats_();
  var list = Object.keys(statsMap).map(function (k) { return statsMap[k]; });
  list.sort(function (a, b) { return b.rate - a.rate; });
  var top3 = list.filter(function (s) { return s.total > 0; }).slice(0, 3);
  var low = list.filter(function (s) { return s.total > 0 && s.rate < 70; })
    .sort(function (a, b) { return a.rate - b.rate; });
  return { ok: true, players: list, top3: top3, lowAttendance: low };
}

// --------------------------------------------------------------------------
// ADMIN: ACADEMIC YEAR MANAGEMENT
// --------------------------------------------------------------------------

function handleGetCurrentYear(body, username) {
  return { ok: true, year: getCurrentAcademicYear_() };
}

// Archives all working sheets into "<Year>_Backup" copies, then clears the
// working sheets (headers preserved) so the new academic year starts clean.
// FinalPlayers with no LeaveDate are NOT cleared automatically — the admin
// is expected to set leave dates for graduating students first (Class
// Promotion workflow) or re-import a new roster; see README.
function handleArchiveAcademicYear(body, username) {
  var newYearLabel = String(body.newYearLabel || '').trim();
  if (!newYearLabel) return { ok: false, error: '請輸入新學年名稱，例如 2026-2027' };

  var ss = getSS_();
  var oldYear = getCurrentAcademicYear_();
  var backupPrefix = oldYear + '_Backup';
  var toClear = [SHEET_NAMES.REGISTRATION, SHEET_NAMES.TOURNAMENT,
    SHEET_NAMES.TOURNAMENT_REG, SHEET_NAMES.ATTENDANCE];

  toClear.forEach(function (name) {
    var sheet = getSheet_(name);
    var backupName = backupPrefix + '_' + name;
    var existing = ss.getSheetByName(backupName);
    if (existing) ss.deleteSheet(existing);
    sheet.copyTo(ss).setName(backupName);

    var lastRow = sheet.getLastRow();
    if (lastRow > 1) sheet.getRange(2, 1, lastRow - 1, sheet.getLastColumn()).clearContent();
  });

  // FinalPlayers is backed up but NOT cleared (players carry over year to year)
  var fpSheet = getSheet_(SHEET_NAMES.FINAL_PLAYERS);
  var fpBackupName = backupPrefix + '_' + SHEET_NAMES.FINAL_PLAYERS;
  var existingFp = ss.getSheetByName(fpBackupName);
  if (existingFp) ss.deleteSheet(existingFp);
  fpSheet.copyTo(ss).setName(fpBackupName);

  setSetting_('CurrentAcademicYear', newYearLabel);
  return { ok: true, backupPrefix: backupPrefix, newYear: newYearLabel };
}
