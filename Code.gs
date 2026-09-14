/**
 * ==========================================================================
 * 香港中學合球隊管理系統
 * HK Secondary School Korfball Team Management System
 *
 * Backend: Google Apps Script + Google Sheets
 * ==========================================================================
 *
 * 重要：
 * StudentID 是班號，不是全校唯一學生編號。
 *
 * 所有學生識別必須使用：
 *
 *     Class + StudentID
 *
 * 例如：
 *     5A 班 12 號 -> 5A::12
 *     5B 班 12 號 -> 5B::12
 *
 * 這兩位學生會被視為不同學生。
 * ==========================================================================
 */

// --------------------------------------------------------------------------
// CONFIG
// --------------------------------------------------------------------------

var TZ = 'Asia/Hong_Kong';
var TOKEN_TTL_SECONDS = 4 * 60 * 60;

var SHEET_NAMES = {
  REGISTRATION: 'Registration',
  FINAL_PLAYERS: 'FinalPlayers',
  TOURNAMENT: 'Tournament',
  TOURNAMENT_REG: 'TournamentRegistrations',
  ADMIN: 'Admin',
  ATTENDANCE: 'Attendance',
  SETTINGS: 'Settings'
};

var VALID_ATTENDANCE_STATUSES = {
  Present: true,
  Absent: true,
  Leave: true
};

// --------------------------------------------------------------------------
// ENTRY POINTS
// --------------------------------------------------------------------------

function doGet(e) {
  return jsonOut({
    ok: true,
    message: '合球隊管理系統 API is running.'
  });
}

function doPost(e) {
  var lock = LockService.getScriptLock();
  var result;

  try {
    lock.waitLock(15000);

    var body = {};

    try {
      if (!e || !e.postData || !e.postData.contents) {
        throw new Error('Empty request body');
      }

      body = JSON.parse(e.postData.contents);
    } catch (parseError) {
      result = {
        ok: false,
        error: '無效的請求格式 (Invalid request body)'
      };

      return jsonOut(result);
    }

    var action = String(body.action || '').trim();

    if (!action) {
      return jsonOut({
        ok: false,
        error: '缺少 action 參數'
      });
    }

    var handlers = {
      // Public: Team Registration
      registerTeam: handleRegisterTeam,
      checkTeamRegistrationStatus: handleCheckTeamRegistrationStatus,

      // Public: Tournament Registration
      getOpenTournaments: handleGetOpenTournaments,
      registerTournament: handleRegisterTournament,
      checkTournamentRegistration: handleCheckTournamentRegistration,
      cancelTournamentRegistration: handleCancelTournamentRegistration,

      // Admin Login
      adminLogin: handleAdminLogin,

      // Dashboard
      getDashboardStats: withAuth(handleGetDashboardStats),

      // Registrations and Jersey Allocation
      getRegistrations: withAuth(handleGetRegistrations),
      allocateJerseyNumbers: withAuth(handleAllocateJerseyNumbers),

      // Final Players
      getFinalPlayers: withAuth(handleGetFinalPlayers),
      updateFinalPlayer: withAuth(handleUpdateFinalPlayer),

      // Tournament Management
      getTournamentsAdmin: withAuth(handleGetTournamentsAdmin),
      createTournament: withAuth(handleCreateTournament),
      updateTournament: withAuth(handleUpdateTournament),
      deleteTournament: withAuth(handleDeleteTournament),
      getTournamentPlayers: withAuth(handleGetTournamentPlayers),

      // Attendance
      getAttendanceRoster: withAuth(handleGetAttendanceRoster),
      saveAttendance: withAuth(handleSaveAttendance),
      getAttendanceDates: withAuth(handleGetAttendanceDates),

      // Annual Statistics
      getAnnualStats: withAuth(handleGetAnnualStats),

      // Academic Year
      archiveAcademicYear: withAuth(handleArchiveAcademicYear),
      getCurrentYear: withAuth(handleGetCurrentYear)
    };

    var handler = handlers[action];

    if (!handler) {
      result = {
        ok: false,
        error: '未知的操作: ' + action
      };
    } else {
      result = handler(body);
    }
  } catch (error) {
    result = {
      ok: false,
      error: '伺服器錯誤: ' + error.message
    };
  } finally {
    try {
      lock.releaseLock();
    } catch (releaseError) {
      // Ignore release errors
    }
  }

  return jsonOut(result);
}

function jsonOut(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

// --------------------------------------------------------------------------
// AUTHENTICATION
// --------------------------------------------------------------------------

function withAuth(fn) {
  return function(body) {
    var username = verifyToken(body.token);

    if (!username) {
      return {
        ok: false,
        error: '登入已過期，請重新登入',
        authError: true
      };
    }

    return fn(body, username);
  };
}

function hashPassword_(password, salt) {
  var raw = Utilities.computeDigest(
    Utilities.DigestAlgorithm.SHA_256,
    salt + '::' + password,
    Utilities.Charset.UTF_8
  );

  return raw.map(function(b) {
    return ('0' + (b & 0xFF).toString(16)).slice(-2);
  }).join('');
}

function createToken_(username) {
  var token = Utilities.getUuid() + '-' + Utilities.getUuid();

  CacheService
    .getScriptCache()
    .put('tok_' + token, username, TOKEN_TTL_SECONDS);

  return token;
}

function verifyToken(token) {
  if (!token) {
    return null;
  }

  return CacheService
    .getScriptCache()
    .get('tok_' + token);
}

function handleAdminLogin(body) {
  var username = String(body.username || '').trim();
  var password = String(body.password || '');

  if (!username || !password) {
    return {
      ok: false,
      error: '請輸入用戶名及密碼'
    };
  }

  var sheet = getSheet_(SHEET_NAMES.ADMIN);
  var data = sheet.getDataRange().getValues();

  for (var i = 1; i < data.length; i++) {
    var storedUsername = String(data[i][0] || '').trim();

    if (storedUsername === username) {
      var storedHash = String(data[i][1] || '');
      var salt = String(data[i][2] || '');
      var enteredHash = hashPassword_(password, salt);

      if (enteredHash === storedHash) {
        return {
          ok: true,
          token: createToken_(username),
          username: username
        };
      }

      return {
        ok: false,
        error: '密碼錯誤'
      };
    }
  }

  return {
    ok: false,
    error: '找不到此用戶'
  };
}

// --------------------------------------------------------------------------
// SHEET HELPERS
// --------------------------------------------------------------------------

function getSS_() {
  return SpreadsheetApp.getActiveSpreadsheet();
}

function getSheet_(name) {
  var sheet = getSS_().getSheetByName(name);

  if (!sheet) {
    throw new Error(
      '找不到工作表: ' + name +
      '（請先執行 SheetSetup.gs 的 initializeSpreadsheet()）'
    );
  }

  return sheet;
}

function sheetToObjects_(sheet) {
  var values = sheet.getDataRange().getValues();

  if (values.length < 2) {
    return [];
  }

  var headers = values[0];
  var output = [];

  for (var r = 1; r < values.length; r++) {
    var row = values[r];
    var isEmpty = true;

    for (var x = 0; x < row.length; x++) {
      if (row[x] !== '' && row[x] !== null) {
        isEmpty = false;
        break;
      }
    }

    if (isEmpty) {
      continue;
    }

    var obj = {
      _row: r + 1
    };

    for (var c = 0; c < headers.length; c++) {
      obj[headers[c]] = row[c];
    }

    output.push(obj);
  }

  return output;
}

// --------------------------------------------------------------------------
// DATE HELPERS
// --------------------------------------------------------------------------

function nowHK_() {
  return Utilities.formatDate(
    new Date(),
    TZ,
    'yyyy-MM-dd HH:mm:ss'
  );
}

function todayHK_() {
  return Utilities.formatDate(
    new Date(),
    TZ,
    'yyyy-MM-dd'
  );
}

function normDate_(value) {
  if (!value) {
    return '';
  }

  if (Object.prototype.toString.call(value) === '[object Date]') {
    return Utilities.formatDate(value, TZ, 'yyyy-MM-dd');
  }

  var text = String(value).trim();

  if (!text) {
    return '';
  }

  var match = text.match(/(\d{4}-\d{2}-\d{2})/);

  return match ? match[1] : text;
}

// --------------------------------------------------------------------------
// ACADEMIC YEAR HELPERS
// --------------------------------------------------------------------------

function getCurrentAcademicYear_() {
  var sheet = getSheet_(SHEET_NAMES.SETTINGS);
  var data = sheet.getDataRange().getValues();

  for (var i = 1; i < data.length; i++) {
    if (String(data[i][0]) === 'CurrentAcademicYear') {
      return String(data[i][1] || '').trim();
    }
  }

  return '未設定';
}

function setSetting_(key, value) {
  var sheet = getSheet_(SHEET_NAMES.SETTINGS);
  var data = sheet.getDataRange().getValues();

  for (var i = 1; i < data.length; i++) {
    if (String(data[i][0]) === String(key)) {
      sheet.getRange(i + 1, 2).setValue(value);
      return;
    }
  }

  sheet.appendRow([key, value]);
}

// --------------------------------------------------------------------------
// STUDENT IDENTITY HELPERS
// --------------------------------------------------------------------------

function normalizeClass_(className) {
  return String(className || '')
    .trim()
    .toUpperCase()
    .replace(/\s+/g, '');
}

function normalizeStudentNumber_(studentId) {
  var value = String(studentId || '').trim();

  /*
   * 將純數字班號標準化：
   * "01"、"1" 和數字 1 都會變成 "1"。
   *
   * 如果學校需要保留前置零，可刪除此判斷。
   */
  if (/^\d+$/.test(value)) {
    return String(parseInt(value, 10));
  }

  return value.toUpperCase();
}

function normalizeStudentName_(studentName) {
  return String(studentName || '').trim();
}

/* 原有函式保留 */
function studentKey_(studentId, className) {
  return normalizeClass_(className) +
    '::' +
    normalizeStudentNumber_(studentId);
}


/**
 * 姓名比對：
 * 只移除姓名前後的空格。
 * 姓名內容必須完全相同才會視為同一姓名。
 */
function normalizeStudentName_(studentName) {
  return String(studentName || '').trim();
}

/**
 * 學生唯一識別鍵 = 班別 + 班號
 *
 * 例如：
 * 5A + 12 = 5A::12
 * 5B + 12 = 5B::12
 */
function studentKey_(studentId, className) {
  return normalizeClass_(className) +
    '::' +
    normalizeStudentNumber_(studentId);
}

function gradeFromClass_(className) {
  var match = normalizeClass_(className).match(/(\d+)/);

  return match ? parseInt(match[1], 10) : 0;
}

function isValidStudentIdentity_(studentId, className) {
  return !!(
    normalizeStudentNumber_(studentId) &&
    normalizeClass_(className)
  );
}

function isPlayerActiveOnDate_(player, date) {
  var joinDate = normDate_(player.JoinDate);
  var leaveDate = normDate_(player.LeaveDate);

  if (joinDate && date < joinDate) {
    return false;
  }

  if (leaveDate && date > leaveDate) {
    return false;
  }

  return true;
}

function consentIsYes_(value) {
  if (value === true) {
    return true;
  }

  var text = String(value || '')
    .trim()
    .toLowerCase();

  return (
    text === 'yes' ||
    text === 'true' ||
    text === '1' ||
    text === '已提交' ||
    text === '同意'
  );
}

// --------------------------------------------------------------------------
// MODULE 1: TEAM REGISTRATION
// --------------------------------------------------------------------------

function handleRegisterTeam(body) {
  var data = body.data || {};
  var studentId = normalizeStudentNumber_(data.studentId);
  var studentName = normalizeStudentName_(data.studentName);
  var className = normalizeClass_(data.className);
  var dob = normDate_(data.dob);
  var jerseySize = String(data.jerseySize || '').trim();
  var emergencyName = String(data.emergencyName || '').trim();
  var emergencyPhone = String(data.emergencyPhone || '').trim();

  if (
    !studentId ||
    !studentName ||
    !className ||
    !dob ||
    !jerseySize ||
    !emergencyName ||
    !emergencyPhone
  ) {
    return {
      ok: false,
      error: '請完整填寫所有欄位'
    };
  }

  var preferences = [
    data.pref1,
    data.pref2,
    data.pref3,
    data.pref4,
    data.pref5
  ];

  var normalizedPreferences = [];
  var usedPreferences = {};

  for (var p = 0; p < preferences.length; p++) {
    var value = String(preferences[p] || '').trim();
    var number = parseInt(value, 10);

    if (
      !value ||
      isNaN(number) ||
      number < 1 ||
      number > 99 ||
      String(number) !== value.replace(/^0+/, '') &&
      !(number === 0 && /^0+$/.test(value))
    ) {
      return {
        ok: false,
        error: '球衣號碼必須是 1 至 99 的整數'
      };
    }

    if (number < 1 || number > 99) {
      return {
        ok: false,
        error: '球衣號碼必須是 1 至 99'
      };
    }

    if (usedPreferences[String(number)]) {
      return {
        ok: false,
        error: '五個球衣號碼選擇不可重複'
      };
    }

    usedPreferences[String(number)] = true;
    normalizedPreferences.push(number);
  }

  var sheet = getSheet_(SHEET_NAMES.REGISTRATION);
  var rows = sheet.getDataRange().getValues();

  var currentYear = getCurrentAcademicYear_();
  var targetKey = studentKey_(studentId, className);

  /*
 * 重複報名條件：
 * 1. 姓名完全相同
 * 2. 班別相同
 * 3. 班號相同
 * 4. 學年相同
 *
 * Registration 工作表欄位：
 * B 欄／rows[r][1] = StudentID
 * C 欄／rows[r][2] = StudentName
 * D 欄／rows[r][3] = Class
 * N 欄／rows[r][13] = AcademicYear
 */
for (var r = 1; r < rows.length; r++) {
  var existingStudentId = rows[r][1];
  var existingStudentName = normalizeStudentName_(rows[r][2]);
  var existingClassName = rows[r][3];
  var existingYear = String(rows[r][13] || '').trim();

  var sameStudentNumberAndClass =
    studentKey_(existingStudentId, existingClassName) === targetKey;

  var sameStudentName =
    existingStudentName === studentName;

  var sameAcademicYear =
    existingYear === currentYear;

  if (
    sameStudentNumberAndClass &&
    sameStudentName &&
    sameAcademicYear
  ) {
    return {
      ok: false,
      duplicate: true,
      error: '你已提交過本學年的報名表，如需修改請聯絡老師。'
    };
  }
}

  var timestamp = nowHK_();

  sheet.appendRow([
    timestamp,
    studentId,
    studentName,
    className,
    dob,
    normalizedPreferences[0],
    normalizedPreferences[1],
    normalizedPreferences[2],
    normalizedPreferences[3],
    normalizedPreferences[4],
    jerseySize,
    emergencyName,
    emergencyPhone,
    currentYear,
    'Pending'
  ]);

  return {
    ok: true,
    card: {
      studentId: studentId,
      studentName: studentName,
      className: className,
      dob: dob,
      preferences: normalizedPreferences,
      jerseySize: jerseySize,
      timestamp: timestamp,
      academicYear: currentYear
    }
  };
}

function handleCheckTeamRegistrationStatus(body) {
  var studentId = normalizeStudentNumber_(body.studentId);
  var studentName = normalizeStudentName_(body.studentName);
  var className = normalizeClass_(body.className);

  /*
   * 舊版前端只傳送班別及班號，沒有傳送姓名。
   *
   * 因為缺少姓名，不能確定是否為同一位學生，
   * 所以不要顯示「已提交」。
   *
   * 真正提交表格時，handleRegisterTeam() 會再使用：
   * 姓名 + 班別 + 班號 + 學年
   * 作完整的重複檢查。
   */
  if (!studentName) {
    return {
      ok: true,
      registered: false
    };
  }

  if (!studentId || !className) {
    return {
      ok: false,
      error: '請輸入班別及班號'
    };
  }

  var currentYear = getCurrentAcademicYear_();
  var targetKey = studentKey_(studentId, className);

  var sheet = getSheet_(SHEET_NAMES.REGISTRATION);
  var rows = sheet.getDataRange().getValues();

  for (var r = 1; r < rows.length; r++) {
    var existingStudentId = rows[r][1];
    var existingStudentName =
      normalizeStudentName_(rows[r][2]);
    var existingClassName = rows[r][3];
    var existingYear =
      String(rows[r][13] || '').trim();

    var existingKey = studentKey_(
      existingStudentId,
      existingClassName
    );

    if (
      existingKey === targetKey &&
      existingStudentName === studentName &&
      existingYear === currentYear
    ) {
      return {
        ok: true,
        registered: true
      };
    }
  }

  return {
    ok: true,
    registered: false
  };
}

// --------------------------------------------------------------------------
// MODULE 2: TOURNAMENT REGISTRATION
// --------------------------------------------------------------------------

function handleGetOpenTournaments(body) {
  var tournaments = sheetToObjects_(
    getSheet_(SHEET_NAMES.TOURNAMENT)
  );

  var registrations = sheetToObjects_(
    getSheet_(SHEET_NAMES.TOURNAMENT_REG)
  );

  var today = todayHK_();

  var openTournaments = tournaments
    .filter(function(tournament) {
      if (String(tournament.Status) !== 'Open') {
        return false;
      }

      var deadline = normDate_(tournament.Deadline);

      return !deadline || deadline >= today;
    })
    .map(function(tournament) {
      var registeredCount = registrations.filter(function(registration) {
        return (
          String(registration.TournamentID) ===
            String(tournament.TournamentID) &&
          String(registration.Status) === 'Registered'
        );
      }).length;

      return {
        tournamentId: tournament.TournamentID,
        name: tournament.TournamentName,
        location: tournament.Location,
        competitionDate: normDate_(tournament.CompetitionDate),
        deadline: normDate_(tournament.Deadline),
        description: tournament.Description,
        maxPlayers: tournament.MaxPlayers,
        registeredCount: registeredCount
      };
    });

  return {
    ok: true,
    tournaments: openTournaments
  };
}

function isStudentInFinalPlayers_(studentId, className) {
  var targetKey = studentKey_(studentId, className);

  var players = sheetToObjects_(
    getSheet_(SHEET_NAMES.FINAL_PLAYERS)
  );

  for (var i = 0; i < players.length; i++) {
    if (
      studentKey_(players[i].StudentID, players[i].Class) === targetKey
    ) {
      return players[i];
    }
  }

  return null;
}

function handleRegisterTournament(body) {
  var data = body.data || {};

  var tournamentId = String(data.tournamentId || '').trim();
  var studentId = normalizeStudentNumber_(data.studentId);
  var studentName = String(data.studentName || '').trim();
  var className = normalizeClass_(data.className);
  var hasConsent = consentIsYes_(data.consent);

  if (
    !tournamentId ||
    !studentId ||
    !studentName ||
    !className
  ) {
    return {
      ok: false,
      error: '請完整填寫資料'
    };
  }

  if (!hasConsent) {
    return {
      ok: false,
      error: '請確認已提交家長同意書'
    };
  }

  var player = isStudentInFinalPlayers_(
    studentId,
    className
  );

  if (!player) {
    return {
      ok: false,
      notInTeam: true,
      error: '你目前不在校隊名單中，\n請先向老師登記。'
    };
  }

  var tournaments = sheetToObjects_(
    getSheet_(SHEET_NAMES.TOURNAMENT)
  );

  var tournament = null;

  for (var t = 0; t < tournaments.length; t++) {
    if (
      String(tournaments[t].TournamentID) === tournamentId
    ) {
      tournament = tournaments[t];
      break;
    }
  }

  if (
    !tournament ||
    String(tournament.Status) !== 'Open'
  ) {
    return {
      ok: false,
      error: '此賽事已關閉報名'
    };
  }

  var deadline = normDate_(tournament.Deadline);

  if (deadline && deadline < todayHK_()) {
    return {
      ok: false,
      error: '已超過報名截止日期'
    };
  }

  var registrationSheet = getSheet_(
    SHEET_NAMES.TOURNAMENT_REG
  );

  var registrations = sheetToObjects_(
    registrationSheet
  );

  var targetKey = studentKey_(studentId, className);
  var registeredCount = 0;

  for (var i = 0; i < registrations.length; i++) {
    var registration = registrations[i];

    if (
      String(registration.TournamentID) === tournamentId &&
      String(registration.Status) === 'Registered'
    ) {
      registeredCount++;

      if (
        studentKey_(
          registration.StudentID,
          registration.Class
        ) === targetKey
      ) {
        return {
          ok: false,
          alreadyRegistered: true,
          error: '你已報名此賽事。'
        };
      }
    }
  }

  var maxPlayers = parseInt(tournament.MaxPlayers, 10);

  if (
    !isNaN(maxPlayers) &&
    maxPlayers > 0 &&
    registeredCount >= maxPlayers
  ) {
    return {
      ok: false,
      tournamentFull: true,
      error: '此賽事報名人數已滿'
    };
  }

  registrationSheet.appendRow([
    tournamentId,
    studentId,
    studentName,
    className,
    'Yes',
    nowHK_(),
    'Registered'
  ]);

  return {
    ok: true
  };
}

function handleCheckTournamentRegistration(body) {
  var tournamentId = String(
    body.tournamentId || ''
  ).trim();

  var studentId = normalizeStudentNumber_(
    body.studentId
  );

  var className = normalizeClass_(
    body.className
  );

  if (
    !tournamentId ||
    !studentId ||
    !className
  ) {
    return {
      ok: false,
      error: '請輸入賽事、班別及班號'
    };
  }

  var targetKey = studentKey_(
    studentId,
    className
  );

  var registrations = sheetToObjects_(
    getSheet_(SHEET_NAMES.TOURNAMENT_REG)
  );

  for (var i = 0; i < registrations.length; i++) {
    var registration = registrations[i];

    if (
      String(registration.TournamentID) === tournamentId &&
      studentKey_(
        registration.StudentID,
        registration.Class
      ) === targetKey &&
      String(registration.Status) === 'Registered'
    ) {
      return {
        ok: true,
        registered: true
      };
    }
  }

  return {
    ok: true,
    registered: false
  };
}

function handleCancelTournamentRegistration(body) {
  var tournamentId = String(
    body.tournamentId || ''
  ).trim();

  var studentId = normalizeStudentNumber_(
    body.studentId
  );

  var className = normalizeClass_(
    body.className
  );

  if (
    !tournamentId ||
    !studentId ||
    !className
  ) {
    return {
      ok: false,
      error: '請輸入賽事、班別及班號'
    };
  }

  var tournaments = sheetToObjects_(
    getSheet_(SHEET_NAMES.TOURNAMENT)
  );

  var tournament = null;

  for (var i = 0; i < tournaments.length; i++) {
    if (
      String(tournaments[i].TournamentID) === tournamentId
    ) {
      tournament = tournaments[i];
      break;
    }
  }

  if (!tournament) {
    return {
      ok: false,
      error: '找不到此賽事'
    };
  }

  var deadline = normDate_(tournament.Deadline);

  if (deadline && deadline < todayHK_()) {
    return {
      ok: false,
      error: '已超過截止日期，無法取消報名'
    };
  }

  var targetKey = studentKey_(
    studentId,
    className
  );

  var registrationSheet = getSheet_(
    SHEET_NAMES.TOURNAMENT_REG
  );

  var rows = registrationSheet
    .getDataRange()
    .getValues();

  for (var r = 1; r < rows.length; r++) {
    if (
      String(rows[r][0]) === tournamentId &&
      studentKey_(rows[r][1], rows[r][3]) === targetKey &&
      String(rows[r][6]) === 'Registered'
    ) {
      registrationSheet
        .getRange(r + 1, 7)
        .setValue('Cancelled');

      return {
        ok: true
      };
    }
  }

  return {
    ok: false,
    error: '找不到報名紀錄'
  };
}

// --------------------------------------------------------------------------
// ADMIN DASHBOARD
// --------------------------------------------------------------------------

function handleGetDashboardStats(body, username) {
  var today = todayHK_();

  var attendanceRows = sheetToObjects_(
    getSheet_(SHEET_NAMES.ATTENDANCE)
  ).filter(function(record) {
    return normDate_(record.AttendanceDate) === today;
  });

  var present = attendanceRows.filter(function(record) {
    return String(record.Status) === 'Present';
  }).length;

  var counted = attendanceRows.filter(function(record) {
    return !!VALID_ATTENDANCE_STATUSES[
      String(record.Status)
    ];
  }).length;

  var todayRate = counted > 0
    ? Math.round((present / counted) * 1000) / 10
    : null;

  var statsMap = computeAllAttendanceStats_();

  var statsArray = Object.keys(statsMap)
    .map(function(key) {
      return statsMap[key];
    })
    .filter(function(stat) {
      return stat.total > 0;
    });

  statsArray.sort(function(a, b) {
    return b.rate - a.rate;
  });

  var top3 = statsArray.slice(0, 3);

  var lowAttendance = statsArray
    .filter(function(stat) {
      return stat.rate < 70;
    })
    .sort(function(a, b) {
      return a.rate - b.rate;
    });

  var tournaments = sheetToObjects_(
    getSheet_(SHEET_NAMES.TOURNAMENT)
  );

  var activeTournaments = tournaments.filter(function(tournament) {
    var deadline = normDate_(tournament.Deadline);

    return (
      String(tournament.Status) === 'Open' &&
      (!deadline || deadline >= today)
    );
  });

  var finalPlayers = sheetToObjects_(
    getSheet_(SHEET_NAMES.FINAL_PLAYERS)
  );

  var activePlayers = finalPlayers.filter(function(player) {
    return isPlayerActiveOnDate_(player, today);
  });

  var pendingConsent = activePlayers.filter(function(player) {
    return String(player.ParentConsent) !== 'Yes';
  }).length;

  return {
    ok: true,
    stats: {
      todayAttendanceRate: todayRate,
      top3: top3,
      lowAttendance: lowAttendance,
      activeTournaments: activeTournaments.map(function(tournament) {
        return {
          id: tournament.TournamentID,
          name: tournament.TournamentName
        };
      }),
      registeredPlayers: activePlayers.length,
      pendingConsent: pendingConsent
    }
  };
}

// --------------------------------------------------------------------------
// ADMIN: REGISTRATIONS AND JERSEY ALLOCATION
// --------------------------------------------------------------------------

function handleGetRegistrations(body, username) {
  var registrations = sheetToObjects_(
    getSheet_(SHEET_NAMES.REGISTRATION)
  );

  var pending = registrations
    .filter(function(registration) {
      return String(registration.Status) !== 'Allocated';
    })
    .map(function(registration) {
      /*
       * 提供 registrationKey 給前端。
       * 前端勾選報名時，應傳送這個值，而不是只傳班號。
       */
      registration.registrationKey = studentKey_(
        registration.StudentID,
        registration.Class
      );

      return registration;
    });

  return {
    ok: true,
    registrations: pending
  };
}

function registrationIsSelected_(
  candidate,
  registrationKeys,
  registrationIds
) {
  if (
    (!registrationKeys || !registrationKeys.length) &&
    (!registrationIds || !registrationIds.length)
  ) {
    return true;
  }

  if (registrationKeys && registrationKeys.length) {
    for (var k = 0; k < registrationKeys.length; k++) {
      var selectedKey = registrationKeys[k];

      if (
        typeof selectedKey === 'object' &&
        selectedKey !== null
      ) {
        if (
          studentKey_(
            selectedKey.studentId,
            selectedKey.className
          ) === candidate.registrationKey
        ) {
          return true;
        }
      } else if (
        String(selectedKey) === candidate.registrationKey
      ) {
        return true;
      }
    }
  }

  /*
   * 舊版前端相容：
   * registrationIds 只有班號，不能準確分辨不同班同號學生。
   * 新版前端應使用 registrationKeys。
   */
  if (registrationIds && registrationIds.length) {
    for (var i = 0; i < registrationIds.length; i++) {
      var oldSelection = registrationIds[i];

      if (
        typeof oldSelection === 'object' &&
        oldSelection !== null
      ) {
        if (
          studentKey_(
            oldSelection.studentId,
            oldSelection.className
          ) === candidate.registrationKey
        ) {
          return true;
        }
      } else if (
        normalizeStudentNumber_(oldSelection) ===
          candidate.studentId
      ) {
        return true;
      }
    }
  }

  return false;
}

/**
 * 球衣號碼分配規則：
 *
 * 1. 高年級優先。
 * 2. 同年級按報名時間先後。
 * 3. 每人依次嘗試五個優先選擇。
 * 4. 如果五個號碼都被使用，分配最小的可用號碼。
 * 5. 已離隊球員的號碼可以重新使用。
 */
function handleAllocateJerseyNumbers(body, username) {
  var registrationKeys = body.registrationKeys;
  var registrationIds = body.registrationIds;

  var registrationSheet = getSheet_(
    SHEET_NAMES.REGISTRATION
  );

  var registrationData = registrationSheet
    .getDataRange()
    .getValues();

  var allCandidates = [];

  for (var r = 1; r < registrationData.length; r++) {
    var row = registrationData[r];

    if (String(row[14]) === 'Allocated') {
      continue;
    }

    var studentId = normalizeStudentNumber_(row[1]);
    var className = normalizeClass_(row[3]);

    if (!studentId || !className) {
      continue;
    }

    allCandidates.push({
      row: r + 1,
      timestamp: row[0],
      studentId: studentId,
      studentName: String(row[2] || '').trim(),
      className: className,
      dob: normDate_(row[4]),
      preferences: [
        row[5],
        row[6],
        row[7],
        row[8],
        row[9]
      ],
      jerseySize: row[10],
      academicYear: row[13],
      registrationKey: studentKey_(
        studentId,
        className
      )
    });
  }

  var candidates = allCandidates.filter(function(candidate) {
    return registrationIsSelected_(
      candidate,
      registrationKeys,
      registrationIds
    );
  });

  if (!candidates.length) {
    return {
      ok: false,
      error: '沒有待分配的報名紀錄'
    };
  }

  var finalPlayerSheet = getSheet_(
    SHEET_NAMES.FINAL_PLAYERS
  );

  var finalPlayers = sheetToObjects_(
    finalPlayerSheet
  );

  var today = todayHK_();
  var takenNumbers = {};
  var existingPlayersByKey = {};

  finalPlayers.forEach(function(player) {
    var key = studentKey_(
      player.StudentID,
      player.Class
    );

    existingPlayersByKey[key] = player;

    if (isPlayerActiveOnDate_(player, today)) {
      var assignedNumber = String(
        player.AssignedJerseyNumber || ''
      ).trim();

      if (assignedNumber) {
        takenNumbers[assignedNumber] = true;
      }
    }
  });

  candidates.sort(function(a, b) {
    var gradeDifference =
      gradeFromClass_(b.className) -
      gradeFromClass_(a.className);

    if (gradeDifference !== 0) {
      return gradeDifference;
    }

    return String(a.timestamp).localeCompare(
      String(b.timestamp)
    );
  });

  var usedThisRun = {};
  var results = [];
  var currentYear = getCurrentAcademicYear_();
  var joinDate = todayHK_();

  candidates.forEach(function(candidate) {
    var existingPlayer =
      existingPlayersByKey[candidate.registrationKey];

    /*
     * 如果正式球員名單已有同一個「班別 + 班號」，
     * 不重複新增，只將報名狀態改成 Allocated。
     */
    if (existingPlayer) {
      registrationSheet
        .getRange(candidate.row, 15)
        .setValue('Allocated');

      results.push({
        studentId: candidate.studentId,
        studentName: candidate.studentName,
        className: candidate.className,
        registrationKey: candidate.registrationKey,
        assignedNumber:
          existingPlayer.AssignedJerseyNumber || '',
        alreadyInFinalPlayers: true
      });

      return;
    }

    var assigned = null;

    for (
      var p = 0;
      p < candidate.preferences.length;
      p++
    ) {
      var preference = String(
        candidate.preferences[p] || ''
      ).trim();

      if (
        preference &&
        !takenNumbers[preference] &&
        !usedThisRun[preference]
      ) {
        assigned = preference;
        break;
      }
    }

    if (!assigned) {
      var nextNumber = 1;

      while (
        takenNumbers[String(nextNumber)] ||
        usedThisRun[String(nextNumber)]
      ) {
        nextNumber++;
      }

      assigned = String(nextNumber);
    }

    usedThisRun[assigned] = true;

    finalPlayerSheet.appendRow([
      candidate.studentId,
      candidate.studentName,
      candidate.className,
      candidate.dob,
      assigned,
      candidate.jerseySize,
      joinDate,
      '',
      'No',
      '',
      '',
      '',
      candidate.academicYear || currentYear
    ]);

    registrationSheet
      .getRange(candidate.row, 15)
      .setValue('Allocated');

    results.push({
      studentId: candidate.studentId,
      studentName: candidate.studentName,
      className: candidate.className,
      registrationKey: candidate.registrationKey,
      assignedNumber: assigned,
      alreadyInFinalPlayers: false
    });
  });

  return {
    ok: true,
    results: results
  };
}

// --------------------------------------------------------------------------
// ADMIN: FINAL PLAYERS
// --------------------------------------------------------------------------

function handleGetFinalPlayers(body, username) {
  var players = sheetToObjects_(
    getSheet_(SHEET_NAMES.FINAL_PLAYERS)
  );

  var statistics = computeAllAttendanceStats_();

  players.forEach(function(player) {
    var key = studentKey_(
      player.StudentID,
      player.Class
    );

    var stat = statistics[key];

    player.studentKey = key;
    player.AttendancePercent = stat
      ? stat.rate
      : null;

    player.JoinDate = normDate_(player.JoinDate);
    player.LeaveDate = normDate_(player.LeaveDate);
    player.DOB = normDate_(player.DOB);
  });

  return {
    ok: true,
    players: players
  };
}

function handleUpdateFinalPlayer(body, username) {
  var studentId = normalizeStudentNumber_(
    body.studentId
  );

  var className = normalizeClass_(
    body.className
  );

  var fields = body.fields || {};

  if (!studentId || !className) {
    return {
      ok: false,
      error: '缺少球員班別或班號'
    };
  }

  var protectedFields = {
    AttendancePercent: true,
    _row: true,
    studentKey: true
  };

  var targetKey = studentKey_(
    studentId,
    className
  );

  var sheet = getSheet_(
    SHEET_NAMES.FINAL_PLAYERS
  );

  var headers = sheet
    .getRange(1, 1, 1, sheet.getLastColumn())
    .getValues()[0];

  var data = sheet
    .getDataRange()
    .getValues();

  for (var r = 1; r < data.length; r++) {
    var existingKey = studentKey_(
      data[r][0],
      data[r][2]
    );

    if (existingKey === targetKey) {
      Object.keys(fields).forEach(function(fieldName) {
        if (protectedFields[fieldName]) {
          return;
        }

        var columnIndex = headers.indexOf(fieldName);

        if (columnIndex < 0) {
          return;
        }

        var value = fields[fieldName];

        if (fieldName === 'Class') {
          value = normalizeClass_(value);
        }

        if (fieldName === 'StudentID') {
          value = normalizeStudentNumber_(value);
        }

        sheet
          .getRange(r + 1, columnIndex + 1)
          .setValue(value);
      });

      return {
        ok: true
      };
    }
  }

  return {
    ok: false,
    error: '找不到此球員'
  };
}

// --------------------------------------------------------------------------
// ADMIN: TOURNAMENT MANAGEMENT
// --------------------------------------------------------------------------

function handleGetTournamentsAdmin(body, username) {
  var tournaments = sheetToObjects_(
    getSheet_(SHEET_NAMES.TOURNAMENT)
  );

  var registrations = sheetToObjects_(
    getSheet_(SHEET_NAMES.TOURNAMENT_REG)
  );

  tournaments.forEach(function(tournament) {
    tournament.CompetitionDate = normDate_(
      tournament.CompetitionDate
    );

    tournament.Deadline = normDate_(
      tournament.Deadline
    );

    tournament.registeredCount =
      registrations.filter(function(registration) {
        return (
          String(registration.TournamentID) ===
            String(tournament.TournamentID) &&
          String(registration.Status) === 'Registered'
        );
      }).length;
  });

  return {
    ok: true,
    tournaments: tournaments
  };
}

function handleCreateTournament(body, username) {
  var data = body.data || {};

  var name = String(data.name || '').trim();
  var competitionDate = normDate_(
    data.competitionDate
  );
  var deadline = normDate_(data.deadline);

  if (!name || !competitionDate || !deadline) {
    return {
      ok: false,
      error: '請填寫必要欄位'
    };
  }

  if (deadline > competitionDate) {
    return {
      ok: false,
      error: '報名截止日期不可遲於比賽日期'
    };
  }

  var maxPlayers = '';

  if (
    data.maxPlayers !== undefined &&
    data.maxPlayers !== null &&
    String(data.maxPlayers).trim() !== ''
  ) {
    maxPlayers = parseInt(data.maxPlayers, 10);

    if (isNaN(maxPlayers) || maxPlayers < 1) {
      return {
        ok: false,
        error: '最多人數必須是大於 0 的整數'
      };
    }
  }

  var tournamentId =
    'T' +
    new Date().getTime() +
    Utilities.getUuid().replace(/-/g, '').substring(0, 6);

  getSheet_(SHEET_NAMES.TOURNAMENT).appendRow([
    tournamentId,
    name,
    String(data.location || '').trim(),
    competitionDate,
    deadline,
    String(data.description || '').trim(),
    maxPlayers,
    'Open',
    getCurrentAcademicYear_()
  ]);

  return {
    ok: true,
    tournamentId: tournamentId
  };
}

function handleUpdateTournament(body, username) {
  var tournamentId = String(
    body.tournamentId || ''
  ).trim();

  var updateData = body.data || {};

  if (!tournamentId) {
    return {
      ok: false,
      error: '缺少賽事編號'
    };
  }

  if (
    updateData.status !== undefined &&
    ['Open', 'Closed'].indexOf(
      String(updateData.status)
    ) === -1
  ) {
    return {
      ok: false,
      error: '無效的賽事狀態'
    };
  }

  var sheet = getSheet_(
    SHEET_NAMES.TOURNAMENT
  );

  var data = sheet
    .getDataRange()
    .getValues();

  for (var r = 1; r < data.length; r++) {
    if (String(data[r][0]) === tournamentId) {
      var rowNumber = r + 1;

      var competitionDate =
        updateData.competitionDate !== undefined
          ? normDate_(updateData.competitionDate)
          : normDate_(data[r][3]);

      var deadline =
        updateData.deadline !== undefined
          ? normDate_(updateData.deadline)
          : normDate_(data[r][4]);

      if (
        competitionDate &&
        deadline &&
        deadline > competitionDate
      ) {
        return {
          ok: false,
          error: '報名截止日期不可遲於比賽日期'
        };
      }

      if (updateData.name !== undefined) {
        sheet.getRange(rowNumber, 2).setValue(
          String(updateData.name).trim()
        );
      }

      if (updateData.location !== undefined) {
        sheet.getRange(rowNumber, 3).setValue(
          String(updateData.location).trim()
        );
      }

      if (updateData.competitionDate !== undefined) {
        sheet.getRange(rowNumber, 4).setValue(
          competitionDate
        );
      }

      if (updateData.deadline !== undefined) {
        sheet.getRange(rowNumber, 5).setValue(
          deadline
        );
      }

      if (updateData.description !== undefined) {
        sheet.getRange(rowNumber, 6).setValue(
          String(updateData.description).trim()
        );
      }

      if (updateData.maxPlayers !== undefined) {
        var maxPlayers = String(
          updateData.maxPlayers
        ).trim();

        if (maxPlayers !== '') {
          maxPlayers = parseInt(maxPlayers, 10);

          if (isNaN(maxPlayers) || maxPlayers < 1) {
            return {
              ok: false,
              error: '最多人數必須是大於 0 的整數'
            };
          }
        }

        sheet.getRange(rowNumber, 7).setValue(
          maxPlayers
        );
      }

      if (updateData.status !== undefined) {
        sheet.getRange(rowNumber, 8).setValue(
          String(updateData.status)
        );
      }

      return {
        ok: true
      };
    }
  }

  return {
    ok: false,
    error: '找不到此賽事'
  };
}

function handleDeleteTournament(body, username) {
  var tournamentId = String(
    body.tournamentId || ''
  ).trim();

  if (!tournamentId) {
    return {
      ok: false,
      error: '缺少賽事編號'
    };
  }

  var sheet = getSheet_(
    SHEET_NAMES.TOURNAMENT
  );

  var data = sheet
    .getDataRange()
    .getValues();

  for (var r = 1; r < data.length; r++) {
    if (String(data[r][0]) === tournamentId) {
      sheet.deleteRow(r + 1);

      return {
        ok: true
      };
    }
  }

  return {
    ok: false,
    error: '找不到此賽事'
  };
}

function handleGetTournamentPlayers(body, username) {
  var tournamentId = String(
    body.tournamentId || ''
  ).trim();

  if (!tournamentId) {
    return {
      ok: false,
      error: '缺少賽事編號'
    };
  }

  var registrations = sheetToObjects_(
    getSheet_(SHEET_NAMES.TOURNAMENT_REG)
  ).filter(function(registration) {
    return (
      String(registration.TournamentID) === tournamentId &&
      String(registration.Status) === 'Registered'
    );
  });

  var finalPlayers = sheetToObjects_(
    getSheet_(SHEET_NAMES.FINAL_PLAYERS)
  );

  var playersByKey = {};

  finalPlayers.forEach(function(player) {
    playersByKey[
      studentKey_(
        player.StudentID,
        player.Class
      )
    ] = player;
  });

  var players = registrations.map(function(registration) {
    var key = studentKey_(
      registration.StudentID,
      registration.Class
    );

    var finalPlayer = playersByKey[key] || {};

    return {
      studentId: registration.StudentID,
      studentName: registration.StudentName,
      className: registration.Class,
      studentKey: key,
      assignedJerseyNumber:
        finalPlayer.AssignedJerseyNumber || '',
      dob: normDate_(finalPlayer.DOB),
      parentConsent:
        finalPlayer.ParentConsent ||
        registration.ParentConsent ||
        'No'
    };
  });

  return {
    ok: true,
    players: players
  };
}

// --------------------------------------------------------------------------
// ADMIN: ATTENDANCE
// --------------------------------------------------------------------------

function handleGetAttendanceRoster(body, username) {
  var date = normDate_(body.date) || todayHK_();

  var finalPlayers = sheetToObjects_(
    getSheet_(SHEET_NAMES.FINAL_PLAYERS)
  );

  var activePlayers = finalPlayers.filter(function(player) {
    return isPlayerActiveOnDate_(player, date);
  });

  var attendanceRows = sheetToObjects_(
    getSheet_(SHEET_NAMES.ATTENDANCE)
  ).filter(function(record) {
    return normDate_(record.AttendanceDate) === date;
  });

  var statusByKey = {};

  attendanceRows.forEach(function(record) {
    var key = studentKey_(
      record.StudentID,
      record.Class
    );

    if (
      VALID_ATTENDANCE_STATUSES[
        String(record.Status)
      ]
    ) {
      statusByKey[key] = String(record.Status);
    }
  });

  var roster = activePlayers.map(function(player) {
    var key = studentKey_(
      player.StudentID,
      player.Class
    );

    return {
      studentId: player.StudentID,
      studentName: player.StudentName,
      className: player.Class,
      studentKey: key,
      jerseyNumber: player.AssignedJerseyNumber,
      status: statusByKey[key] || 'Absent'
    };
  });

  return {
    ok: true,
    date: date,
    roster: roster
  };
}

function handleSaveAttendance(body, username) {
  var date = normDate_(body.date) || todayHK_();
  var records = body.records || [];

  if (!Array.isArray(records)) {
    return {
      ok: false,
      error: '無效的出席紀錄格式'
    };
  }

  var finalPlayers = sheetToObjects_(
    getSheet_(SHEET_NAMES.FINAL_PLAYERS)
  );

  var playersByKey = {};

  finalPlayers.forEach(function(player) {
    playersByKey[
      studentKey_(
        player.StudentID,
        player.Class
      )
    ] = player;
  });

  /*
   * 寫入前先驗證全部紀錄，避免只寫入一部分。
   */
  for (var v = 0; v < records.length; v++) {
    var record = records[v];

    var studentId = normalizeStudentNumber_(
      record.studentId
    );

    var className = normalizeClass_(
      record.className
    );

    var status = String(
      record.status || ''
    ).trim();

    if (!studentId || !className) {
      return {
        ok: false,
        error: '出席紀錄缺少班別或班號'
      };
    }

    if (!VALID_ATTENDANCE_STATUSES[status]) {
      return {
        ok: false,
        error: '無效的出席狀態: ' + status
      };
    }

    var playerKey = studentKey_(
      studentId,
      className
    );

    var player = playersByKey[playerKey];

    if (!player) {
      return {
        ok: false,
        error:
          '找不到球員：' +
          className +
          ' 班 ' +
          studentId +
          ' 號'
      };
    }

    if (!isPlayerActiveOnDate_(player, date)) {
      return {
        ok: false,
        error:
          className +
          ' 班 ' +
          studentId +
          ' 號在此日期不屬於有效球員'
      };
    }
  }

  var attendanceSheet = getSheet_(
    SHEET_NAMES.ATTENDANCE
  );

  var existingData = attendanceSheet
    .getDataRange()
    .getValues();

  var rowByDateAndStudent = {};

  for (var r = 1; r < existingData.length; r++) {
    var existingDate = normDate_(
      existingData[r][0]
    );

    var existingStudentKey = studentKey_(
      existingData[r][1],
      existingData[r][2]
    );

    rowByDateAndStudent[
      existingDate + '::' + existingStudentKey
    ] = r + 1;
  }

  var timestamp = nowHK_();

  records.forEach(function(record) {
    var studentId = normalizeStudentNumber_(
      record.studentId
    );

    var className = normalizeClass_(
      record.className
    );

    var status = String(
      record.status
    ).trim();

    var studentKey = studentKey_(
      studentId,
      className
    );

    var attendanceKey =
      date + '::' + studentKey;

    var existingRow =
      rowByDateAndStudent[attendanceKey];

    if (existingRow) {
      attendanceSheet
        .getRange(existingRow, 3)
        .setValue(className);

      attendanceSheet
        .getRange(existingRow, 4)
        .setValue(status);

      attendanceSheet
        .getRange(existingRow, 5)
        .setValue(timestamp);
    } else {
      /*
       * 正確欄位順序：
       *
       * AttendanceDate
       * StudentID
       * Class
       * Status
       * Timestamp
       */
      attendanceSheet.appendRow([
        date,
        studentId,
        className,
        status,
        timestamp
      ]);
    }
  });

  return {
    ok: true
  };
}

function handleGetAttendanceDates(body, username) {
  var attendanceRows = sheetToObjects_(
    getSheet_(SHEET_NAMES.ATTENDANCE)
  );

  var dates = {};

  attendanceRows.forEach(function(record) {
    var date = normDate_(
      record.AttendanceDate
    );

    if (date) {
      dates[date] = true;
    }
  });

  var dateList = Object.keys(dates)
    .sort()
    .reverse();

  return {
    ok: true,
    dates: dateList
  };
}

// --------------------------------------------------------------------------
// ANNUAL ATTENDANCE STATISTICS
// --------------------------------------------------------------------------

function computeAllAttendanceStats_() {
  var finalPlayers = sheetToObjects_(
    getSheet_(SHEET_NAMES.FINAL_PLAYERS)
  );

  var attendanceRows = sheetToObjects_(
    getSheet_(SHEET_NAMES.ATTENDANCE)
  );

  var trainingDatesMap = {};
  var statusByDateAndStudent = {};

  attendanceRows.forEach(function(record) {
    var date = normDate_(
      record.AttendanceDate
    );

    var status = String(
      record.Status || ''
    ).trim();

    if (!date || !VALID_ATTENDANCE_STATUSES[status]) {
      return;
    }

    var key = studentKey_(
      record.StudentID,
      record.Class
    );

    trainingDatesMap[date] = true;
    statusByDateAndStudent[
      date + '::' + key
    ] = status;
  });

  var trainingDates = Object.keys(
    trainingDatesMap
  ).sort();

  var statistics = {};

  finalPlayers.forEach(function(player) {
    var key = studentKey_(
      player.StudentID,
      player.Class
    );

    var joinDate = normDate_(
      player.JoinDate
    );

    var leaveDate = normDate_(
      player.LeaveDate
    );

    var stat = {
      studentId: player.StudentID,
      studentName: player.StudentName,
      className: player.Class,
      studentKey: key,
      join: joinDate,
      leave: leaveDate,
      present: 0,
      absent: 0,
      leaveCount: 0,
      na: 0,
      total: 0,
      rate: 0
    };

    trainingDates.forEach(function(date) {
      var outsideWindow =
        (joinDate && date < joinDate) ||
        (leaveDate && date > leaveDate);

      if (outsideWindow) {
        stat.na++;
        return;
      }

      var attendanceStatus =
        statusByDateAndStudent[
          date + '::' + key
        ];

      /*
       * 如果該日已有訓練紀錄，而有效球員沒有紀錄，
       * 按系統原有規則視為缺席。
       */
      if (!attendanceStatus) {
        attendanceStatus = 'Absent';
      }

      if (attendanceStatus === 'Present') {
        stat.present++;
      } else if (attendanceStatus === 'Absent') {
        stat.absent++;
      } else if (attendanceStatus === 'Leave') {
        stat.leaveCount++;
      }
    });

    stat.total =
      stat.present +
      stat.absent +
      stat.leaveCount;

    stat.rate = stat.total > 0
      ? Math.round(
          (stat.present / stat.total) * 1000
        ) / 10
      : 0;

    statistics[key] = stat;
  });

  return statistics;
}

function handleGetAnnualStats(body, username) {
  var statistics = computeAllAttendanceStats_();

  var players = Object.keys(statistics)
    .map(function(key) {
      return statistics[key];
    });

  players.sort(function(a, b) {
    if (b.rate !== a.rate) {
      return b.rate - a.rate;
    }

    return String(a.className).localeCompare(
      String(b.className)
    );
  });

  var top3 = players
    .filter(function(player) {
      return player.total > 0;
    })
    .slice(0, 3);

  var lowAttendance = players
    .filter(function(player) {
      return (
        player.total > 0 &&
        player.rate < 70
      );
    })
    .sort(function(a, b) {
      return a.rate - b.rate;
    });

  return {
    ok: true,
    players: players,
    top3: top3,
    lowAttendance: lowAttendance
  };
}

// --------------------------------------------------------------------------
// ADMIN: ACADEMIC YEAR MANAGEMENT
// --------------------------------------------------------------------------

function handleGetCurrentYear(body, username) {
  return {
    ok: true,
    year: getCurrentAcademicYear_()
  };
}

function handleArchiveAcademicYear(body, username) {
  var newYearLabel = String(
    body.newYearLabel || ''
  ).trim();

  if (!newYearLabel) {
    return {
      ok: false,
      error: '請輸入新學年名稱，例如 2026-2027'
    };
  }

  if (!/^\d{4}-\d{4}$/.test(newYearLabel)) {
    return {
      ok: false,
      error: '學年格式不正確，例如：2026-2027'
    };
  }

  var yearParts = newYearLabel.split('-');
  var startYear = parseInt(yearParts[0], 10);
  var endYear = parseInt(yearParts[1], 10);

  if (endYear !== startYear + 1) {
    return {
      ok: false,
      error: '新學年必須是連續年份，例如：2026-2027'
    };
  }

  var spreadsheet = getSS_();
  var oldYear = getCurrentAcademicYear_();
  var backupPrefix = oldYear + '_Backup';

  var sheetsToClear = [
    SHEET_NAMES.REGISTRATION,
    SHEET_NAMES.TOURNAMENT,
    SHEET_NAMES.TOURNAMENT_REG,
    SHEET_NAMES.ATTENDANCE
  ];

  sheetsToClear.forEach(function(sheetName) {
    var sourceSheet = getSheet_(sheetName);
    var backupName =
      backupPrefix + '_' + sheetName;

    var existingBackup =
      spreadsheet.getSheetByName(backupName);

    if (existingBackup) {
      spreadsheet.deleteSheet(existingBackup);
    }

    sourceSheet
      .copyTo(spreadsheet)
      .setName(backupName);

    var lastRow = sourceSheet.getLastRow();

    if (lastRow > 1) {
      sourceSheet
        .getRange(
          2,
          1,
          lastRow - 1,
          sourceSheet.getLastColumn()
        )
        .clearContent();
    }
  });

  /*
   * 正式球員名單只備份，不清空。
   */
  var finalPlayerSheet = getSheet_(
    SHEET_NAMES.FINAL_PLAYERS
  );

  var finalPlayerBackupName =
    backupPrefix +
    '_' +
    SHEET_NAMES.FINAL_PLAYERS;

  var existingFinalPlayerBackup =
    spreadsheet.getSheetByName(
      finalPlayerBackupName
    );

  if (existingFinalPlayerBackup) {
    spreadsheet.deleteSheet(
      existingFinalPlayerBackup
    );
  }

  finalPlayerSheet
    .copyTo(spreadsheet)
    .setName(finalPlayerBackupName);

  setSetting_(
    'CurrentAcademicYear',
    newYearLabel
  );

  return {
    ok: true,
    backupPrefix: backupPrefix,
    newYear: newYearLabel
  };
}
