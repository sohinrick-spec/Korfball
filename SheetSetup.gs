/**
 * ==========================================================================
 * SheetSetup.gs
 * Run initializeSpreadsheet() ONCE from the Apps Script editor to build the
 * full spreadsheet schema (all 6 sheets, headers, and a default admin
 * account). Safe to re-run: it will not duplicate sheets that already
 * exist, and will not overwrite existing data rows.
 * ==========================================================================
 */

function initializeSpreadsheet() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();

  createSheetIfMissing_(ss, 'Registration', [
    'Timestamp', 'StudentID', 'StudentName', 'Class', 'DOB',
    'Preference1', 'Preference2', 'Preference3', 'Preference4', 'Preference5',
    'JerseySize', 'EmergencyContact', 'Phone', 'AcademicYear', 'Status'
  ]);

  createSheetIfMissing_(ss, 'FinalPlayers', [
    'StudentID', 'StudentName', 'Class', 'DOB', 'AssignedJerseyNumber',
    'JerseySize', 'JoinDate', 'LeaveDate', 'ParentConsent',
    'StudentCardCopy', 'HKIDCopy', 'AttendancePercent', 'AcademicYear'
  ]);

  createSheetIfMissing_(ss, 'Tournament', [
    'TournamentID', 'TournamentName', 'Location', 'CompetitionDate', 'Deadline',
    'Description', 'MaxPlayers', 'Status', 'AcademicYear'
  ]);

  createSheetIfMissing_(ss, 'TournamentRegistrations', [
    'TournamentID', 'StudentID', 'StudentName', 'Class', 'ParentConsent',
    'Timestamp', 'Status'
  ]);

  createSheetIfMissing_(ss, 'Admin', ['Username', 'PasswordHash', 'Salt']);

  createSheetIfMissing_(ss, 'Attendance', ['AttendanceDate', 'StudentID', 'Status', 'Timestamp']);

  createSheetIfMissing_(ss, 'Settings', ['Key', 'Value']);

  // Seed a default admin account: username "admin", password "korfball2026"
  // CHANGE THIS PASSWORD IMMEDIATELY AFTER FIRST LOGIN — see README.
  var adminSheet = ss.getSheetByName('Admin');
  if (adminSheet.getLastRow() < 2) {
    var salt = Utilities.getUuid();
    var hash = hashPassword_('korfball2026', salt);
    adminSheet.appendRow(['admin', hash, salt]);
  }

  // Seed current academic year if not already set
  var settingsSheet = ss.getSheetByName('Settings');
  var data = settingsSheet.getDataRange().getValues();
  var hasYear = false;
  for (var i = 1; i < data.length; i++) {
    if (data[i][0] === 'CurrentAcademicYear') hasYear = true;
  }
  if (!hasYear) {
    settingsSheet.appendRow(['CurrentAcademicYear', guessAcademicYear_()]);
  }

  // Remove the default "Sheet1" if it's empty and unused
  var sheet1 = ss.getSheetByName('Sheet1');
  if (sheet1 && sheet1.getLastRow() === 0) ss.deleteSheet(sheet1);

  SpreadsheetApp.getUi().alert('初始化完成！\nInitialization complete. Default admin login: admin / korfball2026 — please change this password.');
}

function createSheetIfMissing_(ss, name, headers) {
  var sheet = ss.getSheetByName(name);
  if (!sheet) {
    sheet = ss.insertSheet(name);
  }
  if (sheet.getLastRow() === 0) {
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    sheet.setFrozenRows(1);
    sheet.getRange(1, 1, 1, headers.length).setFontWeight('bold').setBackground('#1e3a8a').setFontColor('#ffffff');
  }
  return sheet;
}

// yyyy-yyyy+1, using Aug 1 as the HK school-year rollover boundary
function guessAcademicYear_() {
  var now = new Date();
  var tzNow = Utilities.formatDate(now, 'Asia/Hong_Kong', 'yyyy-MM-dd');
  var y = parseInt(tzNow.substring(0, 4), 10);
  var m = parseInt(tzNow.substring(5, 7), 10);
  var startYear = m >= 8 ? y : y - 1;
  return startYear + '-' + (startYear + 1);
}
