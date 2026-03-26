// ============================================================
// ATTENDANCE TRACKER - Google Apps Script
// ============================================================
// SETUP STEPS:
//  1. Create a new Google Sheet and open Extensions > Apps Script
//  2. Paste this file as Code.gs; add Page.html, CheckIn.html, and
//     QRCode.html as HTML files in the same project
//  3. Set SPREADSHEET_ID below to your sheet's ID (from the URL)
//  4. From the sheet menu, run Attendance Tools > Initial Setup
//     (creates Students, Attendance, Sessions, and Config sheets)
//  5. Add your students to the "Students" sheet
//  6. Set your classroom GPS coordinates in the "Config" sheet
//     (right-click your room on Google Maps → copy lat/lng)
//  7. Run Attendance Tools > 1. Generate Student Tokens
//  8. Deploy as a Web App:
//       Deploy > New Deployment > Web App
//       Execute as: Me | Who has access: Anyone
//  9. Copy the deployment URL into WEB_APP_URL below, then re-deploy
//       (Deploy > Manage Deployments > edit existing > New Version > Deploy)
// 10. Run Attendance Tools > 2. Create Student Links
//     Share each student's private link from the "Student Links" sheet
//
// DAILY USAGE (QR check-in):
//  - At the start of each class, run Attendance Tools > Show QR Code
//  - Project or display the QR code; students scan to check in
//  - Students within the geofence are marked Present (or Tardy if late)
//  - Close the session when class ends to prevent late check-ins
// ============================================================

const SPREADSHEET_ID = 'YOUR_SPREADSHEET_ID_HERE';
const WEB_APP_URL    = 'YOUR_WEB_APP_URL_HERE';

const ATTENDANCE_SHEET = 'Attendance';
const STUDENTS_SHEET   = 'Students';
const SESSIONS_SHEET   = 'Sessions';
const CONFIG_SHEET     = 'Config';

// ── Web app entry point ───────────────────────────────────────────────────
// Routes between the student summary view (?token=) and QR check-in (?session=)

function doGet(e) {
  const params  = e.parameter || {};
  const token   = params.token   ? String(params.token).trim()   : '';
  const session = params.session ? String(params.session).trim() : '';

  if (session) return serveCheckIn_(session);
  if (token)   return serveStudentSummary_(token);

  return errorPage_('No valid parameters provided. Use your personal attendance link or scan the class QR code.');
}

// ── Student summary page ──────────────────────────────────────────────────

function serveStudentSummary_(token) {
  const ss           = SpreadsheetApp.openById(SPREADSHEET_ID);
  const studentsData = ss.getSheetByName(STUDENTS_SHEET).getDataRange().getValues();

  let student = null;
  for (let i = 1; i < studentsData.length; i++) {
    if (String(studentsData[i][3]).trim() === token) {
      student = {
        id:    String(studentsData[i][0]).trim(),
        name:  studentsData[i][1],
        email: studentsData[i][2],
      };
      break;
    }
  }

  if (!student) {
    return errorPage_('Invalid or expired access token. Please contact your instructor.');
  }

  const attendanceData = ss.getSheetByName(ATTENDANCE_SHEET).getDataRange().getValues();
  const records = [];
  let absences = 0, tardies = 0, present = 0, totalDays = 0;

  for (let i = 1; i < attendanceData.length; i++) {
    const row = attendanceData[i];
    if (!row[0] && !row[1]) continue;
    if (String(row[1]).trim() !== student.id) continue;

    const status = String(row[3]).trim();
    const notes  = row[4] ? String(row[4]).trim() : '';
    let dateStr  = row[0] instanceof Date
      ? Utilities.formatDate(row[0], Session.getScriptTimeZone(), 'MMM d, yyyy')
      : String(row[0]);

    records.push({ date: dateStr, status, notes });
    totalDays++;
    const s = status.toLowerCase();
    if (s === 'absent')       absences++;
    else if (s === 'tardy')   tardies++;
    else if (s === 'present') present++;
  }

  records.sort((a, b) => new Date(b.date) - new Date(a.date));

  const tpl       = HtmlService.createTemplateFromFile('Page');
  tpl.student     = student;
  tpl.records     = records;
  tpl.absences    = absences;
  tpl.tardies     = tardies;
  tpl.present     = present;
  tpl.totalDays   = totalDays;
  tpl.generatedAt = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "MMM d, yyyy 'at' h:mm a z");

  return tpl.evaluate()
    .setTitle('Attendance — ' + student.name)
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

// ── QR check-in page ──────────────────────────────────────────────────────

function serveCheckIn_(sessionToken) {
  const session = getSessionInfo_(sessionToken);
  const tz      = Session.getScriptTimeZone();

  let sessionDateStr = '';
  let expired        = true;

  if (session) {
    sessionDateStr = Utilities.formatDate(session.startTime, tz, "EEEE, MMMM d, yyyy");
    const config     = getConfig_();
    const durationMs = parseFloat(config['Session Duration Hours'] || 2) * 3_600_000;
    expired = session.status !== 'open' || (Date.now() - session.startTime.getTime() > durationMs);
  }

  const tpl        = HtmlService.createTemplateFromFile('CheckIn');
  tpl.sessionToken = sessionToken;
  tpl.sessionDate  = sessionDateStr;
  tpl.validSession = !!session;
  tpl.expired      = !session || expired;

  return tpl.evaluate()
    .setTitle('Class Check-in')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

// ── Server function called from CheckIn.html via google.script.run ────────
// Returns { success, message, studentName?, status? }

function checkInStudent(data) {
  try {
    const studentId    = String(data.studentId    || '').trim();
    const sessionToken = String(data.sessionToken || '').trim();
    const lat          = parseFloat(data.lat);
    const lon          = parseFloat(data.lon);

    if (!studentId) return { success: false, message: 'Please enter your Student ID.' };

    // 1. Validate session
    const session = getSessionInfo_(sessionToken);
    if (!session) {
      return { success: false, message: 'Invalid check-in session. Please scan the QR code again.' };
    }
    if (session.status !== 'open') {
      return { success: false, message: 'This session has been closed by the instructor.' };
    }
    const config     = getConfig_();
    const durationMs = parseFloat(config['Session Duration Hours'] || 2) * 3_600_000;
    if (Date.now() - session.startTime.getTime() > durationMs) {
      return { success: false, message: 'This check-in session has expired.' };
    }

    // 2. Find student by ID
    const ss           = SpreadsheetApp.openById(SPREADSHEET_ID);
    const studentsData = ss.getSheetByName(STUDENTS_SHEET).getDataRange().getValues();
    let student        = null;
    for (let i = 1; i < studentsData.length; i++) {
      if (String(studentsData[i][0]).trim() === studentId) {
        student = { name: studentsData[i][1], email: studentsData[i][2] };
        break;
      }
    }
    if (!student) {
      return { success: false, message: 'Student ID not found. Double-check your ID and try again.' };
    }

    // 3. Prevent duplicate check-in for this session
    const attendanceSheet = ss.getSheetByName(ATTENDANCE_SHEET);
    const attendanceData  = attendanceSheet.getDataRange().getValues();
    for (let i = 1; i < attendanceData.length; i++) {
      if (String(attendanceData[i][1]).trim() === studentId &&
          String(attendanceData[i][5]).trim() === sessionToken) {
        return { success: false, message: 'You have already checked in for this session.' };
      }
    }

    // 4. Geofence check
    const classLat         = parseFloat(config['Classroom Latitude']  || 0);
    const classLon         = parseFloat(config['Classroom Longitude'] || 0);
    const radius           = parseFloat(config['Radius Meters']       || 100);
    const requireLocation  = String(config['Require Location'] || 'TRUE').toUpperCase() === 'TRUE';
    const locationProvided = !isNaN(lat) && !isNaN(lon);
    const classConfigured  = classLat !== 0 || classLon !== 0;

    if (requireLocation && !locationProvided) {
      return { success: false, message: 'Location access is required. Please allow it and try again.' };
    }

    let distanceNote = '';
    if (locationProvided && classConfigured) {
      const dist = haversineDistance_(lat, lon, classLat, classLon);
      if (dist > radius) {
        return {
          success: false,
          message: `Your location is ${Math.round(dist)}m from the classroom (max ${radius}m). ` +
                   'Make sure you are physically present in class.'
        };
      }
      distanceNote = ` · ${Math.round(dist)}m from class`;
    }

    // 5. Present vs Tardy based on how late they are
    const tardyAfterMin  = parseFloat(config['Tardy After Minutes'] || 10);
    const tardyThreshold = session.startTime.getTime() + tardyAfterMin * 60_000;
    const status         = Date.now() > tardyThreshold ? 'Tardy' : 'Present';

    // 6. Append row to Attendance sheet
    // Columns: Date | Student ID | Student Name | Status | Notes | Session Token
    attendanceSheet.appendRow([
      new Date(),
      studentId,
      student.name,
      status,
      'QR check-in' + distanceNote,
      sessionToken
    ]);

    return {
      success:     true,
      studentName: student.name,
      status,
      message:     `Welcome, ${student.name}! You are marked ${status}.`
    };

  } catch (err) {
    Logger.log('checkInStudent error: ' + err);
    return { success: false, message: 'A server error occurred. Please try again or see your instructor.' };
  }
}

// ── Session management ────────────────────────────────────────────────────

function getSessionInfo_(token) {
  const ss    = SpreadsheetApp.openById(SPREADSHEET_ID);
  const sheet = ss.getSheetByName(SESSIONS_SHEET);
  if (!sheet) return null;

  const data = sheet.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][1]).trim() === token) {
      return {
        date:      data[i][0],
        token:     data[i][1],
        startTime: data[i][2] instanceof Date ? data[i][2] : new Date(data[i][2]),
        status:    String(data[i][3]).trim().toLowerCase(),
        row:       i + 1
      };
    }
  }
  return null;
}

// Returns the token for an existing open session today, or creates a new one
function createOrGetTodaySession_() {
  const ss  = SpreadsheetApp.openById(SPREADSHEET_ID);
  let sheet = ss.getSheetByName(SESSIONS_SHEET);

  if (!sheet) {
    sheet = ss.insertSheet(SESSIONS_SHEET);
    sheet.getRange(1, 1, 1, 4).setValues([['Date', 'Session Token', 'Start Time', 'Status']]);
    sheet.getRange(1, 1, 1, 4).setFontWeight('bold');
    sheet.setColumnWidth(2, 290);
  }

  const tz    = Session.getScriptTimeZone();
  const today = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd');
  const data  = sheet.getDataRange().getValues();

  // Return the most recent open session for today
  for (let i = data.length - 1; i >= 1; i--) {
    const rowDate = data[i][0] instanceof Date
      ? Utilities.formatDate(data[i][0], tz, 'yyyy-MM-dd')
      : String(data[i][0]).substring(0, 10);
    if (rowDate === today && String(data[i][3]).trim().toLowerCase() === 'open') {
      return String(data[i][1]).trim();
    }
  }

  // No open session today — create one
  const token = Utilities.getUuid();
  const now   = new Date();
  sheet.appendRow([now, token, now, 'open']);
  return token;
}

// ── Menu actions ──────────────────────────────────────────────────────────

function showSessionQR() {
  if (WEB_APP_URL === 'YOUR_WEB_APP_URL_HERE') {
    SpreadsheetApp.getUi().alert(
      'Web app URL not set.\n\n' +
      'Please deploy the script as a Web App first, then paste the URL\n' +
      'into WEB_APP_URL at the top of Code.gs and re-deploy.'
    );
    return;
  }

  const token      = createOrGetTodaySession_();
  const checkInUrl = WEB_APP_URL + '?session=' + token;
  const tz         = Session.getScriptTimeZone();

  const tpl        = HtmlService.createTemplateFromFile('QRCode');
  tpl.checkInUrl   = checkInUrl;
  tpl.sessionDate  = Utilities.formatDate(new Date(), tz, "EEEE, MMMM d, yyyy");
  tpl.sessionToken = token;

  SpreadsheetApp.getUi().showModalDialog(
    tpl.evaluate().setWidth(420).setHeight(510),
    "Today's Check-in QR Code"
  );
}

function closeSession() {
  const ss    = SpreadsheetApp.openById(SPREADSHEET_ID);
  const sheet = ss.getSheetByName(SESSIONS_SHEET);
  if (!sheet) { SpreadsheetApp.getUi().alert('No Sessions sheet found.'); return; }

  const tz    = Session.getScriptTimeZone();
  const today = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd');
  const data  = sheet.getDataRange().getValues();
  let closed  = 0;

  for (let i = 1; i < data.length; i++) {
    const rowDate = data[i][0] instanceof Date
      ? Utilities.formatDate(data[i][0], tz, 'yyyy-MM-dd')
      : String(data[i][0]).substring(0, 10);
    if (rowDate === today && String(data[i][3]).trim().toLowerCase() === 'open') {
      sheet.getRange(i + 1, 4).setValue('closed');
      closed++;
    }
  }

  SpreadsheetApp.getUi().alert(
    closed > 0
      ? `Closed ${closed} session(s) for today. Students can no longer check in.`
      : "No open sessions found for today."
  );
}

function setupSheets() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const ui = SpreadsheetApp.getUi();

  // Students
  if (!ss.getSheetByName(STUDENTS_SHEET)) {
    const s = ss.insertSheet(STUDENTS_SHEET);
    s.getRange(1, 1, 1, 4).setValues([['Student ID', 'Name', 'Email', 'Token']]);
    s.getRange(1, 1, 1, 4).setFontWeight('bold');
    s.autoResizeColumns(1, 4);
  }

  // Attendance — column F added for session token (QR check-ins)
  if (!ss.getSheetByName(ATTENDANCE_SHEET)) {
    const a = ss.insertSheet(ATTENDANCE_SHEET);
    a.getRange(1, 1, 1, 6).setValues([
      ['Date', 'Student ID', 'Student Name', 'Status', 'Notes', 'Session Token']
    ]);
    a.getRange(1, 1, 1, 6).setFontWeight('bold');
    a.setColumnWidth(6, 290);
  }

  // Sessions
  if (!ss.getSheetByName(SESSIONS_SHEET)) {
    const s = ss.insertSheet(SESSIONS_SHEET);
    s.getRange(1, 1, 1, 4).setValues([['Date', 'Session Token', 'Start Time', 'Status']]);
    s.getRange(1, 1, 1, 4).setFontWeight('bold');
    s.setColumnWidth(2, 290);
  }

  // Config
  if (!ss.getSheetByName(CONFIG_SHEET)) {
    const c = ss.insertSheet(CONFIG_SHEET);
    c.getRange(1, 1, 1, 2).setValues([['Setting', 'Value']]);
    c.getRange(1, 1, 1, 2).setFontWeight('bold');
    c.getRange(2, 1, 6, 2).setValues([
      ['Classroom Latitude',    '0'],
      ['Classroom Longitude',   '0'],
      ['Radius Meters',         '100'],
      ['Tardy After Minutes',   '10'],
      ['Session Duration Hours','2'],
      ['Require Location',      'TRUE'],
    ]);
    c.autoResizeColumns(1, 2);
  }

  ui.alert(
    'Setup complete! Sheets created.\n\n' +
    'Next steps:\n' +
    '1. Add students to the "Students" sheet\n' +
    '2. Set your classroom lat/lng in the "Config" sheet\n' +
    '   (Google Maps → right-click classroom → copy coordinates)\n' +
    '3. Run "1. Generate Student Tokens"\n' +
    '4. Deploy as a web app and update WEB_APP_URL in Code.gs\n' +
    '5. Run "2. Create Student Links"\n\n' +
    'For QR check-in: start each class with "Show QR Code for Today\'s Class"'
  );
}

function generateTokens() {
  const ss    = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(STUDENTS_SHEET);
  const data  = sheet.getDataRange().getValues();
  let generated = 0;

  for (let i = 1; i < data.length; i++) {
    if (!data[i][3]) {
      sheet.getRange(i + 1, 4).setValue(Utilities.getUuid());
      generated++;
    }
  }

  SpreadsheetApp.getUi().alert(
    generated > 0
      ? `Done! Generated tokens for ${generated} student(s).`
      : 'All students already have tokens — nothing to do.'
  );
}

function createStudentLinks() {
  if (WEB_APP_URL === 'YOUR_WEB_APP_URL_HERE') {
    SpreadsheetApp.getUi().alert('Please update WEB_APP_URL in Code.gs first.');
    return;
  }

  const ss           = SpreadsheetApp.getActiveSpreadsheet();
  const studentsData = ss.getSheetByName(STUDENTS_SHEET).getDataRange().getValues();

  let linksSheet = ss.getSheetByName('Student Links');
  if (!linksSheet) {
    linksSheet = ss.insertSheet('Student Links');
  } else {
    linksSheet.clearContents();
  }

  linksSheet.getRange(1, 1, 1, 3).setValues([['Student ID', 'Student Name', 'Personal Attendance Link']]);
  linksSheet.getRange(1, 1, 1, 3).setFontWeight('bold');

  const rows = [];
  for (let i = 1; i < studentsData.length; i++) {
    const row = studentsData[i];
    if (!row[0] && !row[1]) continue;
    const token = row[3];
    if (!token) continue;
    rows.push([row[0], row[1], WEB_APP_URL + '?token=' + token]);
  }

  if (rows.length > 0) {
    linksSheet.getRange(2, 1, rows.length, 3).setValues(rows);
    linksSheet.autoResizeColumns(1, 3);
  }

  SpreadsheetApp.getUi().alert(
    `Done! Links for ${rows.length} student(s) written to the "Student Links" sheet.`
  );
}

// ── Custom menu ───────────────────────────────────────────────────────────

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('Attendance Tools')
    .addItem('Show QR Code for Today\'s Class', 'showSessionQR')
    .addItem('Close Today\'s Session',           'closeSession')
    .addSeparator()
    .addItem('Initial Setup (create sheets)',    'setupSheets')
    .addItem('1. Generate Student Tokens',       'generateTokens')
    .addItem('2. Create Student Links',          'createStudentLinks')
    .addToUi();
}

// ── Helpers ───────────────────────────────────────────────────────────────

function getConfig_() {
  const ss    = SpreadsheetApp.openById(SPREADSHEET_ID);
  const sheet = ss.getSheetByName(CONFIG_SHEET);
  if (!sheet) return {};
  const data   = sheet.getDataRange().getValues();
  const config = {};
  for (let i = 1; i < data.length; i++) {
    if (data[i][0]) config[String(data[i][0]).trim()] = data[i][1];
  }
  return config;
}

// Haversine formula — returns distance in metres between two lat/lon points
function haversineDistance_(lat1, lon1, lat2, lon2) {
  const R    = 6_371_000;
  const phi1 = lat1 * Math.PI / 180;
  const phi2 = lat2 * Math.PI / 180;
  const dphi = (lat2 - lat1) * Math.PI / 180;
  const dlam = (lon2 - lon1) * Math.PI / 180;
  const a    = Math.sin(dphi / 2) ** 2 +
               Math.cos(phi1) * Math.cos(phi2) * Math.sin(dlam / 2) ** 2;
  return R * 2 * Math.atan2(Math.sqrt(a), Math.sqrt(1 - a));
}

function errorPage_(message) {
  return HtmlService.createHtmlOutput(
    `<!DOCTYPE html><html><head><meta charset="utf-8">
     <style>body{font-family:sans-serif;display:flex;align-items:center;
     justify-content:center;height:100vh;margin:0;background:#f5f5f5;}
     .box{background:#fff;padding:2rem 3rem;border-radius:8px;
     box-shadow:0 2px 8px rgba(0,0,0,.12);text-align:center;max-width:400px;}
     h2{color:#c0392b;margin-top:0;}p{color:#555;line-height:1.5;}</style>
     </head><body><div class="box"><h2>Error</h2>
     <p>${message}</p></div></body></html>`
  );
}
