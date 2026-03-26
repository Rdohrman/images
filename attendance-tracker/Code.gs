// ============================================================
// ATTENDANCE TRACKER - Google Apps Script
// ============================================================
// SETUP STEPS:
//  1. Create a new Google Sheet and open Extensions > Apps Script
//  2. Paste this file as Code.gs and Page.html as a new HTML file
//  3. Set SPREADSHEET_ID below to your sheet's ID (from the URL)
//  4. Create two sheets named exactly: "Students" and "Attendance"
//     - Students columns:   A=Student ID, B=Name, C=Email, D=Token
//     - Attendance columns: A=Date, B=Student ID, C=Student Name,
//                           D=Status (Present/Tardy/Absent), E=Notes
//  5. Add your students to the Students sheet (leave column D blank)
//  6. From the sheet menu, run Attendance Tools > Generate Student Tokens
//  7. Deploy as a Web App:
//       Deploy > New Deployment > Web App
//       Execute as: Me | Who has access: Anyone
//  8. Copy the deployment URL into WEB_APP_URL below, then re-deploy
//  9. Run Attendance Tools > Create Student Links
//     Share each student's link from the "Student Links" sheet
// ============================================================

const SPREADSHEET_ID = 'YOUR_SPREADSHEET_ID_HERE';
const WEB_APP_URL    = 'YOUR_WEB_APP_URL_HERE';

const ATTENDANCE_SHEET = 'Attendance';
const STUDENTS_SHEET   = 'Students';

// ---------------------------------------------------------------------------
// Web app entry point — called when a student visits their link
// ---------------------------------------------------------------------------
function doGet(e) {
  const token = (e.parameter && e.parameter.token) ? e.parameter.token.trim() : '';

  if (!token) {
    return errorPage('No access token provided. Please use the link sent to you by your instructor.');
  }

  const ss           = SpreadsheetApp.openById(SPREADSHEET_ID);
  const studentsData = ss.getSheetByName(STUDENTS_SHEET).getDataRange().getValues();

  // Locate the student row whose token matches (constant-time safe comparison not needed
  // here since tokens are UUIDs used only for low-stakes academic access)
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
    return errorPage('Invalid or expired access token. Please contact your instructor.');
  }

  // Pull attendance records that belong to this student only
  const attendanceData = ss.getSheetByName(ATTENDANCE_SHEET).getDataRange().getValues();
  const records  = [];
  let absences   = 0;
  let tardies    = 0;
  let present    = 0;
  let totalDays  = 0;

  for (let i = 1; i < attendanceData.length; i++) {
    const row = attendanceData[i];
    // Skip blank rows
    if (!row[0] && !row[1]) continue;

    if (String(row[1]).trim() === student.id) {
      const rawDate = row[0];
      const status  = String(row[3]).trim();
      const notes   = row[4] ? String(row[4]).trim() : '';

      // Format date nicely
      let dateStr = '';
      if (rawDate instanceof Date) {
        dateStr = Utilities.formatDate(rawDate, Session.getScriptTimeZone(), 'MMM d, yyyy');
      } else {
        dateStr = String(rawDate);
      }

      records.push({ date: dateStr, status: status, notes: notes });

      totalDays++;
      const statusLower = status.toLowerCase();
      if (statusLower === 'absent')  absences++;
      else if (statusLower === 'tardy') tardies++;
      else if (statusLower === 'present') present++;
    }
  }

  // Sort records newest-first
  records.sort((a, b) => new Date(b.date) - new Date(a.date));

  const template       = HtmlService.createTemplateFromFile('Page');
  template.student     = student;
  template.records     = records;
  template.absences    = absences;
  template.tardies     = tardies;
  template.present     = present;
  template.totalDays   = totalDays;
  template.generatedAt = Utilities.formatDate(
    new Date(), Session.getScriptTimeZone(), 'MMM d, yyyy \'at\' h:mm a z'
  );

  return template.evaluate()
    .setTitle('Attendance — ' + student.name)
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

// ---------------------------------------------------------------------------
// Triggered from the custom menu: generates a UUID token for each student
// that doesn't already have one
// ---------------------------------------------------------------------------
function generateTokens() {
  const ss           = SpreadsheetApp.getActiveSpreadsheet();
  const sheet        = ss.getSheetByName(STUDENTS_SHEET);
  const data         = sheet.getDataRange().getValues();
  let generated      = 0;

  for (let i = 1; i < data.length; i++) {
    if (!data[i][3]) {
      sheet.getRange(i + 1, 4).setValue(Utilities.getUuid());
      generated++;
    }
  }

  SpreadsheetApp.getUi().alert(
    generated > 0
      ? `Done! Generated tokens for ${generated} student(s). Column D in "${STUDENTS_SHEET}" is now populated.`
      : 'All students already have tokens — nothing to do.'
  );
}

// ---------------------------------------------------------------------------
// Triggered from the custom menu: writes each student's personal link to a
// "Student Links" sheet so you can copy-paste or mail-merge them
// ---------------------------------------------------------------------------
function createStudentLinks() {
  if (WEB_APP_URL === 'YOUR_WEB_APP_URL_HERE') {
    SpreadsheetApp.getUi().alert(
      'Please update WEB_APP_URL in Code.gs with your deployed web app URL, then run this again.'
    );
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
    if (!row[0] && !row[1]) continue; // skip blank rows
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

// ---------------------------------------------------------------------------
// Adds the custom "Attendance Tools" menu when the spreadsheet is opened
// ---------------------------------------------------------------------------
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('Attendance Tools')
    .addItem('1. Generate Student Tokens', 'generateTokens')
    .addItem('2. Create Student Links',    'createStudentLinks')
    .addToUi();
}

// ---------------------------------------------------------------------------
// Helper: returns a plain error HTML page
// ---------------------------------------------------------------------------
function errorPage(message) {
  return HtmlService.createHtmlOutput(
    `<!DOCTYPE html><html><head><meta charset="utf-8">
     <style>body{font-family:sans-serif;display:flex;align-items:center;
     justify-content:center;height:100vh;margin:0;background:#f5f5f5;}
     .box{background:#fff;padding:2rem 3rem;border-radius:8px;
     box-shadow:0 2px 8px rgba(0,0,0,.12);text-align:center;max-width:400px;}
     h2{color:#c0392b;margin-top:0;}p{color:#555;line-height:1.5;}</style>
     </head><body><div class="box"><h2>Access Denied</h2>
     <p>${message}</p></div></body></html>`
  );
}
