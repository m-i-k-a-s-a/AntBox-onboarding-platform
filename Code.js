// ============================================================
// ANTBOX - Employee Onboarding & QR Identity Platform
// Code.gs - Main Backend
// ============================================================

const SHEET_NAME = 'Employees';
const PHOTOS_FOLDER = 'Employee_Photos';
const QRS_FOLDER = 'Employee_QRs';

const ALLOWED_USERS = [
  { email: 'admin@antbox.com',   password: 'Admin@2024',   name: 'Admin User',   role: 'Admin' },
  { email: 'hr@antbox.com',      password: 'HR@2024',      name: 'HR Manager',   role: 'HR Manager' },
  { email: 'manager@antbox.com', password: 'Manager@2024', name: 'Team Manager', role: 'Manager' }
];

// ============================================================
// WEB APP ENTRY
// ============================================================

function doGet(e) {
  const page = (e && e.parameter && e.parameter.page) ? e.parameter.page : 'login';

  if (page === 'login') {
    return HtmlService.createHtmlOutputFromFile('Login')
      .setTitle('Antbox — Login')
      .addMetaTag('viewport', 'width=device-width, initial-scale=1')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
  }

  if (page === 'members') {
    return HtmlService.createHtmlOutputFromFile('Members')
      .setTitle('Antbox — All Members')
      .addMetaTag('viewport', 'width=device-width, initial-scale=1')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
  }

  if (page === 'dashboard') {
    return HtmlService.createHtmlOutputFromFile('Dashboard')
      .setTitle('Antbox — Onboard Member')
      .addMetaTag('viewport', 'width=device-width, initial-scale=1')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
  }

  if (page === 'attendance') {
    return HtmlService.createHtmlOutputFromFile('Attendance')
      .setTitle('Antbox — Attendance')
      .addMetaTag('viewport', 'width=device-width, initial-scale=1')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
  }

  // ── NEW: Document Automation Center ──────────────────────
  if (page === 'documents') {
    return HtmlService.createHtmlOutputFromFile('Documents')
      .setTitle('Antbox — Document Center')
      .addMetaTag('viewport', 'width=device-width, initial-scale=1')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
  }

  // Fallback
  return HtmlService.createHtmlOutputFromFile('Login')
    .setTitle('Antbox — Login')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

// ============================================================
// AUTH
// ============================================================

function loginUser(email, password) {
  const user = ALLOWED_USERS.find(u => u.email === email && u.password === password);
  if (!user) return { success: false, message: 'Invalid email or password.' };

  const token = Utilities.getUuid();
  const sessionData = JSON.stringify({ email: user.email, name: user.name, role: user.role, token: token });
  PropertiesService.getScriptProperties().setProperty('session_' + token, sessionData);
  PropertiesService.getScriptProperties().setProperty('sessionUser', sessionData);

  const scriptUrl = ScriptApp.getService().getUrl();
  return { success: true, scriptUrl: scriptUrl, user: { name: user.name, email: user.email, role: user.role } };
}

function logoutUser() {
  PropertiesService.getScriptProperties().deleteProperty('sessionUser');
  const scriptUrl = ScriptApp.getService().getUrl();
  return { success: true, scriptUrl: scriptUrl };
}

function getSessionUser() {
  const raw = PropertiesService.getScriptProperties().getProperty('sessionUser');
  if (!raw) return null;
  try { return JSON.parse(raw); } catch (e) { return null; }
}

// ============================================================
// SPREADSHEET
// ============================================================

function getSpreadsheetId() {
  const props = PropertiesService.getScriptProperties();
  let ssId = props.getProperty('SPREADSHEET_ID');
  if (!ssId) {
    const ss = SpreadsheetApp.create('Antbox - Employee Database');
    ssId = ss.getId();
    props.setProperty('SPREADSHEET_ID', ssId);
    Logger.log('Created new spreadsheet: ' + ssId);
  }
  return ssId;
}

function getOrCreateSheet() {
  const ssId = getSpreadsheetId();
  const ss = SpreadsheetApp.openById(ssId);
  let sheet = ss.getSheetByName(SHEET_NAME);

  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NAME);
    const headers = [
      'Employee ID', 'Full Name', 'Email', 'Phone', 'Department',
      'Designation', 'Joining Date', 'Employment Type', 'Shift',
      'QR Token', 'QR File ID', 'Photo File ID', 'Created At'
    ];
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    sheet.getRange(1, 1, 1, headers.length)
      .setBackground('#8B5CF6')
      .setFontColor('#ffffff')
      .setFontWeight('bold');
    sheet.setFrozenRows(1);
    Logger.log('Created Employees sheet');
  }
  return sheet;
}

// ============================================================
// GOOGLE DRIVE FOLDER SETUP
// ============================================================

function getOrCreateFolder(folderName) {
  const props = PropertiesService.getScriptProperties();
  const key = 'FOLDER_' + folderName;
  let folderId = props.getProperty(key);

  if (folderId) {
    try { return DriveApp.getFolderById(folderId); } catch (e) { folderId = null; }
  }

  const folders = DriveApp.getFoldersByName(folderName);
  let folder;
  if (folders.hasNext()) {
    folder = folders.next();
  } else {
    folder = DriveApp.createFolder(folderName);
  }
  props.setProperty(key, folder.getId());
  return folder;
}

// ============================================================
// EMPLOYEE ID & TOKEN GENERATION
// ============================================================

function generateEmployeeId() {
  try {
    const sheet = getOrCreateSheet();
    const lastRow = sheet.getLastRow();
    const year = new Date().getFullYear();
    const num = String(lastRow).padStart(4, '0');
    return 'EMP-' + year + '-' + num;
  } catch (e) {
    Logger.log('generateEmployeeId error: ' + e.message);
    const year = new Date().getFullYear();
    return 'EMP-' + year + '-0001';
  }
}

function generateQRToken() {
  const chars = 'ABCDEFGHIJKLMNOPQRSTUVWXYZ0123456789';
  const seg = () => Array.from({ length: 4 }, () => chars[Math.floor(Math.random() * chars.length)]).join('');
  return seg() + '-' + seg() + '-' + seg();
}

// ============================================================
// QR CODE GENERATION
// ============================================================

function generateQRImage(employeeId, qrToken) {
  const qrData = encodeURIComponent(JSON.stringify({ id: employeeId, token: qrToken }));
  const qrUrl = 'https://api.qrserver.com/v1/create-qr-code/?size=300x300&data=' + qrData + '&color=1a1a2e&bgcolor=ffffff&margin=10';

  const response = UrlFetchApp.fetch(qrUrl);
  const blob = response.getBlob().setName('QR_' + employeeId + '.png');

  const folder = getOrCreateFolder(QRS_FOLDER);
  const file = folder.createFile(blob);
  file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  return file.getId();
}

// ============================================================
// PHOTO UPLOAD
// ============================================================

function uploadPhoto(base64Data, employeeId, mimeType) {
  try {
    const decoded = Utilities.base64Decode(base64Data);
    const blob = Utilities.newBlob(decoded, mimeType, 'Photo_' + employeeId);
    const folder = getOrCreateFolder(PHOTOS_FOLDER);
    const file = folder.createFile(blob);
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    return { success: true, fileId: file.getId() };
  } catch (e) {
    return { success: false, error: e.message };
  }
}

// ============================================================
// ONBOARD EMPLOYEE
// ============================================================

function onboardEmployee(formData) {
  try {
    const sheet = getOrCreateSheet();
    const employeeId = generateEmployeeId();
    const qrToken = generateQRToken();
    const createdAt = new Date().toISOString();

    let photoFileId = '';
    if (formData.photoBase64 && formData.photoMime) {
      const photoResult = uploadPhoto(formData.photoBase64, employeeId, formData.photoMime);
      if (photoResult.success) photoFileId = photoResult.fileId;
    }

    let qrFileId = '';
    try {
      qrFileId = generateQRImage(employeeId, qrToken);
    } catch (e) {
      Logger.log('QR generation failed: ' + e.message);
    }

    sheet.appendRow([
      employeeId,
      formData.fullName,
      formData.email,
      formData.phone,
      formData.department,
      formData.designation,
      formData.joiningDate,
      formData.employmentType,
      formData.shift,
      qrToken,
      qrFileId,
      photoFileId,
      createdAt
    ]);

    try {
      sendWelcomeEmail(formData.email, formData.fullName, employeeId, qrToken, qrFileId);
    } catch (e) {
      Logger.log('Email failed: ' + e.message);
    }

    return {
      success: true,
      employeeId: employeeId,
      qrToken: qrToken,
      qrFileId: qrFileId,
      photoFileId: photoFileId,
      message: formData.fullName + ' has been successfully onboarded!'
    };
  } catch (e) {
    Logger.log('onboardEmployee error: ' + e.message);
    return { success: false, error: e.message };
  }
}

// ============================================================
// EMAIL
// ============================================================

function sendWelcomeEmail(toEmail, fullName, employeeId, qrToken, qrFileId) {
  const qrImageUrl = qrFileId ? 'https://drive.google.com/uc?id=' + qrFileId : '';
  const firstName = fullName.split(' ')[0];
  const subject = 'Welcome to the Team, ' + firstName + '! 🐜 Your Antbox ID is Ready';

  const htmlBody = `
<!DOCTYPE html>
<html>
<head>
<meta charset="UTF-8">
<style>
  * { margin: 0; padding: 0; box-sizing: border-box; }
  body { font-family: 'Segoe UI', Arial, sans-serif; background: #f5f3ff; }
  .wrapper { max-width: 600px; margin: 40px auto; background: #ffffff; border-radius: 24px; overflow: hidden; box-shadow: 0 20px 60px rgba(139,92,246,0.15); }
  .header { background: linear-gradient(135deg, #8B5CF6 0%, #6D28D9 100%); padding: 48px 40px; text-align: center; }
  .header h1 { color: #fff; font-size: 32px; font-weight: 800; }
  .header p { color: rgba(255,255,255,0.8); margin-top: 8px; font-size: 16px; }
  .ant-emoji { font-size: 40px; margin-bottom: 16px; display: block; }
  .body { padding: 48px 40px; }
  .greeting { font-size: 22px; font-weight: 700; color: #1a1a2e; margin-bottom: 16px; }
  .text { color: #64748b; line-height: 1.7; font-size: 15px; margin-bottom: 24px; }
  .id-card { background: #faf5ff; border: 2px solid #e9d5ff; border-radius: 16px; padding: 28px; margin: 28px 0; }
  .id-card h3 { color: #8B5CF6; font-size: 12px; font-weight: 700; text-transform: uppercase; letter-spacing: 2px; margin-bottom: 20px; }
  .id-row { display: flex; justify-content: space-between; margin-bottom: 12px; border-bottom: 1px solid #e9d5ff; padding-bottom: 12px; }
  .id-row:last-child { border-bottom: none; margin-bottom: 0; padding-bottom: 0; }
  .id-label { color: #94a3b8; font-size: 13px; }
  .id-value { color: #1a1a2e; font-weight: 700; font-size: 14px; font-family: monospace; background: #ede9fe; padding: 2px 10px; border-radius: 6px; }
  .qr-section { text-align: center; margin: 32px 0; }
  .qr-section img { width: 180px; height: 180px; border-radius: 16px; border: 3px solid #e9d5ff; }
  .footer { background: #faf5ff; padding: 32px 40px; text-align: center; }
  .footer p { color: #94a3b8; font-size: 13px; line-height: 1.6; }
  .footer .brand { color: #8B5CF6; font-weight: 700; font-size: 16px; margin-bottom: 8px; display: block; }
</style>
</head>
<body>
<div class="wrapper">
  <div class="header">
    <span class="ant-emoji">🐜</span>
    <h1>Welcome to Antbox!</h1>
    <p>Your onboarding is complete. You're officially part of the colony.</p>
  </div>
  <div class="body">
    <div class="greeting">Hey ${firstName}, welcome aboard! 🎉</div>
    <p class="text">We're thrilled to have you join the Antbox family. Your employee profile has been created and your unique QR identity is ready.</p>
    <div class="id-card">
      <h3>🪪 Your Employee Identity</h3>
      <div class="id-row"><span class="id-label">Full Name</span><span class="id-value">${fullName}</span></div>
      <div class="id-row"><span class="id-label">Employee ID</span><span class="id-value">${employeeId}</span></div>
      <div class="id-row"><span class="id-label">QR Token</span><span class="id-value">${qrToken}</span></div>
      <div class="id-row"><span class="id-label">Email</span><span class="id-value">${toEmail}</span></div>
    </div>
    ${qrImageUrl ? '<div class="qr-section"><img src="' + qrImageUrl + '" alt="Your QR Code" /><p style="color:#94a3b8;font-size:13px;margin-top:12px;">📱 Your Personal QR Code</p></div>' : ''}
  </div>
  <div class="footer">
    <span class="brand">🐜 Antbox</span>
    <p>Build. Collaborate. Grow.<br>© ${new Date().getFullYear()} Antbox. All rights reserved.</p>
  </div>
</div>
</body>
</html>`;

  GmailApp.sendEmail(
    toEmail,
    subject,
    'Welcome to Antbox, ' + fullName + '! Your Employee ID is ' + employeeId + ' and QR Token is ' + qrToken + '.',
    { htmlBody: htmlBody, name: 'Antbox HR Platform', replyTo: 'hr@antbox.com' }
  );
}

// ============================================================
// GET ALL EMPLOYEES
// ============================================================

function getAllEmployees() {
  try {
    const sheet = getOrCreateSheet();
    const lastRow = sheet.getLastRow();

    Logger.log('getAllEmployees: lastRow = ' + lastRow);

    if (lastRow < 2) {
      return { success: true, employees: [] };
    }

    const data = sheet.getRange(2, 1, lastRow - 1, 13).getValues();
    const employees = data
      .filter(function(row) { return row[0] !== '' && row[0] != null; })
      .map(function(row) {
        return {
          employeeId:     String(row[0] || ''),
          fullName:       String(row[1] || ''),
          email:          String(row[2] || ''),
          phone:          String(row[3] || ''),
          department:     String(row[4] || ''),
          designation:    String(row[5] || ''),
          joiningDate:    row[6] ? String(row[6]) : '',
          employmentType: String(row[7] || ''),
          shift:          String(row[8] || ''),
          qrToken:        String(row[9] || ''),
          qrFileId:       String(row[10] || ''),
          photoFileId:    String(row[11] || ''),
          createdAt:      row[12] ? String(row[12]) : ''
        };
      });

    Logger.log('getAllEmployees: returning ' + employees.length + ' employees');
    return { success: true, employees: employees };

  } catch (e) {
    Logger.log('getAllEmployees error: ' + e.message + '\n' + e.stack);
    return { success: false, error: e.message };
  }
}

// ============================================================
// DELETE EMPLOYEE
// ============================================================

function deleteEmployee(employeeId) {
  try {
    const sheet = getOrCreateSheet();
    const lastRow = sheet.getLastRow();
    if (lastRow < 2) return { success: false, error: 'No employees found.' };

    const data = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
    let rowIndex = -1;
    for (let i = 0; i < data.length; i++) {
      if (String(data[i][0]) === String(employeeId)) {
        rowIndex = i + 2;
        break;
      }
    }

    if (rowIndex === -1) return { success: false, error: 'Employee not found.' };

    const rowData = sheet.getRange(rowIndex, 1, 1, 13).getValues()[0];
    const qrFileId    = String(rowData[10] || '');
    const photoFileId = String(rowData[11] || '');

    try { if (qrFileId)    DriveApp.getFileById(qrFileId).setTrashed(true); }    catch (e) { Logger.log('QR delete failed: ' + e.message); }
    try { if (photoFileId) DriveApp.getFileById(photoFileId).setTrashed(true); } catch (e) { Logger.log('Photo delete failed: ' + e.message); }

    sheet.deleteRow(rowIndex);
    Logger.log('Deleted employee: ' + employeeId);
    return { success: true, message: 'Employee deleted successfully.' };

  } catch (e) {
    Logger.log('deleteEmployee error: ' + e.message);
    return { success: false, error: e.message };
  }
}

// ============================================================
// UTILITIES
// ============================================================

function getFileUrl(fileId) {
  if (!fileId) return null;
  return 'https://drive.google.com/uc?id=' + fileId;
}

function getScriptUrl() {
  return ScriptApp.getService().getUrl();
}

// ============================================================
// ONE-TIME SETUP
// ============================================================

function setupAntbox() {
  try {
    const sheet = getOrCreateSheet();
    const ssId = getSpreadsheetId();
    Logger.log('✅ Setup complete. Spreadsheet ID: ' + ssId);
    Logger.log('✅ Sheet name: ' + sheet.getName());
    return 'Setup complete. Spreadsheet ID: ' + ssId;
  } catch (e) {
    Logger.log('❌ Setup failed: ' + e.message);
    return 'Setup failed: ' + e.message;
  }
}

// ============================================================
// ATTENDANCE SHEET SETUP
// ============================================================

function getOrCreateAttendanceSheet() {
  const ssId = getSpreadsheetId();
  const ss = SpreadsheetApp.openById(ssId);
  const sheetName = 'Attendance';
  let sheet = ss.getSheetByName(sheetName);
  if (!sheet) {
    sheet = ss.insertSheet(sheetName);
    const headers = ['Employee ID', 'Full Name', 'Department', 'Designation', 'Date', 'Time', 'Punch', 'Marked At'];
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    sheet.getRange(1, 1, 1, headers.length)
      .setBackground('#10B981').setFontColor('#ffffff').setFontWeight('bold');
    sheet.setFrozenRows(1);
    Logger.log('Created Attendance sheet');
  }
  return sheet;
}

// ============================================================
// MARK ATTENDANCE
// ============================================================

function markAttendance(employeeId, qrToken) {
  try {
    const empSheet = getOrCreateSheet();
    const lastRow  = empSheet.getLastRow();
    if (lastRow < 2) return { success: false, error: 'No employees found in database.' };

    const data = empSheet.getRange(2, 1, lastRow - 1, 13).getValues();
    const empRow = data.find(function(row) { return String(row[0]) === String(employeeId); });

    if (!empRow) return { success: false, error: 'Employee ID not found in database.' };

    if (qrToken && empRow[9] && String(empRow[9]) !== String(qrToken)) {
      return { success: false, error: 'QR token mismatch. This QR code does not match the employee.' };
    }

    var employee = {
      employeeId:  String(empRow[0]),
      fullName:    String(empRow[1]),
      email:       String(empRow[2]),
      department:  String(empRow[4]),
      designation: String(empRow[5])
    };

    var tz       = Session.getScriptTimeZone();
    var today    = new Date();
    var todayStr = Utilities.formatDate(today, tz, 'yyyy-MM-dd');
    // Prefix with apostrophe so Sheets stores as plain text, not a Date object
    var todayCell = "'" + todayStr;
    var timeStr  = Utilities.formatDate(today, tz, 'hh:mm a');
    // Prefix time too so Sheets never converts it to a Date
    var timeCell = "'" + timeStr;

    var attSheet = getOrCreateAttendanceSheet();
    var attLast  = attSheet.getLastRow();

    // Determine last punch type for this employee today (IN or OUT)
    var lastPunch = null;
    if (attLast >= 2) {
      var attData = attSheet.getRange(2, 1, attLast - 1, 7).getValues();
      // Find all rows for this employee today
      var todayRows = attData.filter(function(row) {
        if (!row[0]) return false;
        var cell = row[4];
        var cellStr = (cell instanceof Date)
          ? Utilities.formatDate(cell, tz, 'yyyy-MM-dd')
          : String(cell).replace(/^'/, '').substring(0, 10);
        return String(row[0]) === String(employeeId) && cellStr === todayStr;
      });
      if (todayRows.length > 0) {
        // Last punch is stored in column 7 (index 6)
        lastPunch = String(todayRows[todayRows.length - 1][6] || 'IN');
      }
    }

    // Toggle: if last punch was IN → now OUT, if OUT or no record → now IN
    var punch = (!lastPunch || lastPunch === 'OUT') ? 'IN' : 'OUT';

    attSheet.appendRow([
      employee.employeeId,
      employee.fullName,
      employee.department,
      employee.designation,
      todayCell,
      timeCell,
      punch,
      today.toISOString()
    ]);
    Logger.log('Attendance ' + punch + ': ' + employeeId + ' at ' + timeStr);

    return {
      success:  true,
      employee: employee,
      time:     timeStr,
      date:     todayStr,
      punch:    punch,
      alreadyMarked: false
    };

  } catch (e) {
    Logger.log('markAttendance ERROR: ' + e.message);
    return { success: false, error: e.message };
  }
}

// ============================================================
// GET TODAY'S ATTENDANCE
// ============================================================

function getTodayAttendance() {
  try {
    var sheet = getOrCreateAttendanceSheet();
    var lastRow = sheet.getLastRow();
    if (lastRow < 2) return { success: true, records: [] };

    var tz       = Session.getScriptTimeZone();
    var today    = new Date();
    var todayStr = Utilities.formatDate(today, tz, 'yyyy-MM-dd');

    // Read 8 columns (added Punch col between Time and Marked At)
    var numCols = sheet.getLastColumn();
    var cols    = Math.max(numCols, 7);
    var data = sheet.getRange(2, 1, lastRow - 1, cols).getValues();

    var records = data
      .filter(function(row) {
        if (!row[0]) return false;
        var cell = row[4];
        // Strip leading apostrophe we prepend, handle Date objects too
        var cellStr = (cell instanceof Date)
          ? Utilities.formatDate(cell, tz, 'yyyy-MM-dd')
          : String(cell).replace(/^'/, '').substring(0, 10);
        return cellStr === todayStr;
      })
      .map(function(row) {
        // time is in col 5 (index 5), punch in col 6 (index 6) for new rows
        // For old rows without punch col, index 6 may be the ISO timestamp
        var rawTime = String(row[5] || '');
        // Strip leading apostrophe if present
        rawTime = rawTime.replace(/^'/, '');
        // If Sheets converted it to a Date, re-format it
        if (row[5] instanceof Date) {
          rawTime = Utilities.formatDate(row[5], tz, 'hh:mm a');
        }
        var punch = cols >= 7 ? String(row[6] || 'IN') : 'IN';
        // If punch looks like an ISO date (old rows), treat as IN
        if (punch.length > 5 && punch.indexOf('T') !== -1) punch = 'IN';

        return {
          employeeId: String(row[0]),
          fullName:   String(row[1]),
          department: String(row[2]),
          time:       rawTime,
          punch:      punch
        };
      })
      .reverse();

    return { success: true, records: records };
  } catch (e) {
    Logger.log('getTodayAttendance ERROR: ' + e.message);
    return { success: false, error: e.message, records: [] };
  }
}


// ============================================================
// ============================================================
// DOCUMENT AUTOMATION CENTER — Backend
// (Isolated module — does not modify anything above)
// ============================================================
// ============================================================

const DOCS_SHEET_NAME   = 'Documents';
const DOCS_FOLDER_NAME  = 'Generated_Documents';
const TMPL_FOLDER_NAME  = 'Company_Templates';

// ============================================================
// DOCUMENTS SHEET
// ============================================================

function getOrCreateDocumentsSheet() {
  const ssId = getSpreadsheetId();
  const ss   = SpreadsheetApp.openById(ssId);
  let sheet  = ss.getSheetByName(DOCS_SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(DOCS_SHEET_NAME);
    const headers = [
      'Document ID', 'Document Type', 'Recipient Name', 'Recipient Email',
      'Generated By', 'Generated At', 'PDF File ID', 'Status', 'Notes'
    ];
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    sheet.getRange(1, 1, 1, headers.length)
      .setBackground('#1A1A2E')
      .setFontColor('#ffffff')
      .setFontWeight('bold');
    sheet.setFrozenRows(1);
    Logger.log('Created Documents sheet');
  }
  return sheet;
}

// ============================================================
// DRIVE FOLDERS
// ============================================================

function getDocsFolder()  { return getOrCreateFolder(DOCS_FOLDER_NAME); }
function getTmplFolder()  { return getOrCreateFolder(TMPL_FOLDER_NAME); }

// ============================================================
// DOCUMENT ID GENERATOR
// ============================================================

function generateDocumentId() {
  const now  = new Date();
  const y    = now.getFullYear();
  const m    = String(now.getMonth() + 1).padStart(2, '0');
  const d    = String(now.getDate()).padStart(2, '0');
  const rand = Math.floor(Math.random() * 9000 + 1000);
  return 'DOC-' + y + m + d + '-' + rand;
}

// ============================================================
// GET ALL DOCUMENTS (for history tab)
// ============================================================

function getAllDocuments() {
  try {
    const sheet   = getOrCreateDocumentsSheet();
    const lastRow = sheet.getLastRow();
    if (lastRow < 2) return { success: true, documents: [] };

    const data = sheet.getRange(2, 1, lastRow - 1, 9).getValues();
    const docs = data
      .filter(r => r[0] !== '' && r[0] != null)
      .map(r => ({
        documentId:    String(r[0] || ''),
        documentType:  String(r[1] || ''),
        recipientName: String(r[2] || ''),
        recipientEmail:String(r[3] || ''),
        generatedBy:   String(r[4] || ''),
        generatedAt:   r[5] ? String(r[5]) : '',
        pdfFileId:     String(r[6] || ''),
        status:        String(r[7] || ''),
        notes:         String(r[8] || '')
      }))
      .reverse();

    return { success: true, documents: docs };
  } catch (e) {
    Logger.log('getAllDocuments error: ' + e.message);
    return { success: false, error: e.message };
  }
}

// ============================================================
// TEMPLATE RENDERER — returns filled HTML string
// ============================================================

function renderTemplate(docType, fields) {
  const companyName = 'Antbox';
  const companyTagline = 'Build. Collaborate. Grow.';
  const today = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'MMMM dd, yyyy');

  function docHeader(title, docId) {
    return `
    <div style="background:linear-gradient(135deg,#1A1A2E 0%,#2D2D44 100%);padding:40px 48px;border-radius:0;">
      <table width="100%" cellpadding="0" cellspacing="0">
        <tr>
          <td>
            <div style="display:inline-flex;align-items:center;gap:10px;margin-bottom:8px;">
              <div style="background:#8B5CF6;border-radius:10px;width:36px;height:36px;display:inline-flex;align-items:center;justify-content:center;font-size:18px;vertical-align:middle;">🐜</div>
              <span style="font-family:'Sora',Arial,sans-serif;font-size:24px;font-weight:800;color:#ffffff;letter-spacing:-1px;vertical-align:middle;">${companyName}</span>
            </div>
            <div style="font-family:'Sora',Arial,sans-serif;font-size:11px;color:rgba(255,255,255,0.5);letter-spacing:2px;text-transform:uppercase;">${companyTagline}</div>
          </td>
          <td style="text-align:right;">
            <div style="font-family:'Sora',Arial,sans-serif;font-size:22px;font-weight:800;color:#C4B5FD;letter-spacing:-0.5px;">${title}</div>
            <div style="font-family:monospace;font-size:11px;color:rgba(255,255,255,0.45);margin-top:4px;">${docId}</div>
            <div style="font-family:'Sora',Arial,sans-serif;font-size:11px;color:rgba(255,255,255,0.45);margin-top:2px;">Date: ${today}</div>
          </td>
        </tr>
      </table>
    </div>
    <div style="height:4px;background:linear-gradient(90deg,#8B5CF6,#C4B5FD,#8B5CF6);"></div>`;
  }

  function docFooter(docId) {
    return `
    <div style="margin-top:60px;border-top:2px solid #EDE9FE;padding-top:24px;">
      <table width="100%" cellpadding="0" cellspacing="0">
        <tr>
          <td width="45%">
            <div style="border-top:1.5px solid #1A1A2E;padding-top:8px;margin-top:48px;font-family:'Sora',Arial,sans-serif;">
              <div style="font-size:12px;color:#64748B;font-weight:600;">Authorized Signatory</div>
              <div style="font-size:11px;color:#94A3B8;margin-top:2px;">${companyName} · HR Department</div>
            </div>
          </td>
          <td width="10%"></td>
          <td width="45%" style="text-align:right;">
            <div style="border-top:1.5px solid #1A1A2E;padding-top:8px;margin-top:48px;font-family:'Sora',Arial,sans-serif;">
              <div style="font-size:12px;color:#64748B;font-weight:600;">Recipient Acknowledgement</div>
              <div style="font-size:11px;color:#94A3B8;margin-top:2px;">Signature &amp; Date</div>
            </div>
          </td>
        </tr>
      </table>
    </div>
    <div style="margin-top:32px;background:#FAFAF7;border:1.5px solid #EDE9FE;border-radius:10px;padding:14px 20px;font-family:'Sora',Arial,sans-serif;">
      <table width="100%" cellpadding="0" cellspacing="0">
        <tr>
          <td style="font-size:11px;color:#94A3B8;">📄 ${docId}</td>
          <td style="text-align:center;font-size:11px;color:#94A3B8;">Confidential &amp; Proprietary</td>
          <td style="text-align:right;font-size:11px;color:#94A3B8;">© ${new Date().getFullYear()} ${companyName}</td>
        </tr>
      </table>
    </div>`;
  }

  function bodyWrap(content) {
    return `<div style="padding:40px 48px;font-family:'Sora',Arial,sans-serif;color:#1A1A2E;line-height:1.8;">${content}</div>`;
  }

  function infoRow(label, value) {
    return `<tr>
      <td style="padding:8px 0;font-size:13px;color:#64748B;font-weight:600;width:40%;vertical-align:top;">${label}</td>
      <td style="padding:8px 0;font-size:13px;color:#1A1A2E;font-weight:500;">: ${value || '—'}</td>
    </tr>`;
  }

  function infoTable(rows) {
    return `<table width="100%" cellpadding="0" cellspacing="0" style="background:#F5F3FF;border:1.5px solid #DDD6FE;border-radius:12px;padding:20px;margin:24px 0;">
      <tbody>${rows}</tbody>
    </table>`;
  }

  function sectionTitle(text) {
    return `<div style="font-size:11px;font-weight:700;text-transform:uppercase;letter-spacing:2px;color:#8B5CF6;margin:28px 0 10px;display:flex;align-items:center;gap:8px;">
      <span style="display:inline-block;width:8px;height:8px;border-radius:50%;background:#8B5CF6;"></span>${text}
    </div>`;
  }

  function para(text) {
    return `<p style="font-size:14px;color:#1A1A2E;line-height:1.9;margin:0 0 16px;">${text}</p>`;
  }

  function highlight(text) {
    return `<span style="background:#EDE9FE;color:#6D28D9;font-weight:700;padding:2px 8px;border-radius:6px;">${text}</span>`;
  }

  const docId = fields.documentId || generateDocumentId();

  // ─── TEMPLATES ────────────────────────────────────────────

  if (docType === 'Offer Letter') {
    const body = `
      ${para(`Dear <strong>${fields.employeeName || '[Employee Name]'}</strong>,`)}
      ${para(`We are pleased to offer you the position of ${highlight(fields.designation || '[Designation]')} at <strong>${companyName}</strong>. On behalf of our entire team, we warmly welcome you to the colony.`)}
      ${sectionTitle('Employment Details')}
      ${infoTable(
        infoRow('Position / Designation', fields.designation) +
        infoRow('Department', fields.department || 'As Applicable') +
        infoRow('Date of Joining', fields.joiningDate) +
        infoRow('Employment Type', fields.employmentType || 'Full-Time') +
        infoRow('Reporting To', fields.reportingTo || 'HR Department') +
        infoRow('Work Location', fields.location || 'Company Premises / Remote')
      )}
      ${sectionTitle('Compensation & Benefits')}
      ${infoTable(
        infoRow('Annual CTC', fields.salary ? '₹ ' + fields.salary : '—') +
        infoRow('Probation Period', fields.probation || '3 Months') +
        infoRow('Leave Entitlement', fields.leaves || '18 Days Per Year')
      )}
      ${para(`This offer is contingent on the successful completion of background verification and the submission of all required documents before your joining date.`)}
      ${para(`Please confirm your acceptance of this offer by signing and returning this letter within <strong>7 working days</strong> from the date of this letter.`)}
      ${para(`We are excited about the prospect of you joining the ${companyName} family. Should you have any questions, please do not hesitate to contact us at <strong>hr@antbox.com</strong>.`)}
      ${para(`We look forward to welcoming you to the colony! 🐜`)}`;
    return wrapDocument(docHeader('OFFER LETTER', docId), bodyWrap(body), docFooter(docId));
  }

  if (docType === 'Appointment Letter') {
    const body = `
      ${para(`Dear <strong>${fields.employeeName || '[Employee Name]'}</strong>,`)}
      ${para(`Following your successful selection process, we are pleased to formally appoint you to the position of ${highlight(fields.designation || '[Designation]')} at <strong>${companyName}</strong>.`)}
      ${sectionTitle('Appointment Details')}
      ${infoTable(
        infoRow('Employee Name', fields.employeeName) +
        infoRow('Employee ID', fields.employeeId || 'To Be Assigned') +
        infoRow('Designation', fields.designation) +
        infoRow('Department', fields.department || 'As Applicable') +
        infoRow('Date of Joining', fields.joiningDate) +
        infoRow('Place of Posting', fields.location || 'Company Premises')
      )}
      ${sectionTitle('Terms & Conditions')}
      ${para(`Your employment is governed by the terms and conditions as described in the Employee Handbook provided to you separately. Key conditions include:`)}
      <ul style="margin:0 0 16px;padding-left:20px;font-size:14px;line-height:2;color:#1A1A2E;">
        <li>You will be on probation for a period of ${fields.probation || '3 months'}.</li>
        <li>Your appointment may be terminated by either party with ${fields.noticePeriod || '30 days'} written notice.</li>
        <li>You are expected to maintain the highest standards of professional conduct.</li>
        <li>Confidentiality of company information must be maintained at all times.</li>
      </ul>
      ${para(`We believe you will make significant contributions to the team. Welcome aboard! 🐜`)}`;
    return wrapDocument(docHeader('APPOINTMENT LETTER', docId), bodyWrap(body), docFooter(docId));
  }

  if (docType === 'Invoice') {
    const amount   = parseFloat(fields.amount || 0);
    const tax      = parseFloat(fields.taxRate || 18);
    const taxAmt   = (amount * tax / 100).toFixed(2);
    const total    = (amount + parseFloat(taxAmt)).toFixed(2);
    const body = `
      ${sectionTitle('Bill To')}
      <div style="background:#F5F3FF;border:1.5px solid #DDD6FE;border-radius:12px;padding:20px;margin:0 0 24px;">
        <div style="font-size:16px;font-weight:800;color:#1A1A2E;margin-bottom:4px;">${fields.clientName || '[Client Name]'}</div>
        <div style="font-size:13px;color:#64748B;">${fields.clientAddress || ''}</div>
        <div style="font-size:13px;color:#64748B;">${fields.clientEmail || ''}</div>
      </div>
      ${infoTable(
        infoRow('Invoice Number', fields.invoiceNumber) +
        infoRow('Invoice Date', today) +
        infoRow('Due Date', fields.dueDate) +
        infoRow('Payment Terms', fields.paymentTerms || 'Net 30')
      )}
      ${sectionTitle('Invoice Items')}
      <table width="100%" cellpadding="0" cellspacing="0" style="border:1.5px solid #DDD6FE;border-radius:12px;overflow:hidden;margin:0 0 24px;">
        <thead>
          <tr style="background:#1A1A2E;">
            <th style="padding:12px 16px;text-align:left;font-size:11px;color:white;font-weight:700;letter-spacing:1px;text-transform:uppercase;">Description</th>
            <th style="padding:12px 16px;text-align:right;font-size:11px;color:white;font-weight:700;letter-spacing:1px;text-transform:uppercase;">Amount</th>
          </tr>
        </thead>
        <tbody>
          <tr style="background:white;">
            <td style="padding:14px 16px;font-size:14px;color:#1A1A2E;border-bottom:1px solid #EDE9FE;">${fields.serviceDescription || 'Professional Services'}</td>
            <td style="padding:14px 16px;font-size:14px;color:#1A1A2E;text-align:right;border-bottom:1px solid #EDE9FE;font-family:monospace;">₹ ${parseFloat(fields.amount || 0).toLocaleString('en-IN')}</td>
          </tr>
          <tr style="background:#FAFAF7;">
            <td style="padding:10px 16px;font-size:13px;color:#64748B;border-bottom:1px solid #EDE9FE;">GST @ ${tax}%</td>
            <td style="padding:10px 16px;font-size:13px;color:#64748B;text-align:right;border-bottom:1px solid #EDE9FE;font-family:monospace;">₹ ${parseFloat(taxAmt).toLocaleString('en-IN')}</td>
          </tr>
          <tr style="background:#EDE9FE;">
            <td style="padding:14px 16px;font-size:15px;font-weight:800;color:#6D28D9;">Total Due</td>
            <td style="padding:14px 16px;font-size:15px;font-weight:800;color:#6D28D9;text-align:right;font-family:monospace;">₹ ${parseFloat(total).toLocaleString('en-IN')}</td>
          </tr>
        </tbody>
      </table>
      ${sectionTitle('Payment Details')}
      ${infoTable(
        infoRow('Bank Name', fields.bankName || 'Please contact hr@antbox.com') +
        infoRow('Account No.', fields.accountNo || '—') +
        infoRow('IFSC Code', fields.ifscCode || '—') +
        infoRow('UPI', fields.upi || '—')
      )}
      ${para(`Thank you for your business. Please make payment before the due date to avoid any delays. For queries, contact us at <strong>accounts@antbox.com</strong>.`)}`;
    return wrapDocument(docHeader('INVOICE', docId), bodyWrap(body), docFooter(docId));
  }

  if (docType === 'Notice') {
    const body = `
      ${sectionTitle('Notice Information')}
      ${infoTable(
        infoRow('Notice Title', fields.noticeTitle) +
        infoRow('Audience', fields.audience || 'All Employees') +
        infoRow('Date of Issue', today) +
        infoRow('Effective Date', fields.effectiveDate || today) +
        infoRow('Issued By', fields.issuedBy || 'HR Department')
      )}
      ${sectionTitle('Notice Content')}
      ${para(fields.noticeBody || '[Notice body goes here]')}
      ${fields.additionalInfo ? sectionTitle('Additional Information') + para(fields.additionalInfo) : ''}
      ${para(`All employees are requested to acknowledge this notice and adhere to the instructions contained herein. For any clarifications, please reach out to HR at <strong>hr@antbox.com</strong>.`)}
      ${para(`Non-compliance may result in disciplinary action as per company policy.`)}`;
    return wrapDocument(docHeader('OFFICIAL NOTICE', docId), bodyWrap(body), docFooter(docId));
  }

  if (docType === 'Internship Letter') {
    const body = `
      ${para(`Dear <strong>${fields.employeeName || '[Intern Name]'}</strong>,`)}
      ${para(`We are delighted to offer you an internship opportunity at <strong>${companyName}</strong>. We believe this will be a mutually enriching experience.`)}
      ${sectionTitle('Internship Details')}
      ${infoTable(
        infoRow('Intern Name', fields.employeeName) +
        infoRow('College / University', fields.college || '—') +
        infoRow('Department / Team', fields.department || 'As Applicable') +
        infoRow('Start Date', fields.joiningDate) +
        infoRow('End Date', fields.endDate || '—') +
        infoRow('Stipend', fields.salary ? '₹ ' + fields.salary + ' / Month' : 'Unpaid') +
        infoRow('Mentor / Guide', fields.reportingTo || 'HR Department')
      )}
      ${sectionTitle('Terms')}
      <ul style="margin:0 0 16px;padding-left:20px;font-size:14px;line-height:2;color:#1A1A2E;">
        <li>The intern is expected to maintain professional conduct at all times.</li>
        <li>All work produced during the internship is the property of ${companyName}.</li>
        <li>Confidential information must not be shared outside the organization.</li>
        <li>A certificate of internship will be issued upon successful completion.</li>
      </ul>
      ${para(`We look forward to having you as part of the colony. Welcome aboard! 🐜`)}`;
    return wrapDocument(docHeader('INTERNSHIP LETTER', docId), bodyWrap(body), docFooter(docId));
  }

  if (docType === 'Experience Letter') {
    const body = `
      ${para(`To Whomsoever It May Concern,`)}
      ${para(`This is to certify that <strong>${fields.employeeName || '[Employee Name]'}</strong> was employed with <strong>${companyName}</strong> in the capacity of ${highlight(fields.designation || '[Designation]')}.`)}
      ${sectionTitle('Employment Record')}
      ${infoTable(
        infoRow('Employee Name', fields.employeeName) +
        infoRow('Employee ID', fields.employeeId || '—') +
        infoRow('Designation', fields.designation) +
        infoRow('Department', fields.department || '—') +
        infoRow('Date of Joining', fields.joiningDate) +
        infoRow('Last Working Day', fields.lastWorkingDay || '—') +
        infoRow('Total Experience', fields.totalExperience || '—')
      )}
      ${para(`During their tenure with us, <strong>${fields.employeeName || 'the employee'}</strong> was found to be hardworking, diligent, and a valuable member of the team. They demonstrated excellent professional conduct and contributed positively to the organization.`)}
      ${para(`We wish them the very best in all their future endeavors.`)}
      ${para(`This letter is issued upon request and in good faith.`)}`;
    return wrapDocument(docHeader('EXPERIENCE LETTER', docId), bodyWrap(body), docFooter(docId));
  }

  if (docType === 'Salary Slip') {
    const basic      = parseFloat(fields.basicSalary || 0);
    const hra        = parseFloat(fields.hra || (basic * 0.4).toFixed(2));
    const allowances = parseFloat(fields.allowances || (basic * 0.2).toFixed(2));
    const gross      = (basic + hra + allowances).toFixed(2);
    const pf         = parseFloat(fields.pf || (basic * 0.12).toFixed(2));
    const taxD       = parseFloat(fields.tds || 0);
    const deductions = (pf + taxD).toFixed(2);
    const netPay     = (parseFloat(gross) - parseFloat(deductions)).toFixed(2);

    function salaryRow(label, amount, bold) {
      return `<tr style="border-bottom:1px solid #EDE9FE;${bold ? 'background:#F5F3FF;' : ''}">
        <td style="padding:10px 16px;font-size:13px;color:#1A1A2E;${bold ? 'font-weight:700;' : ''}">${label}</td>
        <td style="padding:10px 16px;font-size:13px;color:#1A1A2E;text-align:right;font-family:monospace;${bold ? 'font-weight:700;' : ''}">₹ ${parseFloat(amount).toLocaleString('en-IN', {minimumFractionDigits:2})}</td>
      </tr>`;
    }

    const body = `
      ${sectionTitle('Employee Information')}
      ${infoTable(
        infoRow('Employee Name', fields.employeeName) +
        infoRow('Employee ID', fields.employeeId || '—') +
        infoRow('Designation', fields.designation || '—') +
        infoRow('Department', fields.department || '—') +
        infoRow('Pay Period', fields.payPeriod || '—') +
        infoRow('Bank Account', fields.bankAccount ? '****' + String(fields.bankAccount).slice(-4) : '—')
      )}
      <table width="100%" cellpadding="0" cellspacing="0" style="border:1.5px solid #DDD6FE;border-radius:12px;overflow:hidden;margin:20px 0;">
        <thead><tr style="background:#1A1A2E;">
          <th style="padding:12px 16px;text-align:left;font-size:11px;color:white;font-weight:700;letter-spacing:1px;text-transform:uppercase;">Earnings</th>
          <th style="padding:12px 16px;text-align:right;font-size:11px;color:white;font-weight:700;letter-spacing:1px;text-transform:uppercase;">Amount</th>
        </tr></thead>
        <tbody>
          ${salaryRow('Basic Salary', basic)}
          ${salaryRow('House Rent Allowance (HRA)', hra)}
          ${salaryRow('Special Allowances', allowances)}
          ${salaryRow('Gross Earnings', gross, true)}
        </tbody>
      </table>
      <table width="100%" cellpadding="0" cellspacing="0" style="border:1.5px solid #FECACA;border-radius:12px;overflow:hidden;margin:0 0 20px;">
        <thead><tr style="background:#1A1A2E;">
          <th style="padding:12px 16px;text-align:left;font-size:11px;color:white;font-weight:700;letter-spacing:1px;text-transform:uppercase;">Deductions</th>
          <th style="padding:12px 16px;text-align:right;font-size:11px;color:white;font-weight:700;letter-spacing:1px;text-transform:uppercase;">Amount</th>
        </tr></thead>
        <tbody>
          ${salaryRow('Provident Fund (PF)', pf)}
          ${salaryRow('TDS / Income Tax', taxD)}
          ${salaryRow('Total Deductions', deductions, true)}
        </tbody>
      </table>
      <div style="background:linear-gradient(135deg,#8B5CF6,#6D28D9);border-radius:12px;padding:20px 24px;display:flex;justify-content:space-between;align-items:center;">
        <span style="font-size:16px;font-weight:800;color:white;">Net Pay (Take Home)</span>
        <span style="font-size:22px;font-weight:800;color:#C4B5FD;font-family:monospace;">₹ ${parseFloat(netPay).toLocaleString('en-IN', {minimumFractionDigits:2})}</span>
      </div>`;
    return wrapDocument(docHeader('SALARY SLIP', docId), bodyWrap(body), docFooter(docId));
  }

  if (docType === 'Warning Letter') {
    const body = `
      ${para(`Dear <strong>${fields.employeeName || '[Employee Name]'}</strong>,`)}
      ${para(`This letter serves as a formal written warning regarding the matter described below. This warning has been issued after careful consideration and review by the HR department.`)}
      ${sectionTitle('Warning Details')}
      ${infoTable(
        infoRow('Employee Name', fields.employeeName) +
        infoRow('Employee ID', fields.employeeId || '—') +
        infoRow('Designation', fields.designation || '—') +
        infoRow('Department', fields.department || '—') +
        infoRow('Date of Incident', fields.incidentDate || '—') +
        infoRow('Warning Level', fields.warningLevel || 'First Warning')
      )}
      ${sectionTitle('Nature of Misconduct / Issue')}
      ${para(fields.warningReason || '[Description of misconduct or issue]')}
      ${sectionTitle('Expected Corrective Action')}
      ${para(fields.correctiveAction || 'You are expected to immediately correct this behavior and ensure it does not recur.')}
      ${para(`Please be advised that failure to comply or recurrence of this behavior may result in further disciplinary action, up to and including termination of employment.`)}
      ${para(`You are requested to acknowledge receipt of this warning letter by signing below.`)}`;
    return wrapDocument(docHeader('WARNING LETTER', docId), bodyWrap(body), docFooter(docId));
  }

  if (docType === 'Joining Confirmation') {
    const body = `
      ${para(`Dear <strong>${fields.employeeName || '[Employee Name]'}</strong>,`)}
      ${para(`We are delighted to confirm that you have officially joined ${highlight(companyName)} as a full member of the colony. Your presence is a great addition to our team!`)}
      ${sectionTitle('Joining Details')}
      ${infoTable(
        infoRow('Employee Name', fields.employeeName) +
        infoRow('Employee ID', fields.employeeId || '—') +
        infoRow('Designation', fields.designation) +
        infoRow('Department', fields.department || '—') +
        infoRow('Date of Joining', fields.joiningDate) +
        infoRow('Reporting Manager', fields.reportingTo || 'HR Department') +
        infoRow('Work Location', fields.location || 'Company Premises')
      )}
      ${sectionTitle('What to Expect')}
      <ul style="margin:0 0 16px;padding-left:20px;font-size:14px;line-height:2;color:#1A1A2E;">
        <li>Your employee ID card and system credentials will be provided on your joining day.</li>
        <li>An orientation session has been scheduled for your first week.</li>
        <li>Your reporting manager will brief you on team goals and expectations.</li>
        <li>HR will assist you with all documentation requirements.</li>
      </ul>
      ${para(`Once again, a very warm welcome to the ${companyName} family. We are thrilled to have you on board and look forward to achieving great things together! 🐜`)}`;
    return wrapDocument(docHeader('JOINING CONFIRMATION', docId), bodyWrap(body), docFooter(docId));
  }

  if (docType === 'General Company Announcement') {
    const body = `
      ${sectionTitle('Announcement Details')}
      ${infoTable(
        infoRow('Subject', fields.subject || '—') +
        infoRow('Date', today) +
        infoRow('From', fields.from || 'Management / HR') +
        infoRow('To', 'All Employees')
      )}
      ${sectionTitle('Announcement')}
      <div style="background:#F5F3FF;border-left:4px solid #8B5CF6;border-radius:0 12px 12px 0;padding:20px 24px;margin:0 0 24px;font-size:15px;line-height:1.9;color:#1A1A2E;">
        ${fields.announcementBody || '[Announcement content goes here]'}
      </div>
      ${fields.actionRequired ? sectionTitle('Action Required') + para(fields.actionRequired) : ''}
      ${para(`We appreciate your attention and cooperation. For queries, please reach out to <strong>hr@antbox.com</strong>.`)}`;
    return wrapDocument(docHeader('COMPANY ANNOUNCEMENT', docId), bodyWrap(body), docFooter(docId));
  }

  // fallback
  return wrapDocument(docHeader('DOCUMENT', docId), bodyWrap(para('Document content not available.')), docFooter(docId));
}

// ============================================================
// WRAP DOCUMENT (full HTML page)
// ============================================================

function wrapDocument(header, body, footer) {
  return `<!DOCTYPE html>
<html>
<head>
<meta charset="UTF-8">
<link href="https://fonts.googleapis.com/css2?family=Sora:wght@400;500;600;700;800&display=swap" rel="stylesheet">
<style>
  * { margin:0; padding:0; box-sizing:border-box; }
  body { font-family:'Sora',Arial,sans-serif; background:white; color:#1A1A2E; }
  .doc-page { max-width:860px; margin:0 auto; background:white; box-shadow:0 0 40px rgba(0,0,0,0.08); }
</style>
</head>
<body>
<div class="doc-page">
  ${header}
  ${body}
  ${footer}
</div>
</body>
</html>`;
}

// ============================================================
// GENERATE DOCUMENT → PDF stored in Drive
// ============================================================

function generateDocument(docType, fields, recipientEmail, recipientName) {
  try {
    const session = getSessionUser();
    const generatedBy = session ? session.name : 'Admin';

    const docId = generateDocumentId();
    fields.documentId = docId;

    const html = renderTemplate(docType, fields);

    // Convert HTML to PDF via Drive
    const htmlBlob = Utilities.newBlob(html, 'text/html', docId + '.html');
    const folder   = getDocsFolder();

    const tempFile = folder.createFile(htmlBlob);
    const pdfBlob  = tempFile.getAs('application/pdf');
    pdfBlob.setName(docId + '_' + docType.replace(/ /g, '_') + '.pdf');

    const pdfFile  = folder.createFile(pdfBlob);
    pdfFile.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    const pdfFileId = pdfFile.getId();

    // Clean up temp HTML file
    tempFile.setTrashed(true);

    // Save to Documents sheet
    const sheet = getOrCreateDocumentsSheet();
    sheet.appendRow([
      docId,
      docType,
      recipientName || '',
      recipientEmail || '',
      generatedBy,
      new Date().toISOString(),
      pdfFileId,
      'Generated',
      ''
    ]);

    // Auto-send email
    const emailResult = sendDocumentEmail(docType, fields, recipientEmail, recipientName, pdfFileId, docId);

    // Update status
    const lastRow = sheet.getLastRow();
    sheet.getRange(lastRow, 8).setValue(emailResult.sent ? 'Sent' : 'Generated (Not Sent)');

    return {
      success: true,
      documentId: docId,
      pdfFileId: pdfFileId,
      pdfUrl: 'https://drive.google.com/file/d/' + pdfFileId + '/view',
      emailSent: emailResult.sent,
      emailError: emailResult.error || null,
      message: docType + ' generated successfully!'
    };

  } catch (e) {
    Logger.log('generateDocument error: ' + e.message + '\n' + e.stack);
    return { success: false, error: e.message };
  }
}

// ============================================================
// EMAIL SENDER
// ============================================================

function sendDocumentEmail(docType, fields, recipientEmail, recipientName, pdfFileId, docId) {
  try {
    const companyName = 'Antbox';
    const broadcastTypes = ['Notice', 'General Company Announcement'];
    const isBroadcast = broadcastTypes.indexOf(docType) !== -1;

    let recipients = [];

    if (isBroadcast) {
      const result = getAllEmployees();
      if (result.success && result.employees.length > 0) {
        recipients = result.employees.map(function(e) { return { name: e.fullName, email: e.email }; });
      }
    }

    if (recipientEmail) {
      const already = recipients.some(function(r) { return r.email === recipientEmail; });
      if (!already) recipients.push({ name: recipientName || recipientEmail, email: recipientEmail });
    }

    if (recipients.length === 0) {
      return { sent: false, error: 'No recipients found.' };
    }

    const pdfFile = DriveApp.getFileById(pdfFileId);
    const pdfBlob = pdfFile.getBlob();

    const subjectMap = {
      'Offer Letter':                '🐜 Your Offer Letter from ' + companyName,
      'Appointment Letter':          '🐜 Appointment Letter — ' + companyName,
      'Invoice':                     '🧾 Invoice from ' + companyName + ' · ' + (fields.invoiceNumber || docId),
      'Notice':                      '📢 Official Notice: ' + (fields.noticeTitle || 'Important Update') + ' — ' + companyName,
      'Internship Letter':           '🎓 Internship Offer — ' + companyName,
      'Experience Letter':           '📄 Experience Certificate — ' + companyName,
      'Salary Slip':                 '💰 Salary Slip for ' + (fields.payPeriod || 'Current Month') + ' — ' + companyName,
      'Warning Letter':              '⚠️ Formal Warning Notice — ' + companyName,
      'Joining Confirmation':        '✅ Joining Confirmation — Welcome to ' + companyName,
      'General Company Announcement':'📣 Company Announcement — ' + companyName
    };

    const subject = subjectMap[docType] || 'Document from ' + companyName;

    let errorCount = 0;
    recipients.forEach(function(r) {
      try {
        const firstName = (r.name || 'Team Member').split(' ')[0];
        const htmlBody  = buildEmailHtml(docType, firstName, docId, companyName, isBroadcast, pdfFileId);
        GmailApp.sendEmail(
          r.email,
          subject,
          'Please find the attached document from ' + companyName + '. Document ID: ' + docId,
          {
            htmlBody: htmlBody,
            attachments: [pdfBlob],
            name: companyName + ' — HR Platform',
            replyTo: 'hr@antbox.com'
          }
        );
      } catch (err) {
        Logger.log('Email error to ' + r.email + ': ' + err.message);
        errorCount++;
      }
    });

    return { sent: true, recipientCount: recipients.length, errorCount: errorCount };

  } catch (e) {
    Logger.log('sendDocumentEmail error: ' + e.message);
    return { sent: false, error: e.message };
  }
}

// ============================================================
// EMAIL HTML TEMPLATE
// ============================================================

function buildEmailHtml(docType, firstName, docId, companyName, isBroadcast, pdfFileId) {
  const pdfViewUrl = 'https://drive.google.com/file/d/' + pdfFileId + '/view';
  const today = new Date().toLocaleDateString('en-IN', { day: '2-digit', month: 'long', year: 'numeric' });

  const iconMap = {
    'Offer Letter': '🎉', 'Appointment Letter': '📋', 'Invoice': '🧾',
    'Notice': '📢', 'Internship Letter': '🎓', 'Experience Letter': '📄',
    'Salary Slip': '💰', 'Warning Letter': '⚠️', 'Joining Confirmation': '✅',
    'General Company Announcement': '📣'
  };

  const msgMap = {
    'Offer Letter': `We are thrilled to extend this offer to you. This is the beginning of an exciting journey with the ${companyName} colony!`,
    'Appointment Letter': `Your appointment has been formally confirmed. We are delighted to have you as part of the team.`,
    'Invoice': `Please find the attached invoice. Kindly process the payment before the due date.`,
    'Notice': `Please review the attached official notice carefully and acknowledge receipt at your earliest convenience.`,
    'Internship Letter': `Welcome to the ${companyName} internship program! We look forward to a great experience together.`,
    'Experience Letter': `Please find your experience certificate attached. We wish you the best in your future endeavors.`,
    'Salary Slip': `Your salary slip for the current period is attached. Please review and reach out to HR for any discrepancies.`,
    'Warning Letter': `Please review the attached formal notice carefully. We expect immediate corrective action.`,
    'Joining Confirmation': `Your joining is officially confirmed! We are thrilled to have you in the colony. Welcome aboard! 🐜`,
    'General Company Announcement': `Please find an important company announcement attached. Kindly read it carefully and act as directed.`
  };

  const icon = iconMap[docType] || '📄';
  const msg  = msgMap[docType] || 'Please find your document attached.';
  const greeting = isBroadcast ? 'Dear Team,' : `Dear ${firstName},`;

  return `<!DOCTYPE html><html><head><meta charset="UTF-8">
<style>
*{margin:0;padding:0;box-sizing:border-box;}
body{font-family:'Segoe UI',Arial,sans-serif;background:#F5F3FF;}
.wrap{max-width:600px;margin:40px auto;background:#fff;border-radius:24px;overflow:hidden;box-shadow:0 20px 60px rgba(139,92,246,0.15);}
.hdr{background:linear-gradient(135deg,#1A1A2E 0%,#2D2D44 100%);padding:44px 40px;text-align:center;}
.hdr .logo{display:inline-flex;align-items:center;gap:10px;margin-bottom:20px;}
.hdr .logo-icon{background:#8B5CF6;border-radius:10px;width:40px;height:40px;display:inline-flex;align-items:center;justify-content:center;font-size:20px;}
.hdr .brand{font-size:26px;font-weight:800;color:#fff;letter-spacing:-1px;}
.doc-chip{display:inline-flex;align-items:center;gap:8px;background:rgba(139,92,246,0.25);border:1px solid rgba(196,181,253,0.4);border-radius:50px;padding:6px 18px;font-size:13px;color:#C4B5FD;font-weight:600;margin-top:4px;}
.body{padding:44px 40px;}
.greeting{font-size:20px;font-weight:700;color:#1A1A2E;margin-bottom:14px;}
.msg{font-size:14px;color:#64748B;line-height:1.8;margin-bottom:28px;}
.doc-card{background:#F5F3FF;border:1.5px solid #DDD6FE;border-radius:16px;padding:24px;margin-bottom:28px;display:flex;align-items:center;gap:16px;}
.doc-icon{font-size:36px;flex-shrink:0;}
.doc-info h3{font-size:15px;font-weight:700;color:#1A1A2E;margin-bottom:3px;}
.doc-info p{font-size:12px;color:#94A3B8;font-family:monospace;}
.cta-btn{display:block;background:linear-gradient(135deg,#8B5CF6,#6D28D9);color:#fff;text-decoration:none;text-align:center;padding:15px 28px;border-radius:50px;font-size:15px;font-weight:700;box-shadow:0 8px 24px rgba(139,92,246,0.4);margin-bottom:16px;}
.note{font-size:12px;color:#94A3B8;text-align:center;line-height:1.6;}
.ftr{background:#FAFAF7;padding:28px 40px;text-align:center;border-top:1.5px solid #EDE9FE;}
.ftr .brand-sm{font-size:14px;font-weight:700;color:#8B5CF6;margin-bottom:6px;}
.ftr p{font-size:12px;color:#94A3B8;line-height:1.6;}
</style>
</head><body>
<div class="wrap">
  <div class="hdr">
    <div class="logo">
      <div class="logo-icon">🐜</div>
      <span class="brand">${companyName}</span>
    </div>
    <div class="doc-chip">${icon} ${docType}</div>
  </div>
  <div class="body">
    <div class="greeting">${greeting}</div>
    <div class="msg">${msg}</div>
    <div class="doc-card">
      <div class="doc-icon">${icon}</div>
      <div class="doc-info">
        <h3>${docType}</h3>
        <p>${docId} &nbsp;·&nbsp; ${today}</p>
      </div>
    </div>
    <a class="cta-btn" href="${pdfViewUrl}">View Document Online →</a>
    <p class="note">📎 The document is also attached as a PDF to this email.</p>
  </div>
  <div class="ftr">
    <div class="brand-sm">🐜 ${companyName}</div>
    <p>Build. Collaborate. Grow.<br>© ${new Date().getFullYear()} ${companyName} · <a href="mailto:hr@antbox.com" style="color:#8B5CF6;">hr@antbox.com</a></p>
  </div>
</div>
</body></html>`;
}

// ============================================================
// GET DOCUMENT PREVIEW HTML (for modal)
// ============================================================

function getDocumentPreviewHtml(docType, fields) {
  try {
    const docId = generateDocumentId();
    fields.documentId = docId;
    const html = renderTemplate(docType, fields);
    return { success: true, html: html, documentId: docId };
  } catch (e) {
    return { success: false, error: e.message };
  }
}

// ============================================================
// DELETE DOCUMENT RECORD
// ============================================================

function deleteDocument(documentId) {
  try {
    const sheet   = getOrCreateDocumentsSheet();
    const lastRow = sheet.getLastRow();
    if (lastRow < 2) return { success: false, error: 'No documents found.' };

    const data = sheet.getRange(2, 1, lastRow - 1, 9).getValues();
    let rowIdx = -1;
    for (let i = 0; i < data.length; i++) {
      if (String(data[i][0]) === String(documentId)) { rowIdx = i + 2; break; }
    }

    if (rowIdx === -1) return { success: false, error: 'Document not found.' };

    const pdfFileId = String(data[rowIdx - 2][6] || '');
    try { if (pdfFileId) DriveApp.getFileById(pdfFileId).setTrashed(true); } catch (e) {}

    sheet.deleteRow(rowIdx);
    return { success: true, message: 'Document deleted.' };
  } catch (e) {
    return { success: false, error: e.message };
  }
}

function getBase64Image(fileId) {
  var file = DriveApp.getFileById(fileId);
  var blob = file.getBlob();
  var base64 = Utilities.base64Encode(blob.getBytes());
  var mimeType = blob.getContentType();
  return 'data:' + mimeType + ';base64,' + base64;
}

function getLoginAssets() {
  return {
    bgImage: getBase64Image('1FaGzw444Upm0PdDSsp8YPVmVhcCImdeP'),
    logo:    getBase64Image('1KNIEvCTy46Vq0qskA9pmYB_ia9e1Xpw1')
  };
}
function getDashboardAssets() {
  return {
    bgImage: getBase64Image('1_6_MGXEWs9a-F27nLmU5x1UeIc8BFbhG'),
    logo:    getBase64Image('1KNIEvCTy46Vq0qskA9pmYB_ia9e1Xpw1')
  };
}

function getAntIllustration() {
  return getBase64Image('1JKJmIzMj-hZnl7Pn58TzOetdRAx5T10M');
}

// ============================================================
// ASSET FUNCTIONS — append these to the END of Code.gs
// ============================================================

// Attendance page ant illustration (new image)
// File ID from: https://drive.google.com/file/d/1kcyGcEZyPRxOIwmyHxaVPJ77V_jhCDup/view
function getAttendancePageAnt() {
  return getBase64Image('1kcyGcEZyPRxOIwmyHxaVPJ77V_jhCDup');
}

// Members page ant illustration
// Replace the file ID below with whichever ant image you want on the Members sidebar.
// Currently reuses the same illustration as the Dashboard page.
function getMembersPageAnt() {
  return getBase64Image('1JKJmIzMj-hZnl7Pn58TzOetdRAx5T10M');
}