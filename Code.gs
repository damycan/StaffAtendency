const FALLBACK_SPREADSHEET_ID = ""; // Optional: paste Spreadsheet ID if standalone script
const DEFAULT_LATE_HOUR = 8;
const DEFAULT_LATE_MINUTE = 30;
const DEFAULT_HOURLY_RATE = 5000;
const DEFAULT_SUPER_ADMIN_PASS = "admin123";
const DEFAULT_DEV_ADMIN_PASS = "dev123";
const SESSION_TTL_MS = 10 * 60 * 1000; // 10 minutes

const SHEET_NAMES = {
  STAFF: "Staff",
  ATTENDANCE: "Attendance",
  SALARY: "Salary",
  SETTINGS: "Settings",
  SNAPSHOTS: "Snapshots",
  CLIENTS: "Clients"
};

function getSpreadsheet() {
  const active = SpreadsheetApp.getActiveSpreadsheet();
  if (active) {
    return active;
  }
  if (FALLBACK_SPREADSHEET_ID) {
    return SpreadsheetApp.openById(FALLBACK_SPREADSHEET_ID);
  }
  throw new Error("No bound spreadsheet found and FALLBACK_SPREADSHEET_ID is blank.");
}

function getSheetCaseInsensitive(ss, targetName) {
  const cleanTarget = String(targetName || "").trim().toLowerCase();
  const sheets = ss.getSheets();
  for (let i = 0; i < sheets.length; i++) {
    if (String(sheets[i].getName() || "").trim().toLowerCase() === cleanTarget) {
      return sheets[i];
    }
  }
  return null;
}

function getOrCreateSheet(ss, targetName, headers) {
  let sheet = getSheetCaseInsensitive(ss, targetName);
  if (!sheet) {
    sheet = ss.insertSheet(targetName);
    if (headers && headers.length) {
      sheet.appendRow(headers);
    }
  } else if (sheet.getLastRow() === 0 && headers && headers.length) {
    sheet.appendRow(headers);
  }
  return sheet;
}

function ensureAllSheetsExist() {
  const ss = getSpreadsheet();
  getOrCreateSheet(ss, SHEET_NAMES.STAFF, [
    "Staff ID", "Name", "Department", "PIN", "Status", "Hourly Rate", "Card UID", "Biometric ID"
  ]);
  getOrCreateSheet(ss, SHEET_NAMES.ATTENDANCE, [
    "Date", "Staff ID", "Name", "Department", "Time In", "Time Out", "Status", "Hours", "Auth Mode"
  ]);
  getOrCreateSheet(ss, SHEET_NAMES.SALARY, [
    "Generated At", "Start Date", "End Date", "Staff ID", "Name", "Days", "Late", "Open Shifts", "Hours", "Rate", "Gross", "Deduction", "Net Pay"
  ]);
  getOrCreateSheet(ss, SHEET_NAMES.SETTINGS, [
    "Key", "Value"
  ]);
  getOrCreateSheet(ss, SHEET_NAMES.SNAPSHOTS, [
    "Timestamp", "Date", "Staff ID", "Name", "Action", "Time", "Image URL"
  ]);
  getOrCreateSheet(ss, SHEET_NAMES.CLIENTS, [
    "Client ID", "Client Name", "Location", "Contact", "License Key", "Status", "Updated At", "Notes"
  ]);
  return ss;
}

/* ================= WEB ENTRYPOINTS ================= */

function doGet(e) {
  ensureAllSheetsExist();
  return HtmlService.createHtmlOutputFromFile("Index")
    .setTitle("Genesis Net Technologies — Staff Attendance & Payroll System")
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function doPost(e) {
  try {
    const body = e && e.postData && e.postData.contents ? JSON.parse(e.postData.contents) : {};
    const action = body.action;
    let result;

    if (action === "verifyLicenseKey") {
      result = verifyLicenseKey(body.licenseKey);
    } else if (action === "getKioskSettings") {
      result = getKioskSettings();
    } else if (action === "getStaffDashboard") {
      result = getStaffDashboard();
    } else if (action === "recordAttendance") {
      result = recordAttendance(body.staffId, body.pin, body.attendanceAction, body.snapshotDataUrl, body.authMeta);
    } else if (action === "changeOwnPin") {
      result = changeOwnPin(body.staffId, body.currentPin, body.newPin);
    } else if (action === "verifySuperAdmin") {
      result = verifySuperAdmin(body.password);
    } else if (action === "verifyDeveloperAdmin") {
      result = verifyDeveloperAdmin(body.password);
    } else if (action === "getClientsList") {
      result = getClientsList(body.devToken);
    } else if (action === "assignClientLicense") {
      result = assignClientLicense(body.devToken, body.clientData);
    } else if (action === "resetDeveloperLicenseKey") {
      result = resetDeveloperLicenseKey(body.devToken, body.newLicenseKey, body.clearOnly);
    } else if (action === "addStaffMember") {
      result = addStaffMember(body.token, body.staffId, body.name, body.department, body.pin, body.hourlyRate, body.cardUid, body.biometricId);
    } else if (action === "resetStaffPin") {
      result = resetStaffPin(body.token, body.staffId, body.newPin);
    } else if (action === "updateStaffStatusOrDetails") {
      result = updateStaffStatusOrDetails(body.token, body.staffId, body.status, body.name, body.department, body.hourlyRate, body.cardUid, body.biometricId);
    } else if (action === "overrideAttendanceLog") {
      result = overrideAttendanceLog(body.token, body.overrideData);
    } else if (action === "getDailyAttendanceReport") {
      result = getDailyAttendanceReport(body.token, body.dateStr);
    } else if (action === "getRecentSnapshots") {
      result = getRecentSnapshots(body.token, body.dateStr);
    } else if (action === "generatePayrollSummary") {
      result = generatePayrollSummary(body.token, body.startDate, body.endDate, body.saveToSheet, body.deductionsMap);
    } else if (action === "getStaffShiftBreakdown") {
      result = getStaffShiftBreakdown(body.token, body.staffId, body.startDate, body.endDate);
    } else if (action === "saveAdminSettings") {
      result = saveAdminSettings(body.token, body.settingsData);
    } else {
      result = { success: false, message: "Unknown action: " + action };
    }

    return ContentService.createTextOutput(JSON.stringify(result))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService.createTextOutput(JSON.stringify({ success: false, message: err.message }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

/* ================= LICENSE VERIFICATION (SCRIPT PROPERTIES) ================= */

function verifyLicenseKey(enteredKey) {
  const cleanKey = String(enteredKey || "").trim().toUpperCase();
  if (!cleanKey) {
    return { valid: false, message: "Please enter a license key." };
  }

  const props = PropertiesService.getScriptProperties();
  const configuredKey = String(props.getProperty("LICENSE_KEY") || "").trim().toUpperCase();

  if (!configuredKey) {
    return {
      valid: false,
      message: "LICENSE_KEY is not set in Developer Script Properties yet."
    };
  }

  if (cleanKey === configuredKey) {
    return {
      valid: true,
      licenseKey: cleanKey,
      message: "License verified."
    };
  }

  return {
    valid: false,
    message: "Invalid license key."
  };
}

/* ================= SETTINGS & AUTH HELPERS ================= */

function getSettingsMap() {
  const ss = ensureAllSheetsExist();
  const sheet = getSheetCaseInsensitive(ss, SHEET_NAMES.SETTINGS);
  const map = {};
  if (!sheet || sheet.getLastRow() < 2) {
    return map;
  }

  const rows = sheet.getDataRange().getValues();
  for (let i = 1; i < rows.length; i++) {
    const key = String(rows[i][0] || "").trim();
    if (key) {
      map[key] = rows[i][1];
    }
  }
  return map;
}

function setSettingValue(key, value) {
  const ss = ensureAllSheetsExist();
  const sheet = getSheetCaseInsensitive(ss, SHEET_NAMES.SETTINGS);
  const rows = sheet.getDataRange().getValues();
  for (let i = 1; i < rows.length; i++) {
    if (String(rows[i][0] || "").trim() === key) {
      sheet.getRange(i + 1, 2).setValue(value);
      return;
    }
  }
  sheet.appendRow([key, value]);
}

function getKioskSettings() {
  const s = getSettingsMap();
  return {
    schoolName: String(s.schoolName || "Genesis Net Technologies — Staff Attendance Register"),
    hourlyRate: Number(s.hourlyRate !== undefined && s.hourlyRate !== "" ? s.hourlyRate : DEFAULT_HOURLY_RATE),
    lateHour: Number(s.lateHour !== undefined && s.lateHour !== "" ? s.lateHour : DEFAULT_LATE_HOUR),
    lateMinute: Number(s.lateMinute !== undefined && s.lateMinute !== "" ? s.lateMinute : DEFAULT_LATE_MINUTE),
    bgImageUrl: String(s.bgImageUrl || "")
  };
}

function getConfiguredSuperAdminPassword() {
  const s = getSettingsMap();
  if (s.superAdminPassword) {
    return String(s.superAdminPassword);
  }
  const props = PropertiesService.getScriptProperties();
  const propPass = props.getProperty("SUPER_ADMIN_PASSWORD");
  return propPass || DEFAULT_SUPER_ADMIN_PASS;
}

function verifySuperAdmin(password) {
  const expected = getConfiguredSuperAdminPassword();
  if (String(password || "") !== expected) {
    return { success: false, message: "Incorrect Super Admin password." };
  }

  const token = Utilities.getUuid();
  const expiresAt = Date.now() + SESSION_TTL_MS;
  CacheService.getScriptCache().put("ADMIN_TOKEN_" + token, String(expiresAt), 600);
  return { success: true, token: token, message: "Super Admin unlocked." };
}

function assertAdminSession(token) {
  if (!token) {
    throw new Error("Super Admin session required. Please unlock Super Admin first.");
  }
  const cache = CacheService.getScriptCache();
  const cached = cache.get("ADMIN_TOKEN_" + token);
  if (cached) {
    cache.put("ADMIN_TOKEN_" + token, String(Date.now() + SESSION_TTL_MS), 600);
    return;
  }
  if (String(token) === getConfiguredSuperAdminPassword()) {
    return;
  }
  throw new Error("Admin session expired. Please lock and unlock Super Admin again.");
}

function getConfiguredDeveloperPassword() {
  const props = PropertiesService.getScriptProperties();
  const propPass = props.getProperty("DEV_ADMIN_PASSWORD");
  return propPass ? String(propPass) : DEFAULT_DEV_ADMIN_PASS;
}

function verifyDeveloperAdmin(password) {
  const expected = getConfiguredDeveloperPassword();
  if (String(password || "") !== expected) {
    return { success: false, message: "Incorrect Developer password." };
  }

  const token = Utilities.getUuid();
  const expiresAt = Date.now() + SESSION_TTL_MS;
  CacheService.getScriptCache().put("DEV_TOKEN_" + token, String(expiresAt), 600);
  return { success: true, token: token, message: "Developer dashboard unlocked." };
}

function assertDeveloperSession(token) {
  if (!token) {
    throw new Error("Developer session required. Please unlock the Developer Dashboard first.");
  }
  const cache = CacheService.getScriptCache();
  const cached = cache.get("DEV_TOKEN_" + token);
  if (cached) {
    cache.put("DEV_TOKEN_" + token, String(Date.now() + SESSION_TTL_MS), 600);
    return;
  }
  if (String(token) === getConfiguredDeveloperPassword()) {
    return;
  }
  throw new Error("Developer session expired. Please unlock the Developer Dashboard again.");
}

/* ================= DEVELOPER CLIENT & LICENSE MANAGEMENT ================= */

function getClientsList(devToken) {
  assertDeveloperSession(devToken);
  const ss = ensureAllSheetsExist();
  const sheet = getSheetCaseInsensitive(ss, SHEET_NAMES.CLIENTS);
  const rows = sheet.getDataRange().getValues();
  const props = PropertiesService.getScriptProperties();
  const activeKey = String(props.getProperty("LICENSE_KEY") || "").trim().toUpperCase();

  const clients = [];
  for (let i = 1; i < rows.length; i++) {
    const r = rows[i];
    const cid = String(r[0] || "").trim();
    const cname = String(r[1] || "").trim();
    if (!cid && !cname) {
      continue;
    }
    clients.push({
      clientId: cid,
      clientName: cname,
      location: String(r[2] || "").trim(),
      contact: String(r[3] || "").trim(),
      licenseKey: String(r[4] || "").trim().toUpperCase(),
      status: String(r[5] || "Active").trim() || "Active",
      updatedAt: String(r[6] || "").trim(),
      notes: String(r[7] || "").trim()
    });
  }

  return {
    activeLicenseKey: activeKey,
    clients: clients
  };
}

function assignClientLicense(devToken, clientData) {
  assertDeveloperSession(devToken);
  const d = clientData || {};
  const clientId = String(d.clientId || "").trim().toUpperCase();
  const clientName = String(d.clientName || "").trim();
  const location = String(d.location || "").trim();
  const contact = String(d.contact || "").trim();
  const licenseKey = String(d.licenseKey || "").trim().toUpperCase();
  const status = String(d.status || "Active").trim() || "Active";
  const notes = String(d.notes || "").trim();
  const applyToDeployment = Boolean(d.applyToDeployment);

  if (!clientId || !clientName || !licenseKey) {
    return { success: false, message: "Client ID, Client Name, and License Key are required." };
  }

  const ss = ensureAllSheetsExist();
  const sheet = getSheetCaseInsensitive(ss, SHEET_NAMES.CLIENTS);
  const rows = sheet.getDataRange().getValues();
  const stamp = Utilities.formatDate(new Date(), getScriptTimeZone(), "yyyy-MM-dd HH:mm:ss");
  const newRow = [clientId, clientName, location, contact, licenseKey, status, stamp, notes];

  let foundRow = -1;
  for (let i = 1; i < rows.length; i++) {
    if (String(rows[i][0] || "").trim().toUpperCase() === clientId) {
      foundRow = i + 1;
      break;
    }
  }

  if (foundRow !== -1) {
    sheet.getRange(foundRow, 1, 1, newRow.length).setValues([newRow]);
  } else {
    sheet.appendRow(newRow);
  }

  if (applyToDeployment) {
    PropertiesService.getScriptProperties().setProperty("LICENSE_KEY", licenseKey);
  }

  return {
    success: true,
    message: foundRow !== -1
      ? ("Updated client " + clientName + " (" + clientId + ").")
      : ("Assigned client " + clientName + " (" + clientId + ").")
  };
}

function resetDeveloperLicenseKey(devToken, newLicenseKey, clearOnly) {
  assertDeveloperSession(devToken);
  const props = PropertiesService.getScriptProperties();

  if (clearOnly) {
    props.deleteProperty("LICENSE_KEY");
    return {
      success: true,
      activeLicenseKey: "",
      message: "License key cleared from Script Properties. Clients will be prompted to activate."
    };
  }

  const cleanKey = String(newLicenseKey || "").trim().toUpperCase();
  if (!cleanKey) {
    return { success: false, message: "Enter a new license key or choose Clear / Revoke Key." };
  }

  props.setProperty("LICENSE_KEY", cleanKey);
  return {
    success: true,
    activeLicenseKey: cleanKey,
    message: "Active LICENSE_KEY reset to " + cleanKey + "."
  };
}

/* ================= DATE & TIME UTILITIES ================= */

function getScriptTimeZone() {
  return Session.getScriptTimeZone() || "Africa/Kampala";
}

function formatIsoDate(dateObj, tz) {
  return Utilities.formatDate(dateObj, tz || getScriptTimeZone(), "yyyy-MM-dd");
}

function formatTime12h(dateObj, tz) {
  return Utilities.formatDate(dateObj, tz || getScriptTimeZone(), "hh:mm:ss a");
}

function normalizeDateCell(val, tz) {
  if (!val) {
    return "";
  }
  if (Object.prototype.toString.call(val) === "[object Date]" && !isNaN(val.getTime())) {
    return formatIsoDate(val, tz);
  }
  const str = String(val).trim();
  if (/^\d{4}-\d{2}-\d{2}$/.test(str)) {
    return str;
  }
  const parsed = new Date(str);
  if (!isNaN(parsed.getTime())) {
    return formatIsoDate(parsed, tz);
  }
  return str;
}

function parseTimeToMinutes(timeStr) {
  if (!timeStr) {
    return null;
  }
  if (Object.prototype.toString.call(timeStr) === "[object Date]" && !isNaN(timeStr.getTime())) {
    return timeStr.getHours() * 60 + timeStr.getMinutes() + timeStr.getSeconds() / 60;
  }
  const s = String(timeStr).trim();

  const m24 = s.match(/^(\d{1,2}):(\d{2})(?::(\d{2}))?$/);
  if (m24 && !/am|pm/i.test(s)) {
    const h = Number(m24[1]);
    const m = Number(m24[2]);
    const sec = Number(m24[3] || 0);
    return h * 60 + m + sec / 60;
  }

  const m12 = s.match(/^(\d{1,2}):(\d{2})(?::(\d{2}))?\s*(AM|PM)$/i);
  if (m12) {
    let h = Number(m12[1]);
    const m = Number(m12[2]);
    const sec = Number(m12[3] || 0);
    const mer = m12[4].toUpperCase();
    if (mer === "PM" && h < 12) {
      h += 12;
    }
    if (mer === "AM" && h === 12) {
      h = 0;
    }
    return h * 60 + m + sec / 60;
  }

  return null;
}

/* ================= STAFF & ATTENDANCE OPERATIONS ================= */

function getAllStaffRows() {
  const ss = ensureAllSheetsExist();
  const sheet = getSheetCaseInsensitive(ss, SHEET_NAMES.STAFF);
  const rows = sheet.getDataRange().getValues();
  const staff = [];

  for (let i = 1; i < rows.length; i++) {
    const r = rows[i];
    const id = String(r[0] || "").trim();
    if (!id) {
      continue;
    }
    staff.push({
      rowIndex: i + 1,
      id: id,
      name: String(r[1] || "").trim(),
      department: String(r[2] || "").trim(),
      pin: String(r[3] || "").trim(),
      status: String(r[4] || "Active").trim() || "Active",
      hourlyRate: r[5] !== "" && r[5] !== null && r[5] !== undefined ? Number(r[5]) : null,
      cardUid: String(r[6] || "").trim(),
      biometricId: String(r[7] || "").trim()
    });
  }
  return staff;
}

function getStaffDashboard() {
  const tz = getScriptTimeZone();
  const now = new Date();
  const todayStr = formatIsoDate(now, tz);

  const staffList = getAllStaffRows();
  const ss = ensureAllSheetsExist();
  const attSheet = getSheetCaseInsensitive(ss, SHEET_NAMES.ATTENDANCE);
  const attRows = attSheet.getDataRange().getValues();

  const todayMap = {};
  for (let i = 1; i < attRows.length; i++) {
    const dStr = normalizeDateCell(attRows[i][0], tz);
    if (dStr === todayStr) {
      const sid = String(attRows[i][1] || "").trim();
      todayMap[sid] = {
        timeIn: attRows[i][4] ? String(attRows[i][4]).trim() : "",
        timeOut: attRows[i][5] ? String(attRows[i][5]).trim() : "",
        status: attRows[i][6] ? String(attRows[i][6]).trim() : ""
      };
    }
  }

  return staffList.map(function(s) {
    const log = todayMap[s.id] || {};
    return {
      id: s.id,
      name: s.name,
      department: s.department,
      status: s.status,
      timeIn: log.timeIn || "",
      timeOut: log.timeOut || "",
      attendanceStatus: log.status || ""
    };
  });
}

function recordAttendance(staffId, credential, attendanceAction, snapshotDataUrl, authMeta) {
  const tz = getScriptTimeZone();
  const now = new Date();
  const todayStr = formatIsoDate(now, tz);
  const timeStr = formatTime12h(now, tz);

  const staffList = getAllStaffRows();
  const staff = staffList.find(function(s) {
    return s.id === String(staffId || "").trim();
  });
  if (!staff) {
    return { success: false, message: "Staff member not found." };
  }

  const mode = (authMeta && authMeta.mode) ? String(authMeta.mode).toUpperCase() : "PIN";
  const cred = String(credential || "").trim();
  if (!cred) {
    return { success: false, message: "Credential is required." };
  }

  let authorized = false;
  if (mode === "PIN") {
    authorized = (cred === staff.pin);
  } else if (mode === "RFID") {
    authorized = Boolean(staff.cardUid && cred.toLowerCase() === staff.cardUid.toLowerCase()) || (cred === staff.pin);
  } else if (mode === "BIOMETRIC") {
    authorized = Boolean(staff.biometricId && cred.toLowerCase() === staff.biometricId.toLowerCase()) || (cred === staff.pin);
  }

  if (!authorized) {
    return { success: false, message: "Invalid " + mode + " credential for " + staff.name + "." };
  }

  const settings = getKioskSettings();
  const lateThresholdMins = settings.lateHour * 60 + settings.lateMinute;
  const currentMins = now.getHours() * 60 + now.getMinutes();

  const ss = ensureAllSheetsExist();
  const attSheet = getSheetCaseInsensitive(ss, SHEET_NAMES.ATTENDANCE);
  const rows = attSheet.getDataRange().getValues();

  let existingRowIdx = -1;
  for (let i = 1; i < rows.length; i++) {
    const dStr = normalizeDateCell(rows[i][0], tz);
    const sid = String(rows[i][1] || "").trim();
    if (dStr === todayStr && sid === staff.id) {
      existingRowIdx = i + 1;
      break;
    }
  }

  if (attendanceAction === "IN") {
    if (existingRowIdx !== -1 && attSheet.getRange(existingRowIdx, 5).getValue()) {
      return { success: false, message: staff.name + " has already signed in today." };
    }
    const status = currentMins > lateThresholdMins ? "Late" : "On Time";
    if (existingRowIdx !== -1) {
      attSheet.getRange(existingRowIdx, 5).setValue(timeStr);
      attSheet.getRange(existingRowIdx, 7).setValue(status);
      attSheet.getRange(existingRowIdx, 9).setValue(mode);
    } else {
      attSheet.appendRow([todayStr, staff.id, staff.name, staff.department, timeStr, "", status, 0, mode]);
    }
  } else if (attendanceAction === "OUT") {
    if (existingRowIdx === -1) {
      return { success: false, message: "Please sign in first before signing out." };
    }
    const timeInVal = attSheet.getRange(existingRowIdx, 5).getValue();
    const inMins = parseTimeToMinutes(timeInVal);
    const outMins = parseTimeToMinutes(timeStr);
    let hours = 0;
    if (inMins !== null && outMins !== null && outMins >= inMins) {
      hours = Number(((outMins - inMins) / 60).toFixed(2));
    }
    attSheet.getRange(existingRowIdx, 6).setValue(timeStr);
    attSheet.getRange(existingRowIdx, 8).setValue(hours);
  } else {
    return { success: false, message: "Invalid attendance action." };
  }

  if (snapshotDataUrl && String(snapshotDataUrl).startsWith("data:image/")) {
    const snapSheet = getSheetCaseInsensitive(ss, SHEET_NAMES.SNAPSHOTS);
    snapSheet.appendRow([
      now.toISOString(),
      todayStr,
      staff.id,
      staff.name,
      attendanceAction === "IN" ? "Sign In" : "Sign Out",
      timeStr,
      snapshotDataUrl
    ]);
  }

  return {
    success: true,
    message: (attendanceAction === "IN" ? "Signed in " : "Signed out ") + staff.name + " at " + timeStr
  };
}

function changeOwnPin(staffId, currentPin, newPin) {
  if (!/^\d{4}$/.test(String(newPin || "").trim())) {
    return { success: false, message: "New PIN must be exactly 4 digits." };
  }
  const ss = ensureAllSheetsExist();
  const sheet = getSheetCaseInsensitive(ss, SHEET_NAMES.STAFF);
  const rows = sheet.getDataRange().getValues();

  for (let i = 1; i < rows.length; i++) {
    if (String(rows[i][0] || "").trim() === String(staffId || "").trim()) {
      if (String(rows[i][3] || "").trim() !== String(currentPin || "").trim()) {
        return { success: false, message: "Current PIN is incorrect." };
      }
      sheet.getRange(i + 1, 4).setValue(String(newPin).trim());
      return { success: true, message: "Your PIN has been updated." };
    }
  }
  return { success: false, message: "Staff record not found." };
}

/* ================= ADMIN MANAGEMENT FUNCTIONS ================= */

function addStaffMember(token, staffId, name, department, pin, hourlyRate, cardUid, biometricId) {
  assertAdminSession(token);
  const cleanId = String(staffId || "").trim();
  const cleanName = String(name || "").trim();
  const cleanDept = String(department || "").trim();
  const cleanPin = String(pin || "").trim();

  if (!cleanId || !cleanName || !cleanDept || !/^\d{4}$/.test(cleanPin)) {
    return { success: false, message: "Provide valid Staff ID, Name, Department, and 4-digit PIN." };
  }

  const ss = ensureAllSheetsExist();
  const sheet = getSheetCaseInsensitive(ss, SHEET_NAMES.STAFF);
  const rows = sheet.getDataRange().getValues();

  for (let i = 1; i < rows.length; i++) {
    if (String(rows[i][0] || "").trim().toLowerCase() === cleanId.toLowerCase()) {
      return { success: false, message: "Staff ID already exists." };
    }
  }

  const rateVal = hourlyRate !== undefined && hourlyRate !== null && hourlyRate !== "" ? Number(hourlyRate) : "";
  sheet.appendRow([
    cleanId,
    cleanName,
    cleanDept,
    cleanPin,
    "Active",
    rateVal,
    String(cardUid || "").trim(),
    String(biometricId || "").trim()
  ]);

  return { success: true, message: "Added " + cleanName + " (" + cleanId + ")." };
}

function resetStaffPin(token, staffId, newPin) {
  assertAdminSession(token);
  if (!/^\d{4}$/.test(String(newPin || "").trim())) {
    return { success: false, message: "New PIN must be 4 digits." };
  }
  const ss = ensureAllSheetsExist();
  const sheet = getSheetCaseInsensitive(ss, SHEET_NAMES.STAFF);
  const rows = sheet.getDataRange().getValues();

  for (let i = 1; i < rows.length; i++) {
    if (String(rows[i][0] || "").trim() === String(staffId || "").trim()) {
      sheet.getRange(i + 1, 4).setValue(String(newPin).trim());
      return { success: true, message: "PIN reset for " + rows[i][1] + "." };
    }
  }
  return { success: false, message: "Staff member not found." };
}

function updateStaffStatusOrDetails(token, staffId, status, name, department, hourlyRate, cardUid, biometricId) {
  assertAdminSession(token);
  const ss = ensureAllSheetsExist();
  const sheet = getSheetCaseInsensitive(ss, SHEET_NAMES.STAFF);
  const rows = sheet.getDataRange().getValues();

  for (let i = 1; i < rows.length; i++) {
    if (String(rows[i][0] || "").trim() === String(staffId || "").trim()) {
      const rIdx = i + 1;
      if (name) {
        sheet.getRange(rIdx, 2).setValue(name);
      }
      if (department) {
        sheet.getRange(rIdx, 3).setValue(department);
      }
      if (status) {
        sheet.getRange(rIdx, 5).setValue(status);
      }
      if (hourlyRate !== undefined && hourlyRate !== null && hourlyRate !== "") {
        sheet.getRange(rIdx, 6).setValue(Number(hourlyRate));
      }
      if (cardUid) {
        sheet.getRange(rIdx, 7).setValue(cardUid);
      }
      if (biometricId) {
        sheet.getRange(rIdx, 8).setValue(biometricId);
      }
      return { success: true, message: "Updated staff record for " + sheet.getRange(rIdx, 2).getValue() + "." };
    }
  }
  return { success: false, message: "Staff member not found." };
}

function overrideAttendanceLog(token, overrideData) {
  assertAdminSession(token);
  const tz = getScriptTimeZone();
  const d = overrideData || {};
  const staffId = String(d.staffId || "").trim();
  const dateStr = normalizeDateCell(d.dateStr, tz);
  const staff = getAllStaffRows().find(function(s) {
    return s.id === staffId;
  });

  if (!staff || !dateStr) {
    return { success: false, message: "Select a valid staff member and date." };
  }

  const timeInFormatted = d.timeIn ? formatTime12h(new Date(dateStr + "T" + d.timeIn + ":00"), tz) : "";
  const timeOutFormatted = d.timeOut ? formatTime12h(new Date(dateStr + "T" + d.timeOut + ":00"), tz) : "";
  const status = String(d.status || "On Time");

  let hours = 0;
  const inMins = parseTimeToMinutes(timeInFormatted);
  const outMins = parseTimeToMinutes(timeOutFormatted);
  if (inMins !== null && outMins !== null && outMins >= inMins) {
    hours = Number(((outMins - inMins) / 60).toFixed(2));
  }

  const ss = ensureAllSheetsExist();
  const attSheet = getSheetCaseInsensitive(ss, SHEET_NAMES.ATTENDANCE);
  const rows = attSheet.getDataRange().getValues();

  for (let i = 1; i < rows.length; i++) {
    if (normalizeDateCell(rows[i][0], tz) === dateStr && String(rows[i][1] || "").trim() === staffId) {
      const rIdx = i + 1;
      if (timeInFormatted) {
        attSheet.getRange(rIdx, 5).setValue(timeInFormatted);
      }
      if (timeOutFormatted) {
        attSheet.getRange(rIdx, 6).setValue(timeOutFormatted);
      }
      attSheet.getRange(rIdx, 7).setValue(status);
      attSheet.getRange(rIdx, 8).setValue(hours);
      return { success: true, message: "Attendance updated for " + staff.name + " on " + dateStr + "." };
    }
  }

  attSheet.appendRow([dateStr, staff.id, staff.name, staff.department, timeInFormatted, timeOutFormatted, status, hours, "ADMIN_OVERRIDE"]);
  return { success: true, message: "Inserted attendance override for " + staff.name + " on " + dateStr + "." };
}

function getDailyAttendanceReport(token, dateStr) {
  assertAdminSession(token);
  const tz = getScriptTimeZone();
  const targetDate = normalizeDateCell(dateStr || new Date(), tz);
  const staffList = getAllStaffRows().filter(function(s) {
    return s.status === "Active";
  });

  const ss = ensureAllSheetsExist();
  const attSheet = getSheetCaseInsensitive(ss, SHEET_NAMES.ATTENDANCE);
  const rows = attSheet.getDataRange().getValues();

  const records = [];
  const loggedIds = new Set();

  for (let i = 1; i < rows.length; i++) {
    if (normalizeDateCell(rows[i][0], tz) === targetDate) {
      const sid = String(rows[i][1] || "").trim();
      loggedIds.add(sid);
      records.push({
        date: targetDate,
        staffId: sid,
        name: String(rows[i][2] || "").trim(),
        department: String(rows[i][3] || "").trim(),
        timeIn: String(rows[i][4] || "").trim(),
        timeOut: String(rows[i][5] || "").trim(),
        status: String(rows[i][6] || "").trim(),
        hours: Number(rows[i][7] || 0)
      });
    }
  }

  const absentees = staffList
    .filter(function(s) {
      return !loggedIds.has(s.id);
    })
    .map(function(s) {
      return { id: s.id, name: s.name, department: s.department };
    });

  return { date: targetDate, records: records, absentees: absentees };
}

function getRecentSnapshots(token, dateStr) {
  assertAdminSession(token);
  const tz = getScriptTimeZone();
  const targetDate = normalizeDateCell(dateStr || new Date(), tz);
  const ss = ensureAllSheetsExist();
  const snapSheet = getSheetCaseInsensitive(ss, SHEET_NAMES.SNAPSHOTS);
  const rows = snapSheet.getDataRange().getValues();
  const items = [];

  for (let i = 1; i < rows.length; i++) {
    if (normalizeDateCell(rows[i][1], tz) === targetDate) {
      items.push({
        timestamp: String(rows[i][0] || ""),
        date: targetDate,
        staffId: String(rows[i][2] || ""),
        name: String(rows[i][3] || ""),
        action: String(rows[i][4] || ""),
        time: String(rows[i][5] || ""),
        imageUrl: String(rows[i][6] || "")
      });
    }
  }
  return items;
}

/* ================= PAYROLL & SHIFT REPORTS ================= */

function generatePayrollSummary(token, startDate, endDate, saveToSheet, deductionsMap) {
  assertAdminSession(token);
  const tz = getScriptTimeZone();
  const startStr = normalizeDateCell(startDate, tz);
  const endStr = normalizeDateCell(endDate, tz);
  const settings = getKioskSettings();
  const staffList = getAllStaffRows();
  const dedMap = deductionsMap || {};

  const summaryMap = {};
  staffList.forEach(function(s) {
    summaryMap[s.id] = {
      staffId: s.id,
      name: s.name,
      department: s.department,
      days: 0,
      late: 0,
      openShifts: 0,
      hours: 0,
      rate: s.hourlyRate !== null ? s.hourlyRate : settings.hourlyRate,
      gross: 0,
      deduction: Number(dedMap[s.id] || 0),
      net: 0
    };
  });

  const ss = ensureAllSheetsExist();
  const attSheet = getSheetCaseInsensitive(ss, SHEET_NAMES.ATTENDANCE);
  const rows = attSheet.getDataRange().getValues();

  for (let i = 1; i < rows.length; i++) {
    const dStr = normalizeDateCell(rows[i][0], tz);
    if (!dStr || (startStr && dStr < startStr) || (endStr && dStr > endStr)) {
      continue;
    }

    const sid = String(rows[i][1] || "").trim();
    if (!summaryMap[sid]) {
      summaryMap[sid] = {
        staffId: sid,
        name: String(rows[i][2] || sid),
        department: String(rows[i][3] || ""),
        days: 0,
        late: 0,
        openShifts: 0,
        hours: 0,
        rate: settings.hourlyRate,
        gross: 0,
        deduction: Number(dedMap[sid] || 0),
        net: 0
      };
    }

    const item = summaryMap[sid];
    const tIn = String(rows[i][4] || "").trim();
    const tOut = String(rows[i][5] || "").trim();
    const st = String(rows[i][6] || "").trim();
    let hrs = Number(rows[i][7] || 0);

    if (tIn) {
      item.days += 1;
    }
    if (st.toLowerCase().includes("late")) {
      item.late += 1;
    }
    if (tIn && !tOut) {
      item.openShifts += 1;
    }

    if (!hrs && tIn && tOut) {
      const m1 = parseTimeToMinutes(tIn);
      const m2 = parseTimeToMinutes(tOut);
      if (m1 !== null && m2 !== null && m2 >= m1) {
        hrs = Number(((m2 - m1) / 60).toFixed(2));
      }
    }
    item.hours = Number((item.hours + hrs).toFixed(2));
  }

  const results = Object.keys(summaryMap).map(function(k) {
    const r = summaryMap[k];
    r.gross = Math.round(r.hours * r.rate);
    r.net = Math.max(0, r.gross - r.deduction);
    return r;
  });

  if (saveToSheet) {
    const salSheet = getSheetCaseInsensitive(ss, SHEET_NAMES.SALARY);
    const stamp = new Date().toISOString();
    results.forEach(function(r) {
      salSheet.appendRow([
        stamp, startStr, endStr, r.staffId, r.name, r.days, r.late, r.openShifts,
        r.hours, r.rate, r.gross, r.deduction, r.net
      ]);
    });
  }

  return results;
}

function getStaffShiftBreakdown(token, staffId, startDate, endDate) {
  assertAdminSession(token);
  const tz = getScriptTimeZone();
  const startStr = normalizeDateCell(startDate, tz);
  const endStr = normalizeDateCell(endDate, tz);
  const filterId = String(staffId || "").trim();
  const settings = getKioskSettings();

  const rateLookup = {};
  getAllStaffRows().forEach(function(s) {
    rateLookup[s.id] = s.hourlyRate !== null ? s.hourlyRate : settings.hourlyRate;
  });

  const ss = ensureAllSheetsExist();
  const attSheet = getSheetCaseInsensitive(ss, SHEET_NAMES.ATTENDANCE);
  const rows = attSheet.getDataRange().getValues();
  const shifts = [];

  for (let i = 1; i < rows.length; i++) {
    const dStr = normalizeDateCell(rows[i][0], tz);
    const sid = String(rows[i][1] || "").trim();
    if (!dStr) {
      continue;
    }
    if (startStr && dStr < startStr) {
      continue;
    }
    if (endStr && dStr > endStr) {
      continue;
    }
    if (filterId && sid !== filterId) {
      continue;
    }

    const hrs = Number(rows[i][7] || 0);
    const rate = rateLookup[sid] !== undefined ? rateLookup[sid] : settings.hourlyRate;
    shifts.push({
      date: dStr,
      staffId: sid,
      name: String(rows[i][2] || ""),
      timeIn: String(rows[i][4] || ""),
      timeOut: String(rows[i][5] || ""),
      status: String(rows[i][6] || ""),
      hours: hrs,
      rate: rate,
      pay: Math.round(hrs * rate)
    });
  }

  return shifts;
}

function saveAdminSettings(token, settingsData) {
  assertAdminSession(token);
  const d = settingsData || {};
  if (d.schoolName !== undefined) {
    setSettingValue("schoolName", String(d.schoolName));
  }
  if (d.hourlyRate !== undefined) {
    setSettingValue("hourlyRate", Number(d.hourlyRate));
  }
  if (d.lateHour !== undefined) {
    setSettingValue("lateHour", Number(d.lateHour));
  }
  if (d.lateMinute !== undefined) {
    setSettingValue("lateMinute", Number(d.lateMinute));
  }
  if (d.bgImageUrl !== undefined) {
    setSettingValue("bgImageUrl", String(d.bgImageUrl));
  }
  if (d.newSuperPass && String(d.newSuperPass).trim().length >= 6) {
    setSettingValue("superAdminPassword", String(d.newSuperPass).trim());
  }
  return { success: true, message: "System settings saved." };
}
