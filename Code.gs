/**
 * Payment Tracking Dashboard - Google Apps Script Backend
 */

const SPREADSHEET_ID = '1jz5tkXZpRWdDx4-YwoUpe0LqM9raZ3AayWyX8oiROso';
const SHEET_NAME = 'payment';

// ================= LOGIN / AUTH =================
// Accounts live in a "users" tab of the same spreadsheet: username | salt | passwordHash | active.
// Passwords are NEVER stored in plain text (salted SHA-256).
// Create / reset users by running resetAdminLogin() or changePassword() from the Apps Script editor.
// A successful login returns a random session token kept in CacheService for SESSION_SECONDS;
// every data function below requires a valid token.
const USERS_SHEET_NAME = 'users';
const SESSION_SECONDS = 6 * 60 * 60;      // 6 hours (CacheService maximum)
const MAX_FAILED_ATTEMPTS = 5;            // per username ...
const LOCKOUT_SECONDS = 10 * 60;          // ... then locked for 10 minutes

function sha256Hex_(text) {
  const bytes = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, text, Utilities.Charset.UTF_8);
  return bytes.map(function (b) { return ('0' + (b & 0xff).toString(16)).slice(-2); }).join('');
}

function getUsersSheet_(createIfMissing) {
  const ss = SPREADSHEET_ID ? SpreadsheetApp.openById(SPREADSHEET_ID) : SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(USERS_SHEET_NAME);
  if (!sh && createIfMissing) {
    sh = ss.insertSheet(USERS_SHEET_NAME);
    sh.appendRow(['username', 'salt', 'passwordHash', 'active']);
    sh.setFrozenRows(1);
  }
  // Force username/salt/hash columns to plain text so Sheets never turns them into numbers
  if (sh) sh.getRange('A:C').setNumberFormat('@');
  return sh;
}

/** Blocks web visitors: only the script owner (running from the editor) passes. */
function assertOwner_() {
  const active = Session.getActiveUser().getEmail();
  if (!active || active !== Session.getEffectiveUser().getEmail()) throw new Error('Not allowed');
}

/**
 * Creates a user, or resets the password of an existing one.
 * Private (trailing _), so the web page cannot call it directly.
 */
function addUser_(username, password) {
  username = String(username || '').trim();
  password = String(password || '');
  if (!username || password.length < 6) throw new Error('Username required and password must be at least 6 characters.');
  const sh = getUsersSheet_(true);
  const salt = Utilities.getUuid().replace(/-/g, '');
  const hash = sha256Hex_(salt + ':' + password);
  const data = sh.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][0]).trim().toLowerCase() === username.toLowerCase()) {
      sh.getRange(i + 1, 1, 1, 4).setValues([[username, salt, hash, true]]);
      return 'Updated user: ' + username;
    }
  }
  sh.appendRow([username, salt, hash, true]);
  return 'Created user: ' + username;
}

/** Unlocks a username after too many failed attempts. */
function resetLoginLock(username) {
  assertOwner_();
  const key = 'fail_' + sha256Hex_(String(username || '').trim().toLowerCase());
  CacheService.getScriptCache().remove(key);
  return 'Unlocked: ' + username;
}

/**
 * RESET LOGIN: type NEW_PASSWORD (6+ characters), run this ONCE from the editor,
 * then change it back to a placeholder so the password isn't left in your code.
 */
function resetAdminLogin() {
  assertOwner_();
  const NEW_PASSWORD = '';
  Logger.log(addUser_('admin', NEW_PASSWORD));
  Logger.log(resetLoginLock('admin'));
}

/**
 * CHANGE PASSWORD / ADD USER: edit USERNAME and NEW_PASSWORD (6+ characters), run from the
 * editor, then remove the password from the code. A new username creates a new user.
 */
function changePassword() {
  assertOwner_();
  const USERNAME = 'admin';
  const NEW_PASSWORD = '';
  Logger.log(addUser_(USERNAME, NEW_PASSWORD));
  Logger.log(resetLoginLock(USERNAME));
}

/**
 * SET + TEST: sets the password, clears any lockout, then runs the real login() and logs
 * the result. Edit USER / PASS, choose this function in the dropdown and click Run.
 */
function setAndTestLogin() {
  assertOwner_();
  const USER = 'admin';
  const PASS = '';
  Logger.log(addUser_(USER, PASS));
  Logger.log(resetLoginLock(USER));
  const result = login(USER, PASS);
  Logger.log('Login test: ' + JSON.stringify({ success: result.success, error: result.error || '' }));
}

/** Run from the editor to see exactly why a login fails. */
function diagnoseLogin() {
  assertOwner_();
  const USER = 'admin', PASS = '';   // type the password to test, then remove it
  const sh = getUsersSheet_(false);
  if (!sh) return Logger.log('No "users" sheet found.');
  const data = sh.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][0]).trim().toLowerCase() === USER.toLowerCase()) {
      Logger.log('User found. active=' + data[i][3]);
      Logger.log('Salt type: ' + typeof data[i][1] + ', hash type: ' + typeof data[i][2]);
      Logger.log('Hash matches: ' + (sha256Hex_(String(data[i][1]).trim() + ':' + PASS) === String(data[i][2]).trim()));
      return;
    }
  }
  Logger.log('User "' + USER + '" not found in users sheet.');
}

// Called from the login screen. Returns { success, token, username } or { success:false, error }.
function login(username, password) {
  try {
    const user = String(username || '').trim();
    const pass = String(password || '');
    if (!user || !pass) return { success: false, error: 'Enter your username and password.' };

    const cache = CacheService.getScriptCache();
    const failKey = 'fail_' + sha256Hex_(user.toLowerCase());
    const fails = parseInt(cache.get(failKey) || '0', 10);
    if (fails >= MAX_FAILED_ATTEMPTS) {
      return { success: false, error: 'Too many failed attempts. Try again in 10 minutes.' };
    }

    const sh = getUsersSheet_(false);
    let ok = false;
    if (sh) {
      const data = sh.getDataRange().getValues();
      for (let i = 1; i < data.length; i++) {
        if (String(data[i][0]).trim().toLowerCase() !== user.toLowerCase()) continue;
        const flag = String(data[i][3]).trim().toUpperCase();
        const active = flag === '' || flag === 'TRUE';
        ok = active && sha256Hex_(String(data[i][1]).trim() + ':' + pass) === String(data[i][2]).trim();
        break;
      }
    }

    if (!ok) {
      cache.put(failKey, String(fails + 1), LOCKOUT_SECONDS);
      return { success: false, error: 'Invalid username or password.' };
    }

    cache.remove(failKey);
    const token = (Utilities.getUuid() + Utilities.getUuid()).replace(/-/g, '');
    cache.put('sess_' + token, user, SESSION_SECONDS);
    return { success: true, token: token, username: user };
  } catch (error) {
    return { success: false, error: 'Login error: ' + error.message };
  }
}

function logout(token) {
  try { CacheService.getScriptCache().remove('sess_' + String(token || '')); } catch (e) {}
  return true;
}

// ================= SETTINGS (callable from the web page) =================
// Usernames allowed to manage other users. Everyone else can only change their own password.
const ADMIN_USERNAMES = ['admin'];

function isAdmin_(username) {
  return ADMIN_USERNAMES.map(function (u) { return u.toLowerCase(); })
    .indexOf(String(username || '').trim().toLowerCase()) !== -1;
}

function findUserRow_(data, username) {
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][0]).trim().toLowerCase() === String(username || '').trim().toLowerCase()) return i;
  }
  return -1;
}

// Who am I + what may I do. Use it to decide which settings to show.
function getSettings(token) {
  const user = requireAuth_(token);
  return { success: true, username: user, isAdmin: isAdmin_(user), sessionHours: SESSION_SECONDS / 3600 };
}

// Any logged-in user: change own password (must supply the current one).
function changeMyPassword(token, currentPassword, newPassword) {
  const user = requireAuth_(token);
  try {
    const current = String(currentPassword || '');
    const next = String(newPassword || '');
    if (next.length < 6) return { success: false, error: 'New password must be at least 6 characters.' };
    if (next === current) return { success: false, error: 'New password must be different.' };

    const sh = getUsersSheet_(false);
    if (!sh) return { success: false, error: 'Users sheet not found.' };
    const data = sh.getDataRange().getValues();
    const i = findUserRow_(data, user);
    if (i === -1) return { success: false, error: 'User not found.' };
    const okCurrent = sha256Hex_(String(data[i][1]).trim() + ':' + current) === String(data[i][2]).trim();
    if (!okCurrent) return { success: false, error: 'Current password is incorrect.' };

    addUser_(user, next);
    return { success: true };
  } catch (error) {
    return { success: false, error: error.message };
  }
}

// Admin only: list users (never returns salts or hashes).
function listUsers(token) {
  const me = requireAuth_(token);
  if (!isAdmin_(me)) return { success: false, error: 'Admin only.' };
  const sh = getUsersSheet_(false);
  if (!sh) return { success: true, users: [] };
  const data = sh.getDataRange().getValues();
  const users = [];
  for (let i = 1; i < data.length; i++) {
    if (!String(data[i][0]).trim()) continue;
    const flag = String(data[i][3]).trim().toUpperCase();
    users.push({ username: String(data[i][0]).trim(), active: flag === '' || flag === 'TRUE' });
  }
  return { success: true, users: users };
}

// Admin only: create a user or reset someone's password.
function adminSaveUser(token, username, password) {
  const me = requireAuth_(token);
  if (!isAdmin_(me)) return { success: false, error: 'Admin only.' };
  try {
    return { success: true, message: addUser_(username, password) };
  } catch (error) {
    return { success: false, error: error.message };
  }
}

// Admin only: enable / disable a user (you cannot disable yourself).
function adminSetUserActive(token, username, active) {
  const me = requireAuth_(token);
  if (!isAdmin_(me)) return { success: false, error: 'Admin only.' };
  try {
    if (String(username || '').trim().toLowerCase() === me.toLowerCase() && !active) {
      return { success: false, error: 'You cannot disable your own account.' };
    }
    const sh = getUsersSheet_(false);
    if (!sh) return { success: false, error: 'Users sheet not found.' };
    const data = sh.getDataRange().getValues();
    const i = findUserRow_(data, username);
    if (i === -1) return { success: false, error: 'User not found.' };
    sh.getRange(i + 1, 4).setValue(!!active);
    return { success: true };
  } catch (error) {
    return { success: false, error: error.message };
  }
}

// Throws AUTH_REQUIRED unless the token belongs to a live session (and extends the session).
function requireAuth_(token) {
  const t = String(token || '');
  const cache = CacheService.getScriptCache();
  const user = t ? cache.get('sess_' + t) : null;
  if (!user) throw new Error('AUTH_REQUIRED');
  cache.put('sess_' + t, user, SESSION_SECONDS);
  return user;
}

function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('Payment Dashboard')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function getPaymentSheet_() {
  return SpreadsheetApp.openById(SPREADSHEET_ID).getSheetByName(SHEET_NAME);
}

function getPaymentData(token) {
  requireAuth_(token);
  const sheet = getPaymentSheet_();
  if (!sheet) throw new Error('Payment sheet not found.');
  const lastRow = sheet.getLastRow(), lastCol = sheet.getLastColumn();
  if (lastRow <= 1) return [];

  const data = sheet.getRange(1, 1, lastRow, lastCol).getValues();
  const headers = data[0].map(h => String(h).trim().toLowerCase());
  const colMap = buildColumnMap(headers);

  // Read display text for the travel date column only
  let travelIdx = headers.findIndex(h => /(travel|depart|trip|journey)/.test(h) && /date|day/.test(h));
  if (travelIdx === -1) travelIdx = headers.findIndex(h => /^(travel|departure|trip|journey)$/.test(h));
  const travel = travelIdx === -1 ? null :
    sheet.getRange(1, travelIdx + 1, lastRow, 1).getDisplayValues();

  const records = [];
  for (let i = 1; i < data.length; i++) {
    const record = parseRow(data[i], colMap, i + 1);
    if (!record) continue;
    record.rowNum = i + 1;
    record.travelDate = travel ? travel[i][0].trim() : '';
    records.push(record);
  }
  return records;
}

// Loads one row's full details, only when "View" is clicked
function getRecordDetails(rowNum, transactionId, token) {
  requireAuth_(token);
  const sheet = getPaymentSheet_();
  const n = Number(rowNum);
  if (!sheet || !Number.isInteger(n) || n < 2 || n > sheet.getLastRow()) return [];
  const lastCol = sheet.getLastColumn();
  const labels = sheet.getRange(1, 1, 1, lastCol).getDisplayValues()[0].map(h => h.trim());
  const range = sheet.getRange(n, 1, 1, lastCol);
  const colMap = buildColumnMap(labels.map(h => h.toLowerCase()));
  const record = parseRow(range.getValues()[0], colMap, n);
  if (!record || record.transactionId !== String(transactionId)) return []; // rows have moved
  return buildDetails(labels, range.getDisplayValues()[0]);
}

// Column aliases are listed in PRIORITY ORDER within each field. buildColumnMap walks
// each field's alias list in order and takes the first one found in the sheet's headers,
// rather than just taking whichever matching column happens to appear first in the sheet.
// This lets us prefer a phone-number column over a name/email column for "clientName"
// (the field the dashboard displays under "Client") without depending on column order.
const COLUMN_ALIASES = {
  date: ['date', 'start date', 'transaction date', 'payment date'],
  transactionId: ['transaction id', 'ticket code', 'txn id', 'transactionid', 'id', 'reference'],
  // Phone-number aliases come first so a phone column is preferred as the client
  // identifier; name/email/passenger remain as a fallback when no phone column exists.
  clientName: ['phone', 'phone number', 'phone no', 'contact number', 'contact no', 'mobile', 'mobile number', 'tel', 'telephone', 'whatsapp', 'client name', 'customer', 'customer name', 'name', 'email', 'passenger'],
  amount: ['amount', 'total', 'payment amount', 'price', 'fare'],
  status: ['status', 'payment status'],
  paymentMethod: ['payment method', 'method', 'bank', 'payment type', 'channel'],
  category: ['category', 'type', 'payment category', 'booking type'],
  // Destination / route column, used by the "Top Routes by Revenue" chart and "All Routes" table
  destination: ['destination', 'route', 'to', 'drop off', 'drop-off', 'dropoff', 'arrival', 'endpoint', 'end point'],
  // OTA / booking source column (column G, header "Type" in this sheet). Values here are
  // either a payment channel (Website, APP, ABA (Mini App)) or a named OTA booking source
  // (RED Bus, VET digital, Book Me Bus, 12Go) - the front-end OTA tab filters to just the latter.
  ota: ['ota', 'ota source', 'booking platform', 'booking source', 'platform', 'agent', 'source', 'type'],
  notes: ['notes', 'note', 'comments', 'remark', 'description', 'feedback']
};

function buildColumnMap(headers) {
  const map = {};

  for (const [field, aliases] of Object.entries(COLUMN_ALIASES)) {
    for (let a = 0; a < aliases.length; a++) {
      const idx = headers.indexOf(aliases[a]);
      if (idx !== -1) {
        map[field] = idx;
        break; // stop at the first (highest-priority) alias that matches a header
      }
    }
  }
  return map;
}

// Normalizes a phone number for consistent display: keeps a leading "+" if present,
// strips everything else that isn't a digit. Left as a light touch (no assumptions
// about country code formatting) so real numbers from the sheet aren't mangled.
function normalizePhone(raw) {
  const s = String(raw == null ? '' : raw).trim();
  if (!s) return '';
  const hasPlus = s.startsWith('+');
  const digits = s.replace(/[^\d]/g, '');
  return digits ? (hasPlus ? '+' + digits : digits) : s;
}

// Every non-empty column of a row as {label, value} (header name + displayed text),
// so the dashboard's "View" popup can show the full record whatever the sheet columns are.
function buildDetails(headerLabels, displayRow) {
  const out = [];
  for (let j = 0; j < headerLabels.length; j++) {
    const value = String(displayRow[j] == null ? '' : displayRow[j]).trim();
    if (!value) continue;
    out.push({ label: headerLabels[j] || ('Column ' + (j + 1)), value: value });
  }
  return out;
}

function parseRow(row, colMap, rowNum) {
  try {
    const dateVal = colMap.date !== undefined ? row[colMap.date] : '';
    const txnId = colMap.transactionId !== undefined ? String(row[colMap.transactionId]).trim() : '';
    const clientNameRaw = colMap.clientName !== undefined ? row[colMap.clientName] : '';
    // If the matched column looks like a phone number (mostly digits), normalize it;
    // otherwise leave name/email text as-is.
    const clientNameStr = String(clientNameRaw == null ? '' : clientNameRaw).trim();
    const looksLikePhone = /^[+\d][\d\s\-().]{5,}$/.test(clientNameStr);
    const clientName = looksLikePhone ? normalizePhone(clientNameStr) : clientNameStr;
    const amountRaw = colMap.amount !== undefined ? row[colMap.amount] : 0;
    const statusRaw = colMap.status !== undefined ? String(row[colMap.status]).trim() : '';
    const methodRaw = colMap.paymentMethod !== undefined ? String(row[colMap.paymentMethod]).trim() : '';
    const categoryRaw = colMap.category !== undefined ? String(row[colMap.category]).trim() : '';
    const destinationRaw = colMap.destination !== undefined ? String(row[colMap.destination]).trim() : '';
    const otaRaw = colMap.ota !== undefined ? String(row[colMap.ota]).trim() : '';
    const notesRaw = colMap.notes !== undefined ? String(row[colMap.notes]).trim() : '';

    if (!txnId && !clientName && !amountRaw) return null;

    let amount = 0;
    if (typeof amountRaw === 'number') {
      amount = amountRaw;
    } else {
      const cleaned = String(amountRaw).replace(/[$,\s]/g, '');
      amount = parseFloat(cleaned) || 0;
    }

    return {
      date: parseDateFlexible(dateVal) || 'N/A',
      transactionId: txnId || 'TXN-' + rowNum,
      clientName: clientName || 'Unknown',
      amount: amount,
      status: normalizeStatus(statusRaw),
      paymentMethod: methodRaw || 'Other',
      category: categoryRaw || 'General',
      destination: destinationRaw || 'Unknown',
      // Booking source (OTA) column. Empty cells are treated as "Direct" (no third-party OTA).
      ota: otaRaw || 'Direct',
      notes: notesRaw || ''
    };
  } catch (error) {
    return null;
  }
}

// Plain JavaScript date formatting (uses the script time zone) - much faster than
// calling Utilities.formatDate() for every row
function formatYmd_(d) {
  return d.getFullYear() + '-' + String(d.getMonth() + 1).padStart(2, '0') +
         '-' + String(d.getDate()).padStart(2, '0');
}

function parseDateFlexible(dateVal) {
  if (dateVal instanceof Date && !isNaN(dateVal.getTime())) return formatYmd_(dateVal);
  const raw = String(dateVal || '').trim();
  if (!raw) return '';
  let m = raw.match(/^(\d{4})[-\/](\d{1,2})[-\/](\d{1,2})$/);
  if (m) return `${m[1]}-${m[2].padStart(2, '0')}-${m[3].padStart(2, '0')}`;
  m = raw.match(/^(\d{1,2})[-\/](\d{1,2})[-\/](\d{2,4})$/);
  if (m) {
    const y = m[3].length === 2 ? '20' + m[3] : m[3];
    return `${y}-${m[1].padStart(2, '0')}-${m[2].padStart(2, '0')}`;
  }
  const parsed = new Date(raw);
  return isNaN(parsed.getTime()) ? raw : formatYmd_(parsed);
}

function normalizeStatus(rawStatus) {
  const s = rawStatus.toUpperCase().trim();
  if (s === 'SUCCESS' || s === 'PAID' || s === 'COMPLETED' || s === 'CONFIRMED') return 'Paid';
  if (s === 'PENDING' || s === 'PROCESSING' || s === 'WAITING') return 'Pending';
  if (s === 'DECLINED' || s === 'OVERDUE' || s === 'CANCELLED' || s === 'REJECTED') return 'Overdue';
  if (s === 'REFUNDED') return 'Refunded';
  return 'Pending';
}

// Statuses the dashboard is allowed to write back to the sheet.
// Kept in sync with normalizeStatus()'s output values.
const ALLOWED_STATUSES = ['Paid', 'Pending', 'Overdue', 'Refunded'];

/**
 * Updates a payment record's status by transaction ID.
 * Finds the row in the "payment" sheet matching the transaction ID column
 * and overwrites its status cell with newStatus.
 * newStatus must be one of ALLOWED_STATUSES ('Paid', 'Pending', 'Overdue', 'Refunded').
 * Note: 'Overdue' is displayed as "Declined" in the UI, but stored as 'Overdue'
 * so normalizeStatus() reads it back consistently.
 */
function updatePaymentStatus(transactionId, newStatus, token) {
  requireAuth_(token);
  try {
    const txnId = String(transactionId || '').trim();
    if (!txnId) return { success: false, error: 'No transaction ID provided.' };

    const status = String(newStatus || '').trim();
    if (ALLOWED_STATUSES.indexOf(status) === -1) {
      return { success: false, error: 'Invalid status: ' + status };
    }

    const ss = SPREADSHEET_ID ? SpreadsheetApp.openById(SPREADSHEET_ID) : SpreadsheetApp.getActiveSpreadsheet();
    if (!ss) return { success: false, error: 'Spreadsheet not found.' };

    const sheet = ss.getSheetByName(SHEET_NAME);
    if (!sheet) return { success: false, error: 'Payment sheet not found.' };

    const data = sheet.getDataRange().getValues();
    if (data.length <= 1) return { success: false, error: 'No payment data found.' };

    const headers = data[0].map(h => String(h).trim().toLowerCase());
    const colMap = buildColumnMap(headers);

    if (colMap.status === undefined) {
      return { success: false, error: 'No status column found in the sheet.' };
    }

    // Find the row whose transaction ID matches. If the sheet has no
    // transaction ID column, fall back to the same generated ID scheme
    // used by parseRow ("TXN-" + rowNum).
    for (let i = 1; i < data.length; i++) {
      const rowTxnId = colMap.transactionId !== undefined
        ? String(data[i][colMap.transactionId]).trim()
        : ('TXN-' + (i + 1));

      if (rowTxnId === txnId) {
        // Sheet rows are 1-indexed and include the header row, so the
        // actual sheet row number is i + 1.
        sheet.getRange(i + 1, colMap.status + 1).setValue(status);
        return { success: true, transactionId: txnId, status: status };
      }
    }

    return { success: false, error: 'Transaction ID not found: ' + txnId };
  } catch (error) {
    return { success: false, error: error.message };
  }
}

// ======================================================================
// ===== ADMIN TOOLS (run from the Apps Script editor only) =============
// ======================================================================

// ---- 1) DIAGNOSE: shows which spreadsheet/tab the dashboard reads and rows per month ----
function diagnoseData() {
  assertOwner_();
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  Logger.log('Spreadsheet: ' + ss.getName() + ' | ' + ss.getUrl());
  const sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) { Logger.log('Tab "' + SHEET_NAME + '" not found.'); return; }
  const data = sheet.getDataRange().getValues();
  Logger.log('Tab: ' + SHEET_NAME + ' | total rows (incl. header): ' + data.length);

  const headers = data[0].map(h => String(h).trim().toLowerCase());
  const colMap = buildColumnMap(headers);
  if (colMap.date === undefined) { Logger.log('No date column found.'); return; }
  Logger.log('Date column used: "' + data[0][colMap.date] + '" (index ' + colMap.date + ')');
  Logger.log('All headers: ' + JSON.stringify(data[0]));

  const counts = {};
  for (let i = 1; i < data.length; i++) {
    const m = String(parseDateFlexible(data[i][colMap.date])).substring(0, 7);
    counts[m] = (counts[m] || 0) + 1;
  }
  Logger.log('Rows per month: ' + JSON.stringify(counts));
}

// ---- 2) DELETE ONE MONTH (with preview + automatic backup) ----
const MONTH_TO_DELETE = '2026-08';   // format yyyy-MM  (change the year if needed)

// Step A: preview only - deletes nothing
function previewDeleteMonth() {
  assertOwner_();
  deleteMonthRows_(MONTH_TO_DELETE, false);
}

// Step B: really delete (makes a backup tab first)
function deleteMonth() {
  assertOwner_();
  deleteMonthRows_(MONTH_TO_DELETE, true);
}

function deleteMonthRows_(monthKey, doDelete) {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const sheet = ss.getSheetByName(SHEET_NAME);
  const data = sheet.getDataRange().getValues();
  const headers = data[0].map(h => String(h).trim().toLowerCase());
  const colMap = buildColumnMap(headers);
  if (colMap.date === undefined) throw new Error('Date column not found');

  const rows = [];
  for (let i = 1; i < data.length; i++) {
    const d = parseDateFlexible(data[i][colMap.date]);
    if (String(d).substring(0, 7) === monthKey) rows.push(i + 1); // sheet row number
  }

  Logger.log('Rows matching ' + monthKey + ': ' + rows.length);
  if (!doDelete || rows.length === 0) return;

  // Backup the whole tab before deleting
  const stamp = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyyMMdd_HHmm');
  sheet.copyTo(ss).setName('backup_payment_' + stamp);

  // Delete from the bottom up so row numbers don't shift
  for (let k = rows.length - 1; k >= 0; k--) sheet.deleteRow(rows[k]);
  Logger.log('Deleted ' + rows.length + ' rows');
}
