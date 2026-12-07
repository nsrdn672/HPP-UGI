/**
 * HPP Upper GI | Clinic Patient Registry — Google Apps Script version
 * Data lives in a "Registry" sheet of the spreadsheet this script is bound to.
 * One row = one appointment. A patient with several visits shares one PatientID.
 *
 * Patient documents: files are stored in Google Drive (one sub-folder per PatientID) and each
 * upload is logged as a row, with a link, in the "Documents" sheet. Set DOCS_FOLDER_ID below to a
 * Drive folder shared only with clinic staff (they need Editor access to upload).
 *
 * Sign-in: people sign in with a username and password that a full-access user (admin) creates in
 * the Users tab. No Google accounts are needed. Roles: "admin" = everything, including deleting
 * patients and managing users; "staff" = add and edit patients and manage all documents, but cannot
 * delete patient records or manage users; "viewer" = can only view the patient list. Only an admin
 * can create users or change roles.
 * Deploy as: Execute as "Me", Who has access "Anyone". Do NOT share this spreadsheet or the Drive
 * folders with staff: the app reads and writes them for everyone, so the logins below are the only way in.
 * First-time setup: set SETUP_CODE (in the Logins section below), redeploy, open the app and create the
 * first admin, then set SETUP_CODE back to ''.
 */
const SHEET_NAME = 'Registry';
const HEADERS = ['PatientID', 'ApptID', 'Name', 'IDNumber', 'DOB', 'Sex', 'Phone',
  'ReferralSource', 'ApptDate', 'ApptStatus', 'Triage', 'Doctor', 'DiagCategory',
  'Diagnosis', 'TCA', 'Notes', 'UpdatedAt', 'UpdatedBy', 'IDType', 'VisitType', 'AutoFrom'];
const DATE_FIELDS = ['DOB', 'ApptDate', 'TCA'];
const IX = {};
HEADERS.forEach(function (h, i) { IX[h] = i; });
const TRIAGE = ['Non Urgent', 'Semi Urgent', 'Urgent'];
const CATEGORIES = ['Benign', 'Cancer', 'Morbid Obesity', 'Other'];
const STATUSES = ['Scheduled', 'Attended', 'Did not attend', 'Cancelled', 'Rescheduled'];
const MAX_LEN = 1000;

function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('HPP Upper GI | Clinic Patient Registry')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function getSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(SHEET_NAME);
  if (!sh) sh = ss.insertSheet(SHEET_NAME);
  if (sh.getLastRow() === 0) {
    sh.getRange(1, 1, 1, HEADERS.length).setValues([HEADERS])
      .setFontWeight('bold').setBackground('#0f172a').setFontColor('#ffffff');
    sh.setFrozenRows(1);
    // Plain text so Sheets never converts IDs or ISO dates.
    sh.getRange(2, 1, sh.getMaxRows() - 1, HEADERS.length).setNumberFormat('@');
  }
  // Upgrade older sheets: add any new header columns at the end.
  const head = sh.getRange(1, 1, 1, HEADERS.length).getValues()[0];
  if (head.join('|') !== HEADERS.join('|')) {
    sh.getRange(1, 1, 1, HEADERS.length).setValues([HEADERS])
      .setFontWeight('bold').setBackground('#0f172a').setFontColor('#ffffff');
    sh.getRange(2, HEADERS.length - 1, sh.getMaxRows() - 1, 2).setNumberFormat('@');
  }
  return sh;
}

function cell_(v, field) {
  if (v instanceof Date) {
    const fmt = DATE_FIELDS.indexOf(field) >= 0 ? 'yyyy-MM-dd' : 'yyyy-MM-dd HH:mm';
    return Utilities.formatDate(v, Session.getScriptTimeZone(), fmt);
  }
  return v === null || v === undefined ? '' : String(v);
}

function readRows_(sh) {
  const last = sh.getLastRow();
  return last > 1 ? sh.getRange(2, 1, last - 1, HEADERS.length).getValues() : [];
}

/** Returns every record as an object. */
function readRecords_() {
  return readRows_(getSheet_()).map(function (r) {
    const o = {};
    HEADERS.forEach(function (h, i) { o[h] = cell_(r[i], h); });
    return o;
  });
}

/** Admins and staff get every column; viewers get only the list columns. */
function getRecords(token) {
  useToken_(token);
  const u = requireAny_();
  const all = readRecords_();
  if (u.role !== 'viewer') return all;
  return all.map(function (r) {
    const o = {};
    VIEW_FIELDS.forEach(function (f) { o[f] = r[f]; });
    return o;
  });
}

function sanitize_(rec) {
  const c = {};
  HEADERS.forEach(function (h) {
    c[h] = String(rec[h] === undefined || rec[h] === null ? '' : rec[h]).trim().slice(0, MAX_LEN);
  });
  if (!c.Name) throw new Error('Name is required.');
  DATE_FIELDS.forEach(function (f) {
    if (c[f] && !/^\d{4}-\d{2}-\d{2}$/.test(c[f])) throw new Error(f + ' must be a valid date.');
  });
  if (c.PatientID && !/^P\d+$/.test(c.PatientID)) throw new Error('Invalid PatientID.');
  if (c.ApptID && !/^A\d+$/.test(c.ApptID)) throw new Error('Invalid ApptID.');
  if (c.IDType !== 'Passport') c.IDType = 'MRN';
  if (c.VisitType !== 'New case' && c.VisitType !== 'Follow up') c.VisitType = '';
  if (c.IDType === 'Passport') {
    c.IDNumber = c.IDNumber.toUpperCase().replace(/\s+/g, '');
    if (!/^[A-Z0-9]{5,20}$/.test(c.IDNumber)) throw new Error('Passport number must be 5 to 20 letters or digits.');
    if (!c.DOB) throw new Error('Date of birth is required for passport records.');
  }
  if (TRIAGE.indexOf(c.Triage) < 0) c.Triage = '';
  if (STATUSES.indexOf(c.ApptStatus) < 0) c.ApptStatus = 'Scheduled';
  if (c.DiagCategory && CATEGORIES.indexOf(c.DiagCategory) < 0) c.DiagCategory = 'Other';
  return c;
}

function normId_(v) { return String(v || '').toUpperCase().replace(/[\s-]/g, ''); }

function normName_(v) { return String(v || '').toUpperCase().replace(/\s+/g, ' ').trim(); }

/** A different patient with the same ID/passport number, or the same name and date of birth. */
function findDuplicatePatient_(c, data) {
  const key = normId_(c.IDNumber), nm = normName_(c.Name);
  for (let i = 0; i < data.length; i++) {
    const r = data[i];
    if (String(r[IX.PatientID]) === c.PatientID) continue;
    const sameId = key && normId_(r[IX.IDNumber]) === key;
    const sameNameDob = c.DOB && nm && normName_(r[IX.Name]) === nm && cell_(r[IX.DOB], 'DOB') === c.DOB;
    if (sameId || sameNameDob) {
      const who = String(r[IX.Name]);
      const msg = sameId
        ? 'A patient with this ' + (c.IDType === 'Passport' ? 'passport number' : 'ID number') + ' is already registered (' + who + ').'
        : who + ' with the same date of birth is already registered.';
      return { apptId: String(r[IX.ApptID]), msg: msg };
    }
  }
  return null;
}

function isInactive_(status) { return status === 'Cancelled' || status === 'Rescheduled'; }

function nextId_(prefix, col, rows) {
  let max = 0;
  rows.forEach(function (r) {
    const n = parseInt(String(r[col]).replace(/\D/g, ''), 10);
    if (n > max) max = n;
  });
  return prefix + ('0000' + (max + 1)).slice(-Math.max(4, String(max + 1).length));
}

/** Creates a record, or updates it when ApptID is set. Returns the saved record. */
function saveRecord(token, rec) {
  useToken_(token);
  requireStaff_();
  const clean = sanitize_(rec);
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sh = getSheet_();
    const data = readRows_(sh);
    let idx = -1;
    if (clean.ApptID) {
      idx = data.findIndex(function (r) { return String(r[IX.ApptID]) === clean.ApptID; });
      if (idx < 0) throw new Error(clean.ApptID + ' was not found. It may have been deleted.');
      clean.PatientID = String(data[idx][IX.PatientID]);   // the stored link always wins
    }
    clean.AutoFrom = idx >= 0 ? String(data[idx][IX.AutoFrom]) : '';   // never set from the page
    const dupe = findDuplicatePatient_(clean, data);
    if (dupe) throw new Error('DUPLICATE|' + dupe.apptId + '|' + dupe.msg);
    if (idx < 0) {
      if (!clean.PatientID) {
        clean.PatientID = nextId_('P', IX.PatientID, data);
        clean.VisitType = clean.VisitType || 'New case';
      } else {
        clean.VisitType = clean.VisitType || 'Follow up';
      }
      clean.ApptID = nextId_('A', IX.ApptID, data);
    }
    if (clean.ApptDate && !isInactive_(clean.ApptStatus)) {
      const clash = data.some(function (r, i) {
        return i !== idx && String(r[IX.PatientID]) === clean.PatientID &&
          cell_(r[IX.ApptDate], 'ApptDate') === clean.ApptDate && !isInactive_(String(r[IX.ApptStatus]));
      });
      if (clash) throw new Error('This patient already has a visit on ' + clean.ApptDate + '. Open that visit to change it, or pick another date.');
    }
    clean.UpdatedAt = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm');
    clean.UpdatedBy = actor_();
    const target = idx >= 0 ? idx + 2 : sh.getLastRow() + 1;
    const range = sh.getRange(target, 1, 1, HEADERS.length);
    range.setNumberFormat('@');
    range.setValues([HEADERS.map(function (h) { return clean[h]; })]);
    return { record: clean, auto: syncAutoFollowUp_(sh, clean) };
  } finally {
    lock.releaseLock();
  }
}

function deleteRecord(token, apptId) {
  useToken_(token);
  requireAdmin_();
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sh = getSheet_();
    const data = readRows_(sh);
    const idx = data.findIndex(function (r) { return String(r[IX.ApptID]) === String(apptId); });
    if (idx < 0) throw new Error('Record not found.');
    // Also remove a follow-up that was auto-booked from this visit and has not happened yet.
    const rows = [idx];
    data.forEach(function (r, i) {
      if (String(r[IX.AutoFrom]) === String(apptId) && String(r[IX.ApptStatus]) === 'Scheduled') rows.push(i);
    });
    const removed = rows.map(function (i) { return String(data[i][IX.ApptID]); });
    rows.sort(function (x, y) { return y - x; }).forEach(function (i) { sh.deleteRow(i + 2); });
    return removed;
  } finally {
    lock.releaseLock();
  }
}


/* ------------------------- Auto-booking from the next follow-up (TCA) ------------------------- */
function todayStr_() { return Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd'); }

function rowObj_(r) {
  const o = {};
  HEADERS.forEach(function (h, i) { o[h] = cell_(r[i], h); });
  return o;
}

/** A Scheduled follow-up visit for the same patient, linked to the visit that set the TCA. */
function newAutoRow_(src, date, apptId) {
  const o = {};
  HEADERS.forEach(function (h) { o[h] = ''; });
  ['PatientID', 'Name', 'IDNumber', 'IDType', 'DOB', 'Sex', 'Phone', 'ReferralSource', 'Doctor', 'DiagCategory', 'Diagnosis']
    .forEach(function (h) { o[h] = String(src[h] || ''); });
  o.ApptID = apptId;
  o.ApptDate = date;
  o.ApptStatus = 'Scheduled';
  o.VisitType = 'Follow up';
  o.AutoFrom = src.ApptID;
  o.UpdatedAt = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm');
  o.UpdatedBy = actor_();
  return o;
}

/**
 * Keeps the follow-up visit in step with the TCA date on `src` (a saved visit):
 * sets a TCA -> books a Scheduled follow-up that day; changes it -> moves the booking;
 * clears it (or cancels the visit) -> removes the booking if it has not happened yet.
 * Returns { action: 'created' | 'moved' | 'removed', row | apptId } or null.
 */
function syncAutoFollowUp_(sh, src) {
  const data = readRows_(sh);
  const val = function (r, h) { return cell_(r[IX[h]], h); };
  let pending = -1;
  data.forEach(function (r, i) {
    if (pending < 0 && val(r, 'AutoFrom') === src.ApptID && val(r, 'ApptStatus') === 'Scheduled') pending = i;
  });
  const removePending = function () {
    const id = val(data[pending], 'ApptID');
    sh.deleteRow(pending + 2);
    return { action: 'removed', apptId: id };
  };
  const want = !!src.TCA && src.TCA > src.ApptDate && src.TCA >= todayStr_() && !isInactive_(src.ApptStatus);
  if (!want) return pending >= 0 ? removePending() : null;

  // The patient already has an active visit that day: nothing to add.
  const booked = data.some(function (r, i) {
    return i !== pending && val(r, 'PatientID') === src.PatientID && val(r, 'ApptDate') === src.TCA &&
      !isInactive_(val(r, 'ApptStatus')) && val(r, 'ApptID') !== src.ApptID;
  });
  if (booked) return pending >= 0 ? removePending() : null;

  if (pending >= 0) {
    if (val(data[pending], 'ApptDate') === src.TCA) return null;
    const range = sh.getRange(pending + 2, IX.ApptDate + 1, 1, 1);
    range.setNumberFormat('@');
    range.setValues([[src.TCA]]);
    const moved = rowObj_(data[pending]);
    moved.ApptDate = src.TCA;
    return { action: 'moved', row: moved };
  }
  // A follow-up for this date was booked before and has since been cancelled or completed: do not book it again.
  if (data.some(function (r) { return val(r, 'AutoFrom') === src.ApptID && val(r, 'ApptDate') === src.TCA; })) return null;

  const row = newAutoRow_(src, src.TCA, nextId_('A', IX.ApptID, data));
  const range = sh.getRange(sh.getLastRow() + 1, 1, 1, HEADERS.length);
  range.setNumberFormat('@');
  range.setValues([HEADERS.map(function (h) { return row[h]; })]);
  return { action: 'created', row: row };
}

/** One-off for existing data: books a follow-up for every future TCA date that has no visit yet. */
function bookFollowUps(token) {
  useToken_(token);
  requireAdmin_();
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sh = getSheet_();
    const data = readRows_(sh);
    const today = todayStr_();
    const val = function (r, h) { return cell_(r[IX[h]], h); };
    const booked = {}, hasAuto = {};
    data.forEach(function (r) {
      if (!isInactive_(val(r, 'ApptStatus'))) booked[val(r, 'PatientID') + '|' + val(r, 'ApptDate')] = 1;
      if (val(r, 'AutoFrom')) hasAuto[val(r, 'AutoFrom') + '|' + val(r, 'ApptDate')] = 1;
    });
    let n = 0;
    data.forEach(function (r) { n = Math.max(n, parseInt(String(val(r, 'ApptID')).replace(/\D/g, ''), 10) || 0); });
    const add = [];
    data.forEach(function (r) {
      const tca = val(r, 'TCA'), src = rowObj_(r);
      if (!tca || tca < today || tca <= src.ApptDate || isInactive_(src.ApptStatus)) return;
      const key = src.PatientID + '|' + tca;
      if (booked[key] || hasAuto[src.ApptID + '|' + tca]) return;
      booked[key] = 1;
      n++;
      const o = newAutoRow_(src, tca, 'A' + ('0000' + n).slice(-Math.max(4, String(n).length)));
      add.push(HEADERS.map(function (h) { return o[h]; }));
    });
    if (add.length) {
      const range = sh.getRange(sh.getLastRow() + 1, 1, add.length, HEADERS.length);
      range.setNumberFormat('@');
      range.setValues(add);
    }
    return add.length;
  } finally {
    lock.releaseLock();
  }
}

/* ------------------------- Logins and roles ------------------------- */
const SETUP_CODE = '';          // set a long random code ONCE to create the first admin, then set it back to ''
const LOGIN_SHEET = 'Logins';   // usernames and password hashes. Keep this spreadsheet private.
const LOGIN_HEADERS = ['Username', 'Name', 'Role', 'Active', 'Salt', 'Hash', 'MustChange', 'Ver', 'AddedBy', 'AddedAt'];
const ROLES = ['admin', 'staff', 'viewer'];
// Viewers only receive these columns (no phone, notes, referral or audit fields).
const VIEW_FIELDS = ['PatientID', 'ApptID', 'Name', 'IDType', 'IDNumber', 'DOB', 'Sex', 'ApptDate',
  'ApptStatus', 'VisitType', 'DiagCategory', 'Diagnosis'];
const PW_ITER = 1000;
const MIN_PW = 8;
const MAX_FAILS = 5;
const LOCK_SECONDS = 900;
const SESSION_SECONDS = 21600;                 // idle timeout (6 hours is the most CacheService allows)
const SESSION_MAX_MS = 12 * 3600 * 1000;       // absolute limit
let CTX_ = { user: null };                     // the signed-in user for the current call

function getLoginSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(LOGIN_SHEET);
  if (!sh) sh = ss.insertSheet(LOGIN_SHEET);
  if (sh.getLastRow() === 0) {
    sh.getRange(1, 1, 1, LOGIN_HEADERS.length).setValues([LOGIN_HEADERS])
      .setFontWeight('bold').setBackground('#0f172a').setFontColor('#ffffff');
    sh.setFrozenRows(1);
    sh.getRange(2, 1, sh.getMaxRows() - 1, LOGIN_HEADERS.length).setNumberFormat('@');
  }
  return sh;
}

function readLogins_() {
  const sh = getLoginSheet_();
  const last = sh.getLastRow();
  const rows = last > 1 ? sh.getRange(2, 1, last - 1, LOGIN_HEADERS.length).getValues() : [];
  return rows.map(function (r, i) {
    return {
      row: i + 2,
      username: String(r[0]).trim().toLowerCase(),
      name: String(r[1] || ''),
      role: String(r[2]).trim().toLowerCase(),
      active: String(r[3]).trim().toUpperCase() !== 'FALSE',
      salt: String(r[4]),
      hash: String(r[5]),
      mustChange: String(r[6]).trim().toUpperCase() === 'TRUE',
      ver: String(r[7] || '1')
    };
  }).filter(function (u) { return u.username; });
}

function pubUser_(u) { return { username: u.username, name: u.name, role: u.role, active: u.active, mustChange: u.mustChange }; }
function publicUsers_() { return readLogins_().map(pubUser_); }
function activeAdmins_(users) { return users.filter(function (u) { return u.active && u.role === 'admin'; }); }
function normUser_(v) { return String(v || '').trim().toLowerCase(); }
function actor_() { return CTX_.user ? CTX_.user.username : 'auto'; }

function checkUsername_(u) {
  if (!/^[a-z0-9._-]{3,30}$/.test(u)) throw new Error('Username must be 3 to 30 characters: letters, digits, dot, dash or underscore.');
}
function checkPassword_(pw, username) {
  if (String(pw || '').length < MIN_PW) throw new Error('The password must be at least ' + MIN_PW + ' characters.');
  if (String(pw).toLowerCase() === String(username || '').toLowerCase()) throw new Error('The password cannot be the same as the username.');
}

function secret_() {
  const props = PropertiesService.getScriptProperties();
  let s = props.getProperty('SECRET');
  if (!s) { s = Utilities.getUuid() + Utilities.getUuid(); props.setProperty('SECRET', s); }
  return s;
}
function newSalt_() { return Utilities.getUuid().replace(/-/g, ''); }

/** Salted, iterated HMAC-SHA256. */
function hashPw_(pw, salt) {
  const saltBytes = Utilities.newBlob(String(salt)).getBytes();
  let h = Utilities.computeHmacSha256Signature(
    Utilities.newBlob(String(pw)).getBytes(),
    saltBytes
  );
  for (let i = 1; i < PW_ITER; i++) {
    h = Utilities.computeHmacSha256Signature(h, saltBytes);
  }
  return Utilities.base64Encode(h);
}
function sameStr_(a, b) {
  a = String(a); b = String(b);
  let d = a.length ^ b.length;
  for (let i = 0; i < Math.max(a.length, b.length); i++) d |= (a.charCodeAt(i) || 0) ^ (b.charCodeAt(i) || 0);
  return d === 0;
}
function cacheKey_(prefix, v) {
  return prefix + ':' + Utilities.base64EncodeWebSafe(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, String(v)));
}

/* Failed-attempt limiter: 5 wrong tries lock that username for 15 minutes. */
function checkLock_(id) {
  if (CacheService.getScriptCache().get(cacheKey_('lock', id))) throw new Error('Too many wrong attempts. Try again in 15 minutes.');
}
function noteFail_(id) {
  const c = CacheService.getScriptCache(), k = cacheKey_('fail', id);
  const n = (parseInt(c.get(k) || '0', 10) || 0) + 1;
  if (n >= MAX_FAILS) { c.put(cacheKey_('lock', id), '1', LOCK_SECONDS); c.remove(k); } else { c.put(k, String(n), LOCK_SECONDS); }
  Utilities.sleep(400);
}
function clearFails_(id) { CacheService.getScriptCache().remove(cacheKey_('fail', id)); }

function startSession_(username, ver) {
  const token = Utilities.base64EncodeWebSafe(
    Utilities.computeHmacSha256Signature(Utilities.getUuid() + Utilities.getUuid() + Date.now(), secret_()));
  CacheService.getScriptCache().put(cacheKey_('sess', token), JSON.stringify({ u: username, v: ver, t: Date.now() }), SESSION_SECONDS);
  return token;
}

/** The user a session token belongs to, or null. The role is always read fresh from the Logins sheet. */
function userFromToken_(token) {
  token = String(token || '');
  if (!token) return null;
  const cache = CacheService.getScriptCache(), key = cacheKey_('sess', token);
  const raw = cache.get(key);
  if (!raw) return null;
  let s;
  try { s = JSON.parse(raw); } catch (e) { return null; }
  if (Date.now() - s.t > SESSION_MAX_MS) { cache.remove(key); return null; }
  const u = readLogins_().filter(function (x) { return x.username === s.u; })[0];
  if (!u || !u.active || ROLES.indexOf(u.role) < 0 || u.ver !== String(s.v)) { cache.remove(key); return null; }
  cache.put(key, raw, SESSION_SECONDS);   // idle timeout slides forward
  return u;
}

/** First line of every public function. Sets who is calling. */
function useToken_(token, allowMustChange) {
  const u = userFromToken_(token);
  if (!u) throw new Error('SESSION_EXPIRED');
  if (u.mustChange && !allowMustChange) throw new Error('PASSWORD_CHANGE_REQUIRED');
  CTX_.user = u;
  return u;
}
function requireAny_() {
  if (!CTX_.user) throw new Error('SESSION_EXPIRED');
  return CTX_.user;
}
/** Admins and staff: may add and edit patients and manage documents. */
function requireStaff_() {
  const u = requireAny_();
  if (u.role === 'viewer') throw new Error('Your account is view-only.');
  return u;
}
function requireAdmin_() {
  const u = requireAny_();
  if (u.role !== 'admin') throw new Error('Only a full-access user can do that.');
  return u;
}

function appendLogin_(username, name, role, password, mustChange, by) {
  const sh = getLoginSheet_();
  const salt = newSalt_();
  const range = sh.getRange(sh.getLastRow() + 1, 1, 1, LOGIN_HEADERS.length);
  range.setNumberFormat('@');
  range.setValues([[username, name, role, 'TRUE', salt, hashPw_(password, salt), mustChange ? 'TRUE' : 'FALSE', '1', by,
    Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm')]]);
}

/** Called when the page opens. Never throws. */
function getSession(token) {
  const u = userFromToken_(token);
  if (u) return { state: 'ok', user: pubUser_(u) };
  if (readLogins_().length) return { state: 'login' };
  return { state: SETUP_CODE ? 'setup' : 'unconfigured' };
}

function login(username, password) {
  const uname = normUser_(username), pw = String(password || '');
  const id = uname || '?';
  checkLock_(id);
  const u = readLogins_().filter(function (x) { return x.username === uname; })[0];
  const ok = u ? sameStr_(hashPw_(pw, u.salt), u.hash) : (hashPw_(pw, 'no-such-user'), false);
  if (!u || !ok || !u.active || ROLES.indexOf(u.role) < 0) {
    noteFail_(id);
    throw new Error('Wrong username or password.');
  }
  clearFails_(id);
  return { token: startSession_(u.username, u.ver), user: pubUser_(u) };
}

function logout(token) {
  CacheService.getScriptCache().remove(cacheKey_('sess', String(token || '')));
  return true;
}

/** Creates the very first admin. Only works while there are no logins and SETUP_CODE is set. */
function setupAdmin(setupCode, username, name, password) {
  if (!SETUP_CODE) throw new Error('Setup is switched off.');
  checkLock_('setup');
  if (!sameStr_(String(setupCode || ''), SETUP_CODE)) { noteFail_('setup'); throw new Error('Wrong setup code.'); }
  const uname = normUser_(username);
  checkUsername_(uname);
  checkPassword_(password, uname);
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    if (readLogins_().length) throw new Error('Setup has already been done.');
    appendLogin_(uname, String(name || '').trim().slice(0, 80), 'admin', password, false, 'setup');
  } finally { lock.releaseLock(); }
  const u = readLogins_().filter(function (x) { return x.username === uname; })[0];
  return { token: startSession_(u.username, u.ver), user: pubUser_(u) };
}

/** Changes your own password. Signs out other sessions and returns a fresh one. */
function changePassword(token, oldPassword, newPassword) {
  const u0 = useToken_(token, true);
  const id = u0.username;
  checkLock_(id);
  if (!sameStr_(hashPw_(String(oldPassword || ''), u0.salt), u0.hash)) { noteFail_(id); throw new Error('The current password is wrong.'); }
  checkPassword_(newPassword, u0.username);
  if (String(newPassword) === String(oldPassword)) throw new Error('Choose a password different from the current one.');
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const u = readLogins_().filter(function (x) { return x.username === u0.username; })[0];
    const salt = newSalt_(), ver = String((parseInt(u.ver, 10) || 1) + 1);
    const range = getLoginSheet_().getRange(u.row, 5, 1, 4);
    range.setNumberFormat('@');
    range.setValues([[salt, hashPw_(newPassword, salt), 'FALSE', ver]]);
    logout(token);
    return { token: startSession_(u.username, ver), user: pubUser_({ username: u.username, name: u.name, role: u.role, active: true, mustChange: false }) };
  } finally { lock.releaseLock(); }
}

function listUsers(token) {
  useToken_(token);
  requireAdmin_();
  return publicUsers_();
}

/** Creates a user, or updates name, role, active status or password. Admin only. */
function saveUser(token, username, name, role, active, password) {
  useToken_(token);
  const me = requireAdmin_();
  const uname = normUser_(username);
  role = String(role || '').trim().toLowerCase();
  checkUsername_(uname);
  if (ROLES.indexOf(role) < 0) throw new Error('Choose a role.');
  name = String(name || '').trim().slice(0, 80);
  active = active !== false;
  password = String(password || '');
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const users = readLogins_();
    const ex = users.filter(function (u) { return u.username === uname; })[0];
    if (!ex && !password) throw new Error('Enter a password for the new user.');
    if (password) checkPassword_(password, uname);
    const wasAdmin = ex && ex.active && ex.role === 'admin';
    if (wasAdmin && !(active && role === 'admin') && activeAdmins_(users).length <= 1) {
      throw new Error('At least one full-access user must remain.');
    }
    if (ex) {
      const sh = getLoginSheet_();
      const r1 = sh.getRange(ex.row, 2, 1, 3);
      r1.setNumberFormat('@');
      r1.setValues([[name, role, active ? 'TRUE' : 'FALSE']]);
      if (password) {
        const salt = newSalt_();
        const r2 = sh.getRange(ex.row, 5, 1, 4);
        r2.setNumberFormat('@');
        r2.setValues([[salt, hashPw_(password, salt), 'TRUE', String((parseInt(ex.ver, 10) || 1) + 1)]]);   // new password must be changed at next sign-in
      }
    } else {
      appendLogin_(uname, name, role, password, true, me.username);
      if (!active) {
        const added = readLogins_().filter(function (u) { return u.username === uname; })[0];
        getLoginSheet_().getRange(added.row, 4, 1, 1).setValues([['FALSE']]);
      }
    }
    return publicUsers_();
  } finally { lock.releaseLock(); }
}

function removeUser(token, username) {
  useToken_(token);
  const me = requireAdmin_();
  const uname = normUser_(username);
  if (uname === me.username) throw new Error('You cannot remove your own account.');
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const users = readLogins_();
    const u = users.filter(function (x) { return x.username === uname; })[0];
    if (!u) throw new Error('User not found.');
    if (u.active && u.role === 'admin' && activeAdmins_(users).length <= 1) throw new Error('At least one full-access user must remain.');
    getLoginSheet_().deleteRow(u.row);
    return publicUsers_();
  } finally { lock.releaseLock(); }
}

/* ------------------------- Patient documents ------------------------- */
const DOCS_FOLDER_ID = '';   // paste the ID of a Drive folder shared with staff (recommended)
const DOCS_FOLDER_NAME = 'Upper GI Registry Documents';   // used only if DOCS_FOLDER_ID is empty
// Scanner inbox: a Drive folder (shared with staff as Editor) that your scanner saves into.
const SCAN_INBOX_FOLDER_ID = '';
const MAX_SCAN_BYTES = 25 * 1024 * 1024;
const DOC_SHEET = 'Documents';
const DOC_HEADERS = ['DocID', 'PatientID', 'FileName', 'FileId', 'Url', 'MimeType', 'SizeKB', 'Note', 'UploadedAt', 'UploadedBy'];
const MAX_UPLOAD_BYTES = 10 * 1024 * 1024;
const MIME_BY_EXT = {
  pdf: 'application/pdf', jpg: 'image/jpeg', jpeg: 'image/jpeg', png: 'image/png', gif: 'image/gif',
  webp: 'image/webp', heic: 'image/heic', txt: 'text/plain', csv: 'text/csv',
  doc: 'application/msword',
  docx: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
  xls: 'application/vnd.ms-excel',
  xlsx: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
};

function getDocSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(DOC_SHEET);
  if (!sh) sh = ss.insertSheet(DOC_SHEET);
  if (sh.getLastRow() === 0) {
    sh.getRange(1, 1, 1, DOC_HEADERS.length).setValues([DOC_HEADERS])
      .setFontWeight('bold').setBackground('#0f172a').setFontColor('#ffffff');
    sh.setFrozenRows(1);
  }
  return sh;
}

function docRows_(sh) {
  const last = sh.getLastRow();
  return last > 1 ? sh.getRange(2, 1, last - 1, DOC_HEADERS.length).getValues() : [];
}

function docObj_(row) {
  const o = {};
  DOC_HEADERS.forEach(function (h, i) { o[h] = cell_(row[i], h); });
  return o;
}

function docsRoot_() {
  if (DOCS_FOLDER_ID) return DriveApp.getFolderById(DOCS_FOLDER_ID);
  const it = DriveApp.getFoldersByName(DOCS_FOLDER_NAME);
  return it.hasNext() ? it.next() : DriveApp.createFolder(DOCS_FOLDER_NAME);
}

function patientFolder_(patientId) {
  const root = docsRoot_();
  const it = root.getFoldersByName(patientId);
  return it.hasNext() ? it.next() : root.createFolder(patientId);
}

/** Lists the documents attached to one patient, newest first. */
function listDocuments(token, patientId) {
  useToken_(token);
  requireStaff_();
  if (!/^P\d+$/.test(String(patientId))) throw new Error('Invalid patient.');
  return docRows_(getDocSheet_())
    .filter(function (r) { return String(r[1]) === String(patientId); })
    .map(docObj_)
    .sort(function (a, b) { return b.UploadedAt.localeCompare(a.UploadedAt); });
}

/** Sub-folder for documents that are not linked to a patient. */
function generalFolder_() {
  const root = docsRoot_();
  const it = root.getFoldersByName('General');
  return it.hasNext() ? it.next() : root.createFolder('General');
}

function extOf_(fileName) {
  const n = String(fileName || '');
  const i = n.lastIndexOf('.');
  return i >= 0 ? n.slice(i + 1).toLowerCase() : '';
}

/** Builds the saved file name from the name the user typed plus the original file's extension. */
function finalName_(docName, fileName) {
  const base = String(docName || '').replace(/[\\/:*?"<>|\r\n]+/g, '_').trim().slice(0, 100);
  if (!base) throw new Error('Enter a name for the document.');
  const ext = extOf_(fileName);
  if (!MIME_BY_EXT[ext]) throw new Error('This file type is not allowed. Use PDF, image, Word, Excel, TXT or CSV.');
  return { name: base.toLowerCase().slice(-(ext.length + 1)) === '.' + ext ? base : base + '.' + ext, ext: ext };
}

/** Appends one row to the Documents sheet. Call while holding the script lock. */
function logDoc_(patientId, file, name, ext, byteLength, note) {
  const sh = getDocSheet_();
  const doc = {
    DocID: nextId_('D', 0, docRows_(sh)),
    PatientID: patientId,
    FileName: name,
    FileId: file.getId(),
    Url: file.getUrl(),
    MimeType: MIME_BY_EXT[ext],
    SizeKB: String(Math.max(1, Math.round(byteLength / 1024))),
    Note: String(note || '').trim().slice(0, 200),
    UploadedAt: Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm'),
    UploadedBy: actor_()
  };
  const range = sh.getRange(sh.getLastRow() + 1, 1, 1, DOC_HEADERS.length);
  range.setNumberFormat('@');
  range.setValues([DOC_HEADERS.map(function (h) { return doc[h]; })]);
  return doc;
}

/** Validates an uploaded file, saves it with getFolder(), and logs it. */
function addDoc_(patientId, getFolder, docName, fileName, base64, note) {
  const fn = finalName_(docName, fileName);
  if (!base64) throw new Error('The file is empty.');
  const bytes = Utilities.base64Decode(base64);
  if (!bytes.length) throw new Error('The file is empty.');
  if (bytes.length > MAX_UPLOAD_BYTES) throw new Error('The file is larger than 10 MB.');
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const file = getFolder().createFile(Utilities.newBlob(bytes, MIME_BY_EXT[fn.ext], fn.name));
    return logDoc_(patientId, file, fn.name, fn.ext, bytes.length, note);
  } finally {
    lock.releaseLock();
  }
}

function assertPatient_(patientId) {
  if (!/^P\d+$/.test(patientId)) throw new Error('Invalid patient.');
  if (!readRecords_().some(function (r) { return r.PatientID === patientId; })) {
    throw new Error('Patient not found. Save the patient first.');
  }
}

/** Saves a document for one patient. docName is required; base64 is the file content. */
function uploadDocument(token, patientId, docName, fileName, base64, note) {
  useToken_(token);
  requireStaff_();
  patientId = String(patientId || '');
  assertPatient_(patientId);
  return addDoc_(patientId, function () { return patientFolder_(patientId); }, docName, fileName, base64, note);
}

/** General documents (forms, templates, information sheets) are logged with PatientID "GENERAL". */
function uploadGeneralDocument(token, docName, fileName, base64, note) {
  useToken_(token);
  requireStaff_();
  return addDoc_('GENERAL', generalFolder_, docName, fileName, base64, note);
}

/* ------------------------- Scanner inbox ------------------------- */
function inboxFolder_() {
  if (!SCAN_INBOX_FOLDER_ID) throw new Error('The scanner inbox is not set up yet. Set SCAN_INBOX_FOLDER_ID in Code.gs.');
  return DriveApp.getFolderById(SCAN_INBOX_FOLDER_ID);
}

/** Lists scans waiting in the inbox folder, newest first. */
function listScanInbox(token) {
  useToken_(token);
  requireStaff_();
  const it = inboxFolder_().getFiles();
  const out = [];
  while (it.hasNext() && out.length < 200) {
    const f = it.next();
    if (!MIME_BY_EXT[extOf_(f.getName())]) continue;
    out.push({
      id: f.getId(),
      name: f.getName(),
      sizeKB: Math.max(1, Math.round(f.getSize() / 1024)),
      at: Utilities.formatDate(f.getDateCreated(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm')
    });
  }
  return out.sort(function (a, b) { return b.at.localeCompare(a.at); }).slice(0, 30);
}

/** Moves a scan from the inbox into a patient's folder (or General), renames it, and logs it. */
function attachScan(token, fileId, scope, docName, note) {
  useToken_(token);
  requireStaff_();
  scope = String(scope || '');
  if (scope !== 'GENERAL') assertPatient_(scope);
  const inbox = inboxFolder_();
  const file = DriveApp.getFileById(String(fileId));
  let inInbox = false;
  const parents = file.getParents();
  while (parents.hasNext()) { if (parents.next().getId() === inbox.getId()) inInbox = true; }
  if (!inInbox) throw new Error('That file is not in the scanner inbox.');
  const fn = finalName_(docName, file.getName());
  const size = file.getSize();
  if (size > MAX_SCAN_BYTES) throw new Error('That scan is larger than 25 MB.');
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    file.setName(fn.name);
    file.moveTo(scope === 'GENERAL' ? generalFolder_() : patientFolder_(scope));
    return logDoc_(scope, file, fn.name, fn.ext, size, note);
  } finally {
    lock.releaseLock();
  }
}

function listGeneralDocuments(token) {
  useToken_(token);
  requireStaff_();
  return docRows_(getDocSheet_())
    .filter(function (r) { return String(r[1]) === 'GENERAL'; })
    .map(docObj_)
    .sort(function (a, b) { return b.UploadedAt.localeCompare(a.UploadedAt); });
}

/** Returns a stored document's content so the page can open or download it without a Google account. */
function fetchDocument(token, docId) {
  useToken_(token);
  requireStaff_();
  const row = docRows_(getDocSheet_()).filter(function (r) { return String(r[0]) === String(docId); })[0];
  if (!row) throw new Error('Document not found.');
  const bytes = DriveApp.getFileById(String(row[3])).getBlob().getBytes();
  if (bytes.length > 20 * 1024 * 1024) throw new Error('This file is too large to open here (over 20 MB).');
  return { name: String(row[2]), mime: String(row[5]), base64: Utilities.base64Encode(bytes) };
}

/** Removes the log row and moves the Drive file to the bin. */
function deleteDocument(token, docId) {
  useToken_(token);
  requireStaff_();
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sh = getDocSheet_();
    const rows = docRows_(sh);
    const idx = rows.findIndex(function (r) { return String(r[0]) === String(docId); });
    if (idx < 0) throw new Error('Document not found.');
    try { DriveApp.getFileById(String(rows[idx][3])).setTrashed(true); } catch (e) { /* already gone */ }
    sh.deleteRow(idx + 2);
    return true;
  } finally {
    lock.releaseLock();
  }
}
