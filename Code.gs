var VERSION = '1.0.0'; // Muster T-Card backend - bump on every change
/*
 * Muster T-Card backend (Google Apps Script, bound to the "EcoOils Muster T-Card" Google Sheet).
 * Sheets: Cards, Users (allowed sign-in emails), Sessions (30-day sign-ins).
 * Photos are saved as JPEG files in a Drive folder created by setup().
 * Sign-in: emailed 6-digit code -> 30-day session token. No passwords are stored anywhere.
 */
var SESSION_DAYS = 30;
var OTP_SECONDS = 600;
var MAX_PHOTO_CHARS = 600000;
var HEAD = {
  Cards: ['id', 'name', 'craft', 'contractor', 'idno', 'date', 'photoId', 'updatedBy', 'updatedAt'],
  Users: ['email', 'name'],
  Sessions: ['hash', 'email', 'expires']
};

/* ---------- one-time setup: run this once from the editor ---------- */
function setup() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var props = PropertiesService.getScriptProperties();
  props.setProperty('SHEET_ID', ss.getId());
  Object.keys(HEAD).forEach(function (n) {
    var sh = ss.getSheetByName(n) || ss.insertSheet(n);
    if (sh.getLastRow() === 0) { sh.appendRow(HEAD[n]); sh.setFrozenRows(1); }
    sh.getRange(1, 1, sh.getMaxRows(), HEAD[n].length).setNumberFormat('@'); // plain text: keeps ID numbers and dates as typed
  });
  var blank = ss.getSheetByName('Sheet1');
  if (blank && blank.getLastRow() === 0 && ss.getSheets().length > 1) ss.deleteSheet(blank);
  if (!props.getProperty('PHOTO_FOLDER')) {
    props.setProperty('PHOTO_FOLDER', DriveApp.createFolder('EcoOils Muster T-Card Photos').getId());
  }
  var users = ss.getSheetByName('Users');
  if (users.getLastRow() === 1) users.appendRow([Session.getEffectiveUser().getEmail().toLowerCase(), 'Admin']);
  Logger.log('Setup done. Add allowed emails in the Users sheet, then Deploy > New deployment > Web app (Execute as: Me, Access: Anyone).');
}

/* ---------- web app entry points ---------- */
function doGet() {
  return json_({ ok: true, app: 'Muster T-Card', version: VERSION });
}

function doPost(e) {
  var out;
  try {
    out = route_(JSON.parse(e.postData.contents));
  } catch (err) {
    out = { ok: false, error: String(err && err.message ? err.message : err) };
  }
  return json_(out);
}

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

function route_(r) {
  if (!r || typeof r.action !== 'string') throw new Error('Bad request');
  if (r.action === 'requestOtp') return requestOtp_(r.email);
  if (r.action === 'verifyOtp') return verifyOtp_(r.email, r.code);
  var user = auth_(r.token);
  switch (r.action) {
    case 'list': return { ok: true, version: VERSION, user: user, cards: listCards_() };
    case 'save': return save_(user.email, r.card || {});
    case 'remove': return remove_(r.id);
    case 'photos': return photos_(r.ids);
    case 'logout': return logout_(r.token);
  }
  throw new Error('Unknown action');
}

/* ---------- sheet helpers ---------- */
function sheet_(name) {
  var id = PropertiesService.getScriptProperties().getProperty('SHEET_ID');
  if (!id) throw new Error('Run setup() first');
  return SpreadsheetApp.openById(id).getSheetByName(name);
}

function rows_(name) {
  var v = sheet_(name).getDataRange().getValues(), h = v[0], out = [];
  for (var i = 1; i < v.length; i++) {
    var o = { _row: i + 1 };
    for (var j = 0; j < h.length; j++) o[h[j]] = v[i][j];
    out.push(o);
  }
  return out;
}

function str_(v) {
  if (v instanceof Date) return Utilities.formatDate(v, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  return v == null ? '' : String(v);
}

function clean_(s, max) {
  return String(s == null ? '' : s).replace(/[\u0000-\u001f]/g, ' ').trim().slice(0, max);
}

function hash_(s) {
  return Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, s));
}

function normEmail_(e) {
  return String(e == null ? '' : e).trim().toLowerCase();
}

/* ---------- sign-in: emailed code, then 30-day session ---------- */
function userFor_(email) {
  var u = rows_('Users');
  for (var i = 0; i < u.length; i++) {
    if (normEmail_(u[i].email) === email) return { email: email, name: str_(u[i].name) };
  }
  return null;
}

function requestOtp_(emailIn) {
  var email = normEmail_(emailIn), cache = CacheService.getScriptCache();
  if (!/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(email)) throw new Error('Enter a valid email address.');
  if (cache.get('rl:' + email)) throw new Error('Please wait a minute before asking for another code.');
  cache.put('rl:' + email, '1', 60);
  if (userFor_(email)) { // unknown emails get the same reply, so the user list cannot be probed
    var d = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, Utilities.getUuid() + Date.now());
    var n = (((d[0] & 255) << 16) | ((d[1] & 255) << 8) | (d[2] & 255)) % 1000000;
    var code = ('000000' + n).slice(-6);
    cache.put('otp:' + email, hash_(code + email), OTP_SECONDS);
    cache.put('att:' + email, '0', OTP_SECONDS);
    MailApp.sendEmail(email, 'Muster T-Card sign-in code',
      'Your Muster T-Card sign-in code is ' + code + '.\nIt is valid for ' + (OTP_SECONDS / 60) + ' minutes. If you did not ask for it, ignore this email.');
  }
  return { ok: true };
}

function verifyOtp_(emailIn, codeIn) {
  var email = normEmail_(emailIn), code = String(codeIn == null ? '' : codeIn).trim(), cache = CacheService.getScriptCache();
  var stored = cache.get('otp:' + email), att = Number(cache.get('att:' + email) || 0);
  if (!stored || att >= 5) throw new Error('Code expired. Ask for a new code.');
  if (!/^\d{6}$/.test(code) || hash_(code + email) !== stored) {
    cache.put('att:' + email, String(att + 1), OTP_SECONDS);
    throw new Error('Wrong code.');
  }
  var user = userFor_(email);
  if (!user) throw new Error('Not allowed.');
  cache.remove('otp:' + email); cache.remove('att:' + email);
  var token = Utilities.getUuid() + Utilities.getUuid();
  var expires = Date.now() + SESSION_DAYS * 86400000;
  purgeSessions_();
  sheet_('Sessions').appendRow([hash_(token), email, String(expires)]);
  return { ok: true, token: token, expires: expires, user: user };
}

function purgeSessions_() {
  var sh = sheet_('Sessions'), s = rows_('Sessions'), now = Date.now();
  for (var i = s.length - 1; i >= 0; i--) {
    if (Number(s[i].expires) < now) sh.deleteRow(s[i]._row);
  }
}

function auth_(token) {
  if (typeof token !== 'string' || token.length < 40) throw new Error('AUTH_REQUIRED');
  var h = hash_(token), cache = CacheService.getScriptCache(), email = cache.get('sess:' + h);
  if (!email) {
    var s = rows_('Sessions'), now = Date.now();
    for (var i = 0; i < s.length; i++) {
      if (s[i].hash === h && Number(s[i].expires) > now) {
        email = normEmail_(s[i].email);
        cache.put('sess:' + h, email, Math.min(21600, Math.floor((Number(s[i].expires) - now) / 1000)));
        break;
      }
    }
  }
  var user = email && userFor_(email); // removing an email from Users blocks that person at once
  if (!user) throw new Error('AUTH_REQUIRED');
  return user;
}

function logout_(token) {
  var h = hash_(token), s = rows_('Sessions'), sh = sheet_('Sessions');
  for (var i = s.length - 1; i >= 0; i--) {
    if (s[i].hash === h) sh.deleteRow(s[i]._row);
  }
  CacheService.getScriptCache().remove('sess:' + h);
  return { ok: true };
}

/* ---------- cards ---------- */
function cardOut_(o) {
  return {
    id: str_(o.id), name: str_(o.name), craft: str_(o.craft), contractorName: str_(o.contractor),
    idno: str_(o.idno), date: str_(o.date), photoId: str_(o.photoId), updatedBy: str_(o.updatedBy), updatedAt: str_(o.updatedAt)
  };
}

function listCards_() {
  return rows_('Cards').map(cardOut_);
}

function save_(email, c) {
  var name = clean_(c.name, 40), craft = clean_(c.craft, 28), con = clean_(c.contractorName, 26);
  var idno = clean_(c.idno, 20), date = clean_(c.date, 10);
  if (!name || !craft || !con || !idno) throw new Error('Name, craft, contractor and ID number are required.');
  if (date && !/^\d{4}-\d{2}-\d{2}$/.test(date)) throw new Error('Bad date.');
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var sh = sheet_('Cards'), all = rows_('Cards'), old = null;
    if (c.id) {
      for (var i = 0; i < all.length; i++) if (str_(all[i].id) === String(c.id)) { old = all[i]; break; }
      if (!old) throw new Error('Card not found.');
    }
    var id = old ? str_(old.id) : Utilities.getUuid();
    var photoId = old ? str_(old.photoId) : '';
    if (c.photo) {
      var newId = savePhoto_(c.photo, id);
      if (photoId) trash_(photoId);
      photoId = newId;
    }
    var vals = [id, name, craft, con, idno, date, photoId, email, new Date().toISOString()];
    if (old) sh.getRange(old._row, 1, 1, vals.length).setValues([vals]); else sh.appendRow(vals);
    return { ok: true, card: cardOut_({ id: id, name: name, craft: craft, contractor: con, idno: idno, date: date, photoId: photoId, updatedBy: email, updatedAt: vals[8] }) };
  } finally {
    lock.releaseLock();
  }
}

function remove_(id) {
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var all = rows_('Cards');
    for (var i = 0; i < all.length; i++) {
      if (str_(all[i].id) === String(id)) {
        if (str_(all[i].photoId)) trash_(str_(all[i].photoId));
        sheet_('Cards').deleteRow(all[i]._row);
        return { ok: true };
      }
    }
    throw new Error('Card not found.');
  } finally {
    lock.releaseLock();
  }
}

/* ---------- photos (Drive) ---------- */
function folder_() {
  return DriveApp.getFolderById(PropertiesService.getScriptProperties().getProperty('PHOTO_FOLDER'));
}

function savePhoto_(dataUrl, id) {
  var m = /^data:image\/jpeg;base64,([A-Za-z0-9+\/=]+)$/.exec(String(dataUrl));
  if (!m || m[1].length > MAX_PHOTO_CHARS) throw new Error('Photo must be a JPEG under about 450 KB.');
  var blob = Utilities.newBlob(Utilities.base64Decode(m[1]), 'image/jpeg', 'tcard-' + id + '.jpg');
  return folder_().createFile(blob).getId();
}

function trash_(fileId) {
  try { DriveApp.getFileById(fileId).setTrashed(true); } catch (e) { /* already gone */ }
}

function photos_(ids) {
  if (!Array.isArray(ids)) throw new Error('Bad request');
  var allowed = {};
  rows_('Cards').forEach(function (o) { if (str_(o.photoId)) allowed[str_(o.photoId)] = true; });
  var out = {};
  ids.slice(0, 10).forEach(function (pid) {
    if (allowed[pid]) out[pid] = 'data:image/jpeg;base64,' + Utilities.base64Encode(DriveApp.getFileById(pid).getBlob().getBytes());
  });
  return { ok: true, photos: out };
}
