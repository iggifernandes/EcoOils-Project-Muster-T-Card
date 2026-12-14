var VERSION = '2.0.0'; // Muster T-Card backend - bump on every change
/*
 * Muster T-Card backend (Google Apps Script; works standalone or attached to a Sheet -
 * setup() creates the "EcoOils Muster T-Card" Sheet if needed).
 * Sheets: Cards, Users (who may sign in: role + contractor), Sessions (30-day sign-ins).
 * Roles: admin = sees and edits everything and manages users; ic = sees and edits only the cards of their own contractor; trainer = signs people off on the Induction roster only.
 * Photos are JPEG files in a Drive folder created by setup().
 * Sign-in: email + 6-digit PIN -> 90-day session token. The PIN is only ever set after an emailed 6-digit code (first time or "Forgot PIN"); only a salted hash is stored.
 */
var SESSION_DAYS = 90;
var OTP_SECONDS = 600;
var MAX_PHOTO_CHARS = 600000;
var IC_LIST = ['PT. WEN', 'PT. GSB', 'PT. PBS', 'PT. KKS']; // the four main ICs (an admin can also add an IC user for another contractor)
var FORM_URL = 'https://forms.cloud.microsoft/Pages/ResponsePage.aspx?id=a40AkITMGEmQzmejDWDyxXIx4zeLKi9OiBrNj_y0GZ9UMlU1OFVaRENUSUNYRVlIU005RkZSWUw4Mi4u&origin=QRCode'; // Microsoft Forms induction assessment
var OWNER_EMAILS = ['ignatius.ambrosio@ecooils.com.my', 'iggifernandes@gmail.com']; // only these admins can see who created / last edited a card
var HEAD = {
  Cards: ['id', 'name', 'craft', 'contractor', 'idno', 'date', 'photoId', 'updatedBy', 'updatedAt', 'route', 'verified', 'verifiedBy', 'verifiedAt', 'createdBy', 'createdAt'],
  Users: ['email', 'name', 'role', 'contractor', 'pinHash'],
  Sessions: ['hash', 'email', 'expires'],
  Induction: ['idno', 'name', 'contractor', 'startedAt', 'status', 'completedAt', 'trainer', 'craft']
};

/* ---------- setup: run once from the editor (safe to run again after an update) ---------- */
function setup() {
  var props = PropertiesService.getScriptProperties();
  var ss = SpreadsheetApp.getActiveSpreadsheet(); // null when the script is not attached to a Sheet
  if (!ss) {
    var savedId = props.getProperty('SHEET_ID');
    ss = savedId ? SpreadsheetApp.openById(savedId) : SpreadsheetApp.create('EcoOils Muster T-Card');
  }
  props.setProperty('SHEET_ID', ss.getId());
  Object.keys(HEAD).forEach(function (n) {
    var sh = ss.getSheetByName(n) || ss.insertSheet(n);
    if (sh.getLastRow() === 0) { sh.appendRow(HEAD[n]); sh.setFrozenRows(1); }
    var have = sh.getDataRange().getValues()[0];
    HEAD[n].forEach(function (h) { // add any column an older version did not have
      if (have.indexOf(h) < 0) { sh.getRange(1, have.length + 1).setValue(h); have.push(h); }
    });
    sh.getRange(1, 1, sh.getMaxRows(), have.length).setNumberFormat('@'); // plain text: keeps ID numbers and dates as typed
  });
  var blank = ss.getSheetByName('Sheet1');
  if (blank && blank.getLastRow() === 0 && ss.getSheets().length > 1) ss.deleteSheet(blank);
  if (!props.getProperty('PHOTO_FOLDER')) {
    props.setProperty('PHOTO_FOLDER', DriveApp.createFolder('EcoOils Muster T-Card Photos').getId());
  }
  var users = sheet_('Users'), uh = users.getDataRange().getValues()[0], roleCol = uh.indexOf('role') + 1;
  if (users.getLastRow() === 1) {
    users.appendRow([Session.getEffectiveUser().getEmail().toLowerCase(), 'Admin', 'admin', '']);
  } else {
    rows_('Users').forEach(function (u) { // users from before roles existed had full access, so they become admins
      if (!str_(u.role)) users.getRange(u._row, roleCol).setValue('admin');
    });
  }
  Logger.log('Sheet: ' + ss.getUrl());
  Logger.log('Setup done. Add users from the app (Admin tab), then Deploy > Manage deployments > New version.');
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
  if (r.action === 'pinLogin') return pinLogin_(r.email, r.pin);
  if (r.action === 'checkin') return checkin_(r); // public: the induction QR opens this before the Microsoft form
  var user = auth_(r.token);
  switch (r.action) {
    case 'list': return { ok: true, version: VERSION, user: user, cards: listCards_(user), induction: listInduction_(user) };
    case 'induction': return { ok: true, induction: listInduction_(user) };
    case 'inductSave': requireTrainer_(user); return inductSave_(user, r);
    case 'inductRemove': requireAdmin_(user); return inductRemove_(user, r.idno);
    case 'verifyIds': requireAdmin_(user); return verifyIds_(user, r.ids);
    case 'verifyCard': requireAdmin_(user); return verifyCard_(user, r.id, r.value);
    case 'save': return save_(user, r.card || {});
    case 'remove': return remove_(user, r.id);
    case 'photos': return photos_(user, r.ids);
    case 'logout': return logout_(r.token);
    case 'setPin': return setPin_(user, r.pin);
    case 'users': requireAdmin_(user); return { ok: true, users: listUsers_() };
    case 'userSave': requireAdmin_(user); return userSave_(r.user || {});
    case 'userRemove': requireAdmin_(user); return userRemove_(user, r.email);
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

/* ---------- users and roles ---------- */
function userOut_(o) {
  var rl = str_(o.role).toLowerCase();
  var role = rl === 'admin' ? 'admin' : (rl === 'trainer' ? 'trainer' : 'ic'); // a blank or unknown role is never admin
  return { email: normEmail_(o.email), name: str_(o.name), role: role, contractor: role === 'ic' ? str_(o.contractor) : '', hasPin: !!str_(o.pinHash) };
}

function listUsers_() {
  return rows_('Users').map(userOut_);
}

function userFor_(email) {
  var u = rows_('Users');
  for (var i = 0; i < u.length; i++) {
    if (normEmail_(u[i].email) === email) return userOut_(u[i]);
  }
  return null;
}

function requireTrainer_(user) {
  if (user.role !== 'admin' && user.role !== 'trainer') throw new Error('Trainer or admin only.');
}

function requireAdmin_(user) {
  if (user.role !== 'admin') throw new Error('Admin only.');
}

function userSave_(u) {
  var email = normEmail_(u.email), name = clean_(u.name, 40), role = u.role === 'admin' ? 'admin' : (u.role === 'trainer' ? 'trainer' : 'ic');
  var contractor = role === 'ic' ? clean_(u.contractor, 26).toUpperCase() : '';
  if (!/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(email)) throw new Error('Enter a valid email address.');
  if (!name) throw new Error('Name is required.');
  if (role === 'ic' && !contractor) throw new Error('An IC user needs a contractor (choose one, or OTHER and type the company name).');
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var sh = sheet_('Users'), all = rows_('Users'), vals = [email, name, role, contractor], hit = null;
    for (var i = 0; i < all.length; i++) if (normEmail_(all[i].email) === email) { hit = all[i]; break; }
    if (hit && userOut_(hit).role === 'admin' && role !== 'admin' && adminCount_(all) < 2) throw new Error('There must be at least one admin.');
    if (hit) sh.getRange(hit._row, 1, 1, vals.length).setValues([vals]); else sh.appendRow(vals);
    return { ok: true, users: listUsers_() };
  } finally {
    lock.releaseLock();
  }
}

function adminCount_(all) {
  return all.filter(function (o) { return userOut_(o).role === 'admin'; }).length;
}

function userRemove_(me, emailIn) {
  var email = normEmail_(emailIn);
  if (email === me.email) throw new Error('You cannot remove yourself.');
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var all = rows_('Users');
    for (var i = 0; i < all.length; i++) {
      if (normEmail_(all[i].email) === email) {
        if (userOut_(all[i]).role === 'admin' && adminCount_(all) < 2) throw new Error('There must be at least one admin.');
        sheet_('Users').deleteRow(all[i]._row); // their sessions stop working at once: every request re-checks this sheet
        return { ok: true, users: listUsers_() };
      }
    }
    throw new Error('User not found.');
  } finally {
    lock.releaseLock();
  }
}

/* ---------- sign-in: emailed code, then 30-day session ---------- */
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
  return newSession_(email, user);
}

function newSession_(email, user) {
  var token = Utilities.getUuid() + Utilities.getUuid();
  var expires = Date.now() + SESSION_DAYS * 86400000;
  purgeSessions_();
  sheet_('Sessions').appendRow([hash_(token), email, String(expires)]);
  return { ok: true, token: token, expires: expires, user: user };
}

/* ---------- PIN: set only after an emailed code (first time or Forgot PIN); only a salted hash is stored ---------- */
function pinHash_(email, pin, salt) {
  return salt + ':' + hash_(salt + '|' + email + '|' + pin);
}

function pinLogin_(emailIn, pinIn) {
  var email = normEmail_(emailIn), pin = String(pinIn == null ? '' : pinIn).trim(), cache = CacheService.getScriptCache();
  var key = 'pa:' + email, n = Number(cache.get(key) || 0);
  if (n >= 5) throw new Error('Too many wrong PINs. Use Forgot PIN to get an emailed code.');
  var rec = null, all = rows_('Users');
  for (var i = 0; i < all.length; i++) if (normEmail_(all[i].email) === email) { rec = all[i]; break; }
  var stored = rec ? str_(rec.pinHash) : '', ok = false;
  if (stored && /^\d{6}$/.test(pin)) {
    var salt = stored.split(':')[0];
    ok = pinHash_(email, pin, salt) === stored;
  }
  if (!ok) { cache.put(key, String(n + 1), 900); throw new Error('Wrong email or PIN.'); }
  cache.remove(key);
  return newSession_(email, userOut_(rec));
}

function setPin_(user, pinIn) {
  var pin = String(pinIn == null ? '' : pinIn).trim();
  if (!/^\d{6}$/.test(pin)) throw new Error('PIN must be exactly 6 digits.');
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var sh = sheet_('Users'), col = sh.getDataRange().getValues()[0].indexOf('pinHash') + 1, all = rows_('Users');
    if (!col) throw new Error('Run setup() first.');
    for (var i = 0; i < all.length; i++) {
      if (normEmail_(all[i].email) === user.email) {
        sh.getRange(all[i]._row, col).setValue(pinHash_(user.email, pin, Utilities.getUuid()));
        CacheService.getScriptCache().remove('pa:' + user.email);
        return { ok: true };
      }
    }
    throw new Error('User not found.');
  } finally {
    lock.releaseLock();
  }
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
  var user = email && userFor_(email); // role and contractor are read fresh each time, so changes apply at once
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

/* ---------- induction roster: the gate for T-cards ---------- */
// A proper company ID / badge number: 4-20 letters, digits, - . /, at least one digit, no obvious placeholder.
function idOk_(s) {
  var v = normId_(s);
  return /^[A-Z0-9][A-Z0-9.\/-]{4,19}$/.test(v) && /\d/.test(v) && !/^(.)\1+$/.test(v) && !/(TEST|DUMMY|SAMPLE|XXXX|NONE|NULL|NA\/A)/.test(v);
}

function normId_(s) {
  return clean_(s, 20).toUpperCase().replace(/\s+/g, '');
}

function indOut_(o) {
  return {
    idno: str_(o.idno), name: str_(o.name), contractorName: str_(o.contractor),
    status: str_(o.status) === 'completed' ? 'completed' : 'started',
    startedAt: str_(o.startedAt), completedAt: str_(o.completedAt), trainer: str_(o.trainer), craft: str_(o.craft)
  };
}

function canSeeInd_(user, o) {
  if (user.role === 'admin' || user.role === 'trainer') return true;
  return !!user.contractor && str_(o.contractor) === user.contractor;
}

function listInduction_(user) {
  return rows_('Induction').filter(function (o) { return canSeeInd_(user, o); }).map(indOut_);
}

function findInd_(idno) {
  var key = normId_(idno), all = rows_('Induction');
  for (var i = 0; i < all.length; i++) if (normId_(all[i].idno) === key) return all[i];
  return null;
}

function today_() {
  return Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd');
}

// Public: the person scans the induction QR, enters name / ID / contractor here, then goes on to the Microsoft form.
function checkin_(r) {
  var name = clean_(r.name, 40), idno = normId_(r.idno), con = clean_(r.contractorName, 26), craft = clean_(r.craft, 28);
  if (!name || !idno || !con || !craft) throw new Error('Name, ID number, craft and contractor are required.');
  if (!idOk_(idno)) throw new Error('Enter a proper company ID / badge number (5-20 letters or digits, at least one digit).');
  var cache = CacheService.getScriptCache(), minute = 'ci_all_' + Math.floor(Date.now() / 60000);
  var n = Number(cache.get(minute) || 0);
  if (n > 60) throw new Error('Busy. Try again in a minute.');
  cache.put(minute, String(n + 1), 120);
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var ind = findInd_(idno);
    if (!ind) sheet_('Induction').appendRow([idno, name, con, new Date().toISOString(), 'started', '', '', craft]);
    // an existing record is never changed from this public page, so nobody can overwrite another person's details
    return { ok: true, status: ind && str_(ind.status) === 'completed' ? 'completed' : 'started', formUrl: FORM_URL };
  } finally {
    lock.releaseLock();
  }
}

// Trainer or admin signs a person off as having completed the induction (after the Microsoft assessment).
function inductSave_(user, r) {
  var name = clean_(r.name, 40), idno = normId_(r.idno), con = clean_(r.contractorName, 26), date = clean_(r.date, 10) || today_(), craft = clean_(r.craft, 28);
  if (!name || !idno || !con) throw new Error('Name, ID number and contractor are required.');
  if (!idOk_(idno)) throw new Error('Enter a proper company ID / badge number (5-20 letters or digits, at least one digit).');
  if (!/^\d{4}-\d{2}-\d{2}$/.test(date)) throw new Error('Bad date.');
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var sh = sheet_('Induction'), hit = findInd_(idno);
    var started = hit ? str_(hit.startedAt) : new Date().toISOString();
    if (!craft && hit) craft = str_(hit.craft);
    var vals = [idno, name, con, started, 'completed', date, user.email, craft];
    if (hit) sh.getRange(hit._row, 1, 1, vals.length).setValues([vals]); else sh.appendRow(vals);
    return { ok: true, induction: listInduction_(user) };
  } finally {
    lock.releaseLock();
  }
}

function inductRemove_(user, idno) {
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var hit = findInd_(idno);
    if (!hit) throw new Error('Not found.');
    sheet_('Induction').deleteRow(hit._row);
    return { ok: true, induction: listInduction_(user) };
  } finally {
    lock.releaseLock();
  }
}

/* ---------- cards (an IC user only ever sees and touches their own contractor's cards) ---------- */
function canSee_(user, o) {
  if (user.role === 'admin') return true;
  return !!user.contractor && str_(o.contractor) === user.contractor;
}

function isOwner_(user) { return !!user && user.role === 'admin' && OWNER_EMAILS.indexOf(String(user.email || '').toLowerCase()) >= 0; }

function cardOut_(o, user) {
  var out = {
    id: str_(o.id), name: str_(o.name), craft: str_(o.craft), contractorName: str_(o.contractor),
    idno: str_(o.idno), date: str_(o.date), photoId: str_(o.photoId),
    route: str_(o.route), verified: str_(o.verified) === 'yes' ? 'yes' : 'no', verifiedBy: str_(o.verifiedBy), verifiedAt: str_(o.verifiedAt)
  };
  if (isOwner_(user)) { // who made / last changed the card: visible to the owner only
    out.createdBy = str_(o.createdBy); out.createdAt = str_(o.createdAt);
    out.updatedBy = str_(o.updatedBy); out.updatedAt = str_(o.updatedAt);
  }
  return out;
}

function listCards_(user) {
  return rows_('Cards').filter(function (o) { return canSee_(user, o); }).map(function (o) { return cardOut_(o, user); });
}

function save_(user, c) {
  if (user.role === 'trainer') throw new Error('Trainers cannot make cards.');
  var name = clean_(c.name, 40), craft = clean_(c.craft, 28);
  var con = user.role === 'admin' ? clean_(c.contractorName, 26) : user.contractor; // an IC cannot choose another contractor
  var idno = clean_(c.idno, 20), date = clean_(c.date, 10);
  if (user.role !== 'admin' && !con) throw new Error('No contractor assigned to your account. Ask the admin.');
  if (!name || !craft || !con || !idno) throw new Error('Name, craft, contractor and ID number are required.');
  if (date && !/^\d{4}-\d{2}-\d{2}$/.test(date)) throw new Error('Bad date.');
  if (!idOk_(idno)) throw new Error('Enter a proper company ID / badge number (5-20 letters or digits, at least one digit).');
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var sh = sheet_('Cards'), all = rows_('Cards'), old = null;
    if (c.id) {
      for (var i = 0; i < all.length; i++) if (str_(all[i].id) === String(c.id)) { old = all[i]; break; }
      if (!old || !canSee_(user, old)) throw new Error('Card not found.');
    }
    var routeOut = old ? str_(old.route) : (c.route === 'ops' ? 'ops' : 'video');
    var verified = old ? str_(old.verified) : '', vBy = old ? str_(old.verifiedBy) : '', vAt = old ? str_(old.verifiedAt) : '';
    if (!old || normId_(old.idno) !== normId_(idno)) { // gate: a new person needs a completed induction, or an in-person (Operations) induction that stays unverified until the admin checks it
      var ind = findInd_(!old && c.rosterId ? c.rosterId : idno); // the badge number on the card may be corrected; the induction record is found by the ID the person checked in with
      var done = !!ind && str_(ind.status) === 'completed';
      routeOut = c.route === 'ops' ? 'ops' : 'video';
      if (done) {
        if (user.role !== 'admin' && str_(ind.contractor) !== con) throw new Error('This person is registered under another contractor.');
        name = clean_(ind.name, 40); date = str_(ind.completedAt); // the roster is the source of truth
        verified = 'yes'; vBy = str_(ind.trainer); vAt = str_(ind.completedAt);
      } else if (routeOut === 'ops') {
        if (!date) throw new Error('The induction date is required.');
        if (date > today_()) throw new Error('The induction date cannot be in the future.');
        verified = 'no'; vBy = ''; vAt = '';
      } else {
        throw new Error('No completed Live Plant induction for this ID number. The trainer must sign them off first, or choose the in-person (Operations) route.');
      }
    }
    for (var d = 0; d < all.length; d++) { // one card per badge number
      if (str_(all[d].id) !== (old ? str_(old.id) : '') && normId_(all[d].idno) === normId_(idno)) throw new Error('A card with this ID number already exists.');
    }
    var id = old ? str_(old.id) : Utilities.getUuid();
    var photoId = old ? str_(old.photoId) : '';
    if (!c.photo && !photoId) throw new Error('A photo is required before the T-Card can be made.');
    if (!date) throw new Error('The induction date is required.');
    if (c.photo) {
      var newId = savePhoto_(c.photo, id);
      if (photoId) trash_(photoId);
      photoId = newId;
    }
    var nowIso = new Date().toISOString();
    var cBy = old ? str_(old.createdBy) : user.email, cAt = old ? str_(old.createdAt) : nowIso; // set once, never changed
    var vals = [id, name, craft, con, idno, date, photoId, user.email, nowIso, routeOut, verified, vBy, vAt, cBy, cAt];
    if (old) sh.getRange(old._row, 1, 1, vals.length).setValues([vals]); else sh.appendRow(vals);
    return { ok: true, card: cardOut_({ id: id, name: name, craft: craft, contractor: con, idno: idno, date: date, photoId: photoId, updatedBy: user.email, updatedAt: vals[8], route: routeOut, verified: verified, verifiedBy: vBy, verifiedAt: vAt, createdBy: cBy, createdAt: cAt }, user) };
  } finally {
    lock.releaseLock();
  }
}

function verifyCols_() {
  var h = sheet_('Cards').getDataRange().getValues()[0], cols = { verified: h.indexOf('verified') + 1, by: h.indexOf('verifiedBy') + 1, at: h.indexOf('verifiedAt') + 1 };
  if (!cols.verified || !cols.by || !cols.at) throw new Error('Run setup once in the Apps Script editor to add the verification columns.');
  return cols;
}

// Admin pastes the ID numbers from the Operations induction list: matching cards become verified.
function verifyIds_(user, ids) {
  if (!Array.isArray(ids)) throw new Error('Bad request');
  var set = {}, list = [];
  ids.forEach(function (x) { var k = normId_(x); if (k && !set[k]) { set[k] = 1; list.push(k); } });
  if (!list.length) throw new Error('Paste at least one ID number.');
  if (list.length > 3000) throw new Error('Too many ID numbers at once (limit 3000).');
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var cols = verifyCols_(), sh = sheet_('Cards'), all = rows_('Cards'), seen = {}, now = 0, already = 0, stamp = new Date().toISOString();
    all.forEach(function (o) {
      var k = normId_(o.idno);
      if (!set[k]) return;
      seen[k] = 1;
      if (str_(o.verified) === 'yes') { already++; return; }
      sh.getRange(o._row, cols.verified).setValue('yes');
      sh.getRange(o._row, cols.by).setValue(user.email);
      sh.getRange(o._row, cols.at).setValue(stamp);
      now++;
    });
    var notCarded = list.filter(function (k) { return !seen[k]; });
    return { ok: true, verifiedNow: now, alreadyVerified: already, notCarded: notCarded.slice(0, 200), notCardedCount: notCarded.length, cards: listCards_(user) };
  } finally {
    lock.releaseLock();
  }
}

function verifyCard_(user, id, value) {
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var cols = verifyCols_(), all = rows_('Cards'), sh = sheet_('Cards');
    for (var i = 0; i < all.length; i++) {
      if (str_(all[i].id) === String(id)) {
        var yes = value === 'yes';
        sh.getRange(all[i]._row, cols.verified).setValue(yes ? 'yes' : 'no');
        sh.getRange(all[i]._row, cols.by).setValue(yes ? user.email : '');
        sh.getRange(all[i]._row, cols.at).setValue(yes ? new Date().toISOString() : '');
        return { ok: true, cards: listCards_(user) };
      }
    }
    throw new Error('Card not found.');
  } finally {
    lock.releaseLock();
  }
}

function remove_(user, id) {
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var all = rows_('Cards');
    for (var i = 0; i < all.length; i++) {
      if (str_(all[i].id) === String(id) && canSee_(user, all[i])) {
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

function photos_(user, ids) {
  if (!Array.isArray(ids)) throw new Error('Bad request');
  var allowed = {};
  rows_('Cards').forEach(function (o) { if (str_(o.photoId) && canSee_(user, o)) allowed[str_(o.photoId)] = true; });
  var want = ids.slice(0, 10).filter(function (pid) { return allowed[pid]; }), out = {};
  var cache = CacheService.getScriptCache(), cached = {};
  try { cached = cache.getAll(want.map(function (pid) { return 'ph:' + pid; })); } catch (e) { cached = {}; }
  var toPut = {};
  want.forEach(function (pid) {
    var hit = cached['ph:' + pid];
    if (hit) { out[pid] = hit; return; }
    var data = 'data:image/jpeg;base64,' + Utilities.base64Encode(DriveApp.getFileById(pid).getBlob().getBytes());
    out[pid] = data;
    if (data.length < 95000) toPut['ph:' + pid] = data; // the cache holds up to 100 KB per entry; a photo id never changes its picture
  });
  try { if (Object.keys(toPut).length) cache.putAll(toPut, 21600); } catch (e) { /* cache is only a speed-up */ }
  return { ok: true, photos: out };
}
