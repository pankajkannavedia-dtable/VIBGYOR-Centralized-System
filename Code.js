/**
 * ============================================================================
 *  VIBGYOR CONTROL CENTER — Code.gs  (simple version)
 *  - Login with username / email + password (PASSWORD column of AUTH_USERS)
 *  - No session expiry, no one-time links, no activity log
 *  - Super Admin gives each user access to systems (with a role per system)
 *  - Systems open with the user's ID; child systems (Delegation, Checklist …)
 *    still call doPost "sso_verify" to know who the user is
 *  - Forgot password: 6-digit OTP on the user's email
 *  Run setupSheets() once from the editor to create the sheets and headers.
 * ============================================================================
 */

/* ───────────────────────── SETTINGS ───────────────────────── */
const CFG = {
  SS_ID:        '1HaWqu41QB3yj0ysR4xInYOBgGiEceuxv_ZBKT2XWXL4',   // backend spreadsheet
  HUB_TITLE:    'Vibgyor Poly Additives — Control Center',
  MIN_PASSWORD: 8,
  OTP_MINUTES:  10,
  OTP_TRIES:    5,
  FIRST_ADMIN:  { USERNAME: 'admin', FULL_NAME: 'System Administrator', EMAIL: '', PASSWORD: 'Vibgyor@2026' }
};

/* Sheet names and headers (row 1). setupSheets() creates them. */
const SHEETS = {
  USERS:   'AUTH_USERS',
  SYSTEMS: 'AUTH_SYSTEMS',
  ROLES:   'AUTH_ROLES',
  ACCESS:  'AUTH_USER_ACCESS'
};
const HEADERS = {
  USERS:   ['USER_ID', 'USERNAME', 'EMAIL', 'FULL_NAME', 'MOBILE', 'DEPARTMENT', 'DESIGNATION', 'PASSWORD',
            'IS_SUPER_ADMIN', 'STATUS', 'LAST_LOGIN', 'CREATED_ON', 'REMARKS'],
  SYSTEMS: ['SYSTEM_ID', 'SYSTEM_NAME', 'DESCRIPTION', 'ICON', 'WEBAPP_URL', 'OPEN_MODE', 'CATEGORY',
            'COLOR', 'SORT_ORDER', 'STATUS', 'MAINTENANCE_MSG', 'CREATED_ON', 'REMARKS'],
  ROLES:   ['ROLE_ID', 'SYSTEM_ID', 'ROLE_CODE', 'ROLE_NAME', 'IS_SYSTEM_ADMIN', 'STATUS', 'REMARKS'],
  ACCESS:  ['ACCESS_ID', 'USER_ID', 'SYSTEM_ID', 'ROLE_ID', 'STATUS', 'VALID_FROM', 'VALID_TO',
            'GRANTED_BY', 'GRANTED_ON', 'REMARKS']
};
const USER_STATUS   = ['ACTIVE', 'INACTIVE', 'SUSPENDED'];
const SYSTEM_STATUS = ['ACTIVE', 'MAINTENANCE', 'HIDDEN'];
const SECRET_COLS   = ['PASSWORD'];
const DATE_ONLY     = ['VALID_FROM', 'VALID_TO'];

/* ───────────────────────── VALUE HELPERS ───────────────────────── */
function s_(v)  { return String(v == null ? '' : v).trim(); }
function lc_(v) { return s_(v).toLowerCase(); }
function up_(v) { return s_(v).toUpperCase(); }
function isTrue_(v) { if (v === true) return true; const s = lc_(v); return s === 'true' || s === 'yes' || s === '1' || s === 'y'; }
/** Text starting with = + - @ is stored as plain text (no formulas). */
function clean_(v) { return (typeof v === 'string' && /^[=+\-@]/.test(v)) ? "'" + v : v; }
function fmt_(v, f) {
  return v instanceof Date ? Utilities.formatDate(v, Session.getScriptTimeZone(), f || 'yyyy-MM-dd HH:mm') : (v == null ? '' : v);
}
function dateIn_(v) {
  const s = s_(v);
  if (!s) return '';
  const m = s.match(/^(\d{4})-(\d{2})-(\d{2})$/);
  if (!m) throw new Error('Invalid date "' + s + '". Use yyyy-mm-dd.');
  return new Date(Number(m[1]), Number(m[2]) - 1, Number(m[3]));
}
function activeNow_(from, to) {
  const now = new Date();
  if (from instanceof Date && now < from) return false;
  if (to instanceof Date) { const t = new Date(to); t.setHours(23, 59, 59, 999); if (now > t) return false; }
  return true;
}

/* ───────────────────────── SHEET ACCESS ───────────────────────── */
let SS_ = null;
const SH_ = {}, RC_ = {};

function ss_() { if (!SS_) SS_ = SpreadsheetApp.openById(CFG.SS_ID); return SS_; }

function headers_(sh) {
  const h = sh.getRange(1, 1, 1, Math.max(1, sh.getLastColumn())).getValues()[0].map(x => String(x).trim());
  while (h.length && !h[h.length - 1]) h.pop();
  return h;
}

/** Sheet with its headers in row 1 (creates the sheet / header row / missing columns when needed). */
function sheet_(key) {
  if (SH_[key]) return SH_[key];
  const name = SHEETS[key], cols = HEADERS[key];
  let sh = ss_().getSheetByName(name);
  if (!sh) sh = ss_().insertSheet(name);
  let h = headers_(sh);
  if (!h.length || !h.some(x => cols.indexOf(x) > -1)) {
    /* row 1 is empty or holds data, not headers: put the headers on top */
    if (sh.getLastRow() >= 1 && h.length) sh.insertRowBefore(1);
    sh.getRange(1, 1, 1, cols.length).setValues([cols]);
    h = cols.slice();
  } else {
    const missing = cols.filter(c => h.indexOf(c) < 0);
    if (missing.length) sh.getRange(1, h.length + 1, 1, missing.length).setValues([missing]);
  }
  sh.getRange(1, 1, 1, Math.max(cols.length, headers_(sh).length)).setFontWeight('bold').setBackground('#0B4F6E').setFontColor('#ffffff');
  sh.setFrozenRows(1);
  return (SH_[key] = sh);
}

/** All non-blank rows as objects keyed by header, plus _row. */
function read_(key) {
  if (RC_[key]) return RC_[key];
  const sh = sheet_(key), h = headers_(sh), last = sh.getLastRow(), rows = [];
  if (last >= 2) {
    sh.getRange(2, 1, last - 1, h.length).getValues().forEach((r, i) => {
      if (r.every(c => c === '' || c === null)) return;
      const o = { _row: i + 2 };
      h.forEach((k, j) => { o[k] = r[j]; });
      rows.push(o);
    });
  }
  return (RC_[key] = rows);
}
function invalidate_(key) { if (key) delete RC_[key]; else Object.keys(RC_).forEach(k => delete RC_[k]); }

/** Updates the given columns of rowNum, or appends a new row when rowNum is empty. */
function write_(key, obj, rowNum) {
  const sh = sheet_(key), h = headers_(sh);
  const cur = rowNum ? sh.getRange(rowNum, 1, 1, h.length).getValues()[0] : h.map(() => '');
  h.forEach((k, i) => { if (Object.prototype.hasOwnProperty.call(obj, k)) cur[i] = clean_(obj[k]); });
  if (rowNum) sh.getRange(rowNum, 1, 1, h.length).setValues([cur]);
  else sh.appendRow(cur);
  invalidate_(key);
}

/** Keeps only the rows where keep(obj) is true. Returns the number removed. */
function rewrite_(key, keep) {
  const sh = sheet_(key), h = headers_(sh), last = sh.getLastRow();
  if (last < 2) return 0;
  const body = sh.getRange(2, 1, last - 1, h.length).getValues();
  const filled = body.filter(r => !r.every(c => c === '' || c === null));
  const kept = filled.filter(r => { const o = {}; h.forEach((k, i) => { o[k] = r[i]; }); return keep(o); });
  const removed = filled.length - kept.length;
  if (!removed) return 0;
  sh.getRange(2, 1, body.length, h.length).clearContent();
  if (kept.length) sh.getRange(2, 1, kept.length, h.length).setValues(kept);
  invalidate_(key);
  return removed;
}

function nextId_(key, col, prefix, pad) {
  const re = new RegExp('^' + prefix + '(\\d+)$');
  let max = 0;
  read_(key).forEach(r => { const m = s_(r[col]).match(re); if (m) max = Math.max(max, Number(m[1])); });
  return prefix + String(max + 1).padStart(pad, '0');
}

/** Rows for the browser: no _row, no password, dates as text. */
function plain_(rows) {
  return rows.map(r => {
    const o = {};
    Object.keys(r).forEach(k => {
      if (k === '_row' || SECRET_COLS.indexOf(k) > -1) return;
      o[k] = fmt_(r[k], DATE_ONLY.indexOf(k) > -1 ? 'yyyy-MM-dd' : null);
    });
    return o;
  });
}

function withLock_(fn) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) throw new Error('System is busy. Please try again.');
  try { const r = fn(); SpreadsheetApp.flush(); return r; }
  finally { lock.releaseLock(); }
}

function checkPassword_(p) {
  p = s_(p);
  if (p.length < CFG.MIN_PASSWORD) throw new Error('Password must be at least ' + CFG.MIN_PASSWORD + ' characters.');
  if (!/[A-Za-z]/.test(p) || !/\d/.test(p)) throw new Error('Password must contain letters and numbers.');
}

/* ───────────────────────── USER KEY (no expiry) ─────────────────────────
   After login the browser keeps "USER_ID.lock". The lock stops anyone from
   typing another user's ID by hand. It never expires. */
function secret_() {
  const p = PropertiesService.getScriptProperties();
  let s = p.getProperty('AUTH_SECRET');
  if (!s) { s = Utilities.getUuid() + Utilities.getUuid(); p.setProperty('AUTH_SECRET', s); }
  return s;
}
function userKey_(u) {
  const id = s_(u.USER_ID);
  return id + '.' + Utilities.base64EncodeWebSafe(Utilities.computeHmacSha256Signature(id, secret_()));
}
/** User row of a key, or throws SESSION_EXPIRED (the browser then shows the login page). */
function requireSession_(key) {
  const k = s_(key), i = k.lastIndexOf('.');
  if (i < 1) throw new Error('SESSION_EXPIRED');
  const u = findUserById_(k.slice(0, i));
  if (!u || up_(u.STATUS) !== 'ACTIVE' || userKey_(u) !== k) throw new Error('SESSION_EXPIRED');
  return u;
}

/* ───────────────────────── WEB APP ───────────────────────── */
function doGet() {
  return HtmlService.createTemplateFromFile('Index').evaluate()
    .setTitle(CFG.HUB_TITLE)
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}
function include(filename) { return HtmlService.createHtmlOutputFromFile(filename).getContent(); }

/* ───────────────────────── USERS ───────────────────────── */
function findUserById_(id) { id = s_(id); return read_('USERS').find(u => s_(u.USER_ID) === id) || null; }
function findUserByLogin_(identifier) {
  const v = lc_(identifier);
  if (!v) return null;
  return read_('USERS').find(u => s_(u.USER_ID) && (lc_(u.USERNAME) === v || (lc_(u.EMAIL) && lc_(u.EMAIL) === v))) || null;
}
function publicUser_(u) {
  return {
    userId: s_(u.USER_ID), username: s_(u.USERNAME), fullName: s_(u.FULL_NAME) || s_(u.USERNAME),
    email: s_(u.EMAIL), mobile: s_(u.MOBILE), department: s_(u.DEPARTMENT), designation: s_(u.DESIGNATION),
    isSuperAdmin: isTrue_(u.IS_SUPER_ADMIN), mustChangePassword: false
  };
}

/* ───────────────────────── LOGIN / LOGOUT / PASSWORD ───────────────────────── */
/** identifier = USERNAME or EMAIL. Returns {ok, sessionToken, hub} or {ok:false, error}. */
function login(identifier, password) {
  if (!s_(identifier) || !s_(password)) return { ok: false, error: 'Enter your username and password.' };
  const u = findUserByLogin_(identifier);
  if (!u || !s_(u.PASSWORD) || s_(u.PASSWORD) !== s_(password)) return { ok: false, error: 'Invalid username or password.' };
  if (up_(u.STATUS) !== 'ACTIVE') return { ok: false, error: 'Your account is ' + (lc_(u.STATUS) || 'not active') + '. Contact the admin.' };
  try { write_('USERS', { LAST_LOGIN: new Date() }, u._row); } catch (e) {}
  return { ok: true, sessionToken: userKey_(u), mustChangePassword: false, hub: hubData_(u) };
}

function logout() { return { ok: true }; }

function changeMyPassword(token, oldPassword, newPassword) {
  const u = requireSession_(token);
  if (s_(oldPassword) !== s_(u.PASSWORD)) throw new Error('Current password is wrong.');
  checkPassword_(newPassword);
  if (s_(oldPassword) === s_(newPassword)) throw new Error('New password must be different from the current one.');
  withLock_(() => write_('USERS', { PASSWORD: s_(newPassword) }, u._row));
  return { ok: true, sessionToken: userKey_(u), hub: hubData_(u) };
}

/* ───────────────────────── FORGOT PASSWORD (OTP on email) ───────────────────────── */
function otpHash_(u, otp) {
  return Utilities.base64Encode(Utilities.computeHmacSha256Signature(s_(u.USER_ID) + '|' + s_(otp), secret_()));
}

/** Step 1: sends a 6-digit OTP to the user's email. Same answer whether or not the account exists. */
function forgotSendOtp(identifier) {
  const DONE = { ok: true, msg: 'If this account has a registered email, a 6-digit OTP has been sent to it. It is valid for ' + CFG.OTP_MINUTES + ' minutes.' };
  if (!s_(identifier)) return { ok: false, error: 'Enter your username or email.' };
  const u = findUserByLogin_(identifier);
  if (!u || up_(u.STATUS) !== 'ACTIVE' || !s_(u.EMAIL)) return DONE;
  const cache = CacheService.getScriptCache(), key = 'OTP_' + s_(u.USER_ID), old = cache.get(key);
  if (old && Date.now() - JSON.parse(old).at < 60000) return { ok: false, error: 'An OTP was sent less than a minute ago. Check your email or try again in a minute.' };
  const otp = String(100000 + parseInt(Utilities.getUuid().replace(/-/g, '').slice(0, 12), 16) % 900000);
  cache.put(key, JSON.stringify({ hash: otpHash_(u, otp), at: Date.now(), tries: 0 }), CFG.OTP_MINUTES * 60);
  const name = s_(u.FULL_NAME) || s_(u.USERNAME);
  MailApp.sendEmail({
    to: s_(u.EMAIL),
    subject: 'Vibgyor Control Center – password reset OTP',
    body: 'Hello ' + name + ',\n\nYour OTP to reset the Control Center password is ' + otp + '. It is valid for ' + CFG.OTP_MINUTES +
      ' minutes.\n\nIf you did not ask for this, ignore this email; your password stays the same.',
    htmlBody: '<div style="font-family:Arial,sans-serif;color:#0B2A4A;max-width:480px"><p>Hello ' + name + ',</p>' +
      '<p>Your OTP to reset the Vibgyor Control Center password is:</p>' +
      '<p style="font-size:28px;font-weight:bold;letter-spacing:6px;background:#EEF5FF;padding:12px 18px;border-radius:10px;display:inline-block">' + otp + '</p>' +
      '<p>It is valid for ' + CFG.OTP_MINUTES + ' minutes.</p>' +
      '<p style="color:#6A7893;font-size:12px">If you did not ask for this, ignore this email; your password stays the same.</p></div>'
  });
  return DONE;
}

/** Step 2: checks the OTP and saves the new password. */
function forgotResetPassword(identifier, otp, newPassword) {
  const BAD = { ok: false, error: 'The OTP is wrong or has expired. Ask for a new OTP.' };
  const u = findUserByLogin_(identifier);
  if (!u || up_(u.STATUS) !== 'ACTIVE') return BAD;
  const cache = CacheService.getScriptCache(), key = 'OTP_' + s_(u.USER_ID), raw = cache.get(key);
  if (!raw) return BAD;
  const s = JSON.parse(raw);
  if (otpHash_(u, otp) !== s.hash) {
    s.tries = (s.tries || 0) + 1;
    if (s.tries >= CFG.OTP_TRIES) { cache.remove(key); return { ok: false, error: 'Too many wrong OTPs. Ask for a new OTP.' }; }
    cache.put(key, JSON.stringify(s), Math.max(1, CFG.OTP_MINUTES * 60 - Math.floor((Date.now() - s.at) / 1000)));
    return { ok: false, error: 'Wrong OTP. ' + (CFG.OTP_TRIES - s.tries) + ' tries left.' };
  }
  try { checkPassword_(newPassword); } catch (e) { return { ok: false, error: e.message }; }
  withLock_(() => write_('USERS', { PASSWORD: s_(newPassword) }, u._row));
  cache.remove(key);
  return { ok: true };
}

/* ───────────────────────── ACCESS ───────────────────────── */
/** What a user may do in one system: allowed, role, admin. */
function ctx_(u, systemId) {
  systemId = up_(systemId);
  const c = {
    allowed: false, error: '',
    userId: s_(u.USER_ID), username: s_(u.USERNAME), fullName: s_(u.FULL_NAME) || s_(u.USERNAME),
    email: s_(u.EMAIL), department: s_(u.DEPARTMENT), designation: s_(u.DESIGNATION),
    isSuperAdmin: isTrue_(u.IS_SUPER_ADMIN),
    systemId: systemId, roleId: '', roleCode: '', roleName: '', isAdmin: false, permissions: {}
  };
  const sys = read_('SYSTEMS').find(x => up_(x.SYSTEM_ID) === systemId);
  if (!sys || up_(sys.STATUS) === 'HIDDEN') { c.error = 'System not found.'; return c; }

  const acc = read_('ACCESS').find(a => s_(a.USER_ID) === c.userId && up_(a.SYSTEM_ID) === systemId &&
    (up_(a.STATUS) || 'ACTIVE') === 'ACTIVE' && activeNow_(a.VALID_FROM, a.VALID_TO));
  const role = acc ? read_('ROLES').find(r => s_(r.ROLE_ID) === s_(acc.ROLE_ID) && up_(r.STATUS) !== 'INACTIVE') : null;

  if (role) {
    c.roleId = s_(role.ROLE_ID); c.roleCode = up_(role.ROLE_CODE); c.roleName = s_(role.ROLE_NAME);
    c.isAdmin = isTrue_(role.IS_SYSTEM_ADMIN) || c.isSuperAdmin;
  } else if (c.isSuperAdmin) {
    c.roleCode = 'ADMIN'; c.roleName = 'Super Admin'; c.isAdmin = true;
  } else {
    c.error = 'You do not have access to this system.';
    return c;
  }
  c.allowed = true;
  return c;
}

/* ───────────────────────── HUB ───────────────────────── */
function hubData_(u) {
  const systems = [], cats = {};
  read_('SYSTEMS').forEach(sys => {
    const id = up_(sys.SYSTEM_ID), status = up_(sys.STATUS) || 'ACTIVE';
    if (!id || status === 'HIDDEN') return;
    const c = ctx_(u, id);
    if (!c.allowed) return;
    const cat = up_(sys.CATEGORY) || 'GENERAL';
    cats[cat] = 1;
    systems.push({
      systemId: id, name: s_(sys.SYSTEM_NAME) || id, description: s_(sys.DESCRIPTION),
      icon: s_(sys.ICON) || '🔧', category: cat, color: s_(sys.COLOR) || '#4B3FA8',
      sortOrder: Number(sys.SORT_ORDER) || 999, status: status, maintenanceMsg: s_(sys.MAINTENANCE_MSG),
      openMode: up_(sys.OPEN_MODE) === 'NEW_TAB' ? 'NEW_TAB' : 'IFRAME',
      roleCode: c.roleCode, roleName: c.roleName, isAdmin: c.isAdmin
    });
  });
  systems.sort((a, b) => a.sortOrder - b.sortOrder);
  return { user: publicUser_(u), systems: systems, categories: Object.keys(cats).sort() };
}

function getHub(token) { return { ok: true, hub: hubData_(requireSession_(token)) }; }

/** URL of a system with ?sso=<user key> so the system knows who opened it. */
function openSystem(token, systemId) {
  const u = requireSession_(token);
  const id = up_(systemId), c = ctx_(u, id);
  if (!c.allowed) throw new Error(c.error);
  const sys = read_('SYSTEMS').find(x => up_(x.SYSTEM_ID) === id);
  if (up_(sys.STATUS) === 'MAINTENANCE' && !c.isAdmin) throw new Error(s_(sys.MAINTENANCE_MSG) || 'This system is under maintenance. Please try later.');
  const base = s_(sys.WEBAPP_URL);
  if (!base) throw new Error('This system has no web app URL yet. Contact the admin.');
  return {
    ok: true, systemId: id, name: s_(sys.SYSTEM_NAME) || id,
    openMode: up_(sys.OPEN_MODE) === 'NEW_TAB' ? 'NEW_TAB' : 'IFRAME',
    url: base + (base.indexOf('?') > -1 ? '&' : '?') + 'sso=' + encodeURIComponent(userKey_(u))
  };
}

/* ───────────────────────── CHILD SYSTEMS (server to server) ─────────────────────────
   POST { action:'sso_verify', sso, systemId }  →  { ok:true, user:{…} } or { ok:false, error }
   POST { action:'login', identifier, password, systemId }  →  same answer, for a system's own login screen */
function doPost(e) {
  let out;
  try {
    const b = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    if (b.action === 'sso_verify') out = ssoVerify_(b);
    else if (b.action === 'login') out = systemLogin_(b);
    else if (b.action === 'ping') out = { ok: true, version: 'simple' };
    else out = { ok: false, error: 'Unknown action.' };
  } catch (err) {
    out = { ok: false, error: 'Bad request.' };
  }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

function ssoVerify_(b) {
  let u;
  try { u = requireSession_(b.sso); } catch (e) { return { ok: false, error: 'Please open this system again from the Control Center.' }; }
  const c = ctx_(u, b.systemId);
  if (!c.allowed) return { ok: false, error: c.error };
  return { ok: true, user: c };
}

/** Checks ID + password for a child system's login screen. No session token is given to the child. */
function systemLogin_(b) {
  const u = findUserByLogin_(b.identifier);
  if (!u || !s_(u.PASSWORD) || s_(u.PASSWORD) !== s_(b.password)) return { ok: false, error: 'Invalid username or password.' };
  if (up_(u.STATUS) !== 'ACTIVE') return { ok: false, error: 'Your account is ' + (lc_(u.STATUS) || 'not active') + '. Contact the admin.' };
  const c = ctx_(u, b.systemId);
  if (!c.allowed) return { ok: false, error: c.error };
  return { ok: true, user: c };
}

/* ───────────────────────── ADMIN (Super Admin only) ───────────────────────── */
function admGuard_(token) {
  const u = requireSession_(token);
  if (!isTrue_(u.IS_SUPER_ADMIN)) throw new Error('Admin access required.');
  return u;
}
function admWrite_(token, fn) {
  const me = admGuard_(token);
  const result = withLock_(() => { invalidate_(); return fn(me); });
  invalidate_();
  return { ok: true, result: result == null ? null : result, data: adminData_(me) };
}
function adminData_(me) {
  return {
    me: publicUser_(me),
    /* Super Admin only (see admGuard_): passwords are included so they can be looked up */
    users:      read_('USERS').filter(r => s_(r.USER_ID)).map(r => Object.assign(plain_([r])[0], { PASSWORD: s_(r.PASSWORD) })),
    systems:    plain_(read_('SYSTEMS').filter(r => s_(r.SYSTEM_ID))),
    systemKeys: {},
    roles:      plain_(read_('ROLES').filter(r => s_(r.ROLE_ID))),
    access:     plain_(read_('ACCESS').filter(r => s_(r.ACCESS_ID))),
    features:   []
  };
}
function admin_getAll(token) { return { ok: true, data: adminData_(admGuard_(token)) }; }

/** Delegation and Checklist tasks are linked to people by full name, so two users cannot share one. */
function assertUniqueName_(name, ownRow) {
  if (read_('USERS').some(x => s_(x.USER_ID) && x._row !== ownRow && lc_(x.FULL_NAME) === lc_(name))) {
    throw new Error('Another user is already called "' + name + '". Add a surname or initial.');
  }
}

function assertSuperAdminLeft_(users) {
  if (!users.some(u => isTrue_(u.IS_SUPER_ADMIN) && up_(u.STATUS) === 'ACTIVE')) throw new Error('At least one ACTIVE Super Admin must remain.');
}

/** u = {USER_ID (blank = new), USERNAME, EMAIL, FULL_NAME, MOBILE, DEPARTMENT, DESIGNATION, IS_SUPER_ADMIN, STATUS, REMARKS, PASSWORD (new users)} */
function admin_saveUser(token, u) {
  return admWrite_(token, me => {
    u = u || {};
    const isNew = !s_(u.USER_ID);
    const username = lc_(u.USERNAME), email = lc_(u.EMAIL), name = s_(u.FULL_NAME), status = up_(u.STATUS) || 'ACTIVE';
    if (!/^[a-z0-9._-]{3,40}$/.test(username)) throw new Error('Username: 3–40 characters (a–z, 0–9, dot, dash, underscore).');
    if (!name) throw new Error('Full name is required.');
    if (email && !/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email)) throw new Error('Email is not valid.');
    if (USER_STATUS.indexOf(status) < 0) throw new Error('Invalid status.');

    const users = read_('USERS').filter(x => s_(x.USER_ID));
    const old = isNew ? null : users.find(x => s_(x.USER_ID) === s_(u.USER_ID));
    if (!isNew && !old) throw new Error('User not found: ' + u.USER_ID);
    const others = users.filter(x => !old || x._row !== old._row);
    if (others.some(x => lc_(x.USERNAME) === username)) throw new Error('Username "' + username + '" is already taken.');
    if (email && others.some(x => lc_(x.EMAIL) === email)) throw new Error('Email is already used by another user.');
    if (!old || lc_(old.FULL_NAME) !== lc_(name)) assertUniqueName_(name, old ? old._row : null);
    if (old && s_(old.USER_ID) === s_(me.USER_ID) && status !== 'ACTIVE') throw new Error('You cannot deactivate your own account.');

    const rec = {
      USERNAME: username, EMAIL: email, FULL_NAME: name, MOBILE: s_(u.MOBILE), DEPARTMENT: s_(u.DEPARTMENT),
      DESIGNATION: s_(u.DESIGNATION), IS_SUPER_ADMIN: isTrue_(u.IS_SUPER_ADMIN), STATUS: status, REMARKS: s_(u.REMARKS)
    };
    if (isNew) {
      checkPassword_(u.PASSWORD);
      Object.assign(rec, { USER_ID: nextId_('USERS', 'USER_ID', 'U', 4), PASSWORD: s_(u.PASSWORD), CREATED_ON: new Date() });
    } else {
      rec.USER_ID = s_(old.USER_ID);
    }
    assertSuperAdminLeft_(others.concat([rec]));
    write_('USERS', rec, old ? old._row : null);
    return rec.USER_ID;
  });
}

function admin_resetPassword(token, userId, newPassword) {
  return admWrite_(token, () => {
    const u = findUserById_(userId);
    if (!u) throw new Error('User not found.');
    checkPassword_(newPassword);
    write_('USERS', { PASSWORD: s_(newPassword) }, u._row);
  });
}

function admin_deleteUser(token, userId) {
  return admWrite_(token, me => {
    userId = s_(userId);
    if (userId === s_(me.USER_ID)) throw new Error('You cannot delete your own account.');
    const users = read_('USERS').filter(x => s_(x.USER_ID));
    if (!users.some(x => s_(x.USER_ID) === userId)) throw new Error('User not found.');
    assertSuperAdminLeft_(users.filter(x => s_(x.USER_ID) !== userId));
    rewrite_('ACCESS', r => s_(r.USER_ID) !== userId);
    rewrite_('USERS', r => s_(r.USER_ID) !== userId);
  });
}

/** s = {SYSTEM_ID, SYSTEM_NAME, DESCRIPTION, ICON, WEBAPP_URL, OPEN_MODE, CATEGORY, COLOR, SORT_ORDER, STATUS, MAINTENANCE_MSG, REMARKS} */
function admin_saveSystem(token, s, isNew) {
  return admWrite_(token, () => {
    s = s || {};
    const id = up_(s.SYSTEM_ID);
    if (!/^[A-Z0-9_]{2,30}$/.test(id)) throw new Error('System ID: 2–30 characters, A–Z, 0–9, _ only.');
    const name = s_(s.SYSTEM_NAME);
    if (!name) throw new Error('System name is required.');
    const status = up_(s.STATUS) || 'ACTIVE';
    if (SYSTEM_STATUS.indexOf(status) < 0) throw new Error('Invalid status.');
    const url = s_(s.WEBAPP_URL);
    if (url && !/^https:\/\//i.test(url)) throw new Error('Web app URL must start with https://');
    const color = s_(s.COLOR) || '#4B3FA8';
    if (!/^#[0-9a-f]{6}$/i.test(color)) throw new Error('Color must be a 6-digit hex like #4B3FA8.');

    const old = read_('SYSTEMS').find(x => up_(x.SYSTEM_ID) === id);
    if (isNew && old) throw new Error('System "' + id + '" already exists.');
    if (!isNew && !old) throw new Error('System not found: ' + id);
    const rec = {
      SYSTEM_ID: id, SYSTEM_NAME: name, DESCRIPTION: s_(s.DESCRIPTION), ICON: s_(s.ICON) || '🔧', WEBAPP_URL: url,
      OPEN_MODE: up_(s.OPEN_MODE) === 'NEW_TAB' ? 'NEW_TAB' : 'IFRAME', CATEGORY: up_(s.CATEGORY) || 'GENERAL',
      COLOR: color, SORT_ORDER: Number(s.SORT_ORDER) || 999, STATUS: status, MAINTENANCE_MSG: s_(s.MAINTENANCE_MSG), REMARKS: s_(s.REMARKS)
    };
    if (isNew) rec.CREATED_ON = new Date();
    write_('SYSTEMS', rec, old ? old._row : null);
  });
}

/** Removes the system with its roles and access rows. */
function admin_deleteSystem(token, systemId) {
  return admWrite_(token, () => {
    const id = up_(systemId);
    if (!read_('SYSTEMS').some(x => up_(x.SYSTEM_ID) === id)) throw new Error('System not found.');
    rewrite_('ACCESS', r => up_(r.SYSTEM_ID) !== id);
    rewrite_('ROLES', r => up_(r.SYSTEM_ID) !== id);
    rewrite_('SYSTEMS', r => up_(r.SYSTEM_ID) !== id);
  });
}

/** New: r = {SYSTEM_ID, ROLE_CODE, ROLE_NAME, IS_SYSTEM_ADMIN, STATUS, REMARKS}. Edit: r.ROLE_ID + fields. */
function admin_saveRole(token, r, isNew) {
  return admWrite_(token, () => {
    r = r || {};
    let old = null, rec;
    if (isNew) {
      const sysId = up_(r.SYSTEM_ID), code = up_(r.ROLE_CODE);
      if (!read_('SYSTEMS').some(x => up_(x.SYSTEM_ID) === sysId)) throw new Error('Select a valid system.');
      if (!/^[A-Z0-9_]{1,20}$/.test(code)) throw new Error('Role code: A–Z, 0–9, _ only.');
      const roleId = sysId + '_' + code;
      if (read_('ROLES').some(x => s_(x.ROLE_ID) === roleId)) throw new Error('Role "' + roleId + '" already exists.');
      rec = { ROLE_ID: roleId, SYSTEM_ID: sysId, ROLE_CODE: code };
    } else {
      old = read_('ROLES').find(x => s_(x.ROLE_ID) === s_(r.ROLE_ID));
      if (!old) throw new Error('Role not found.');
      rec = {};
    }
    if (!s_(r.ROLE_NAME)) throw new Error('Role name is required.');
    Object.assign(rec, {
      ROLE_NAME: s_(r.ROLE_NAME), IS_SYSTEM_ADMIN: isTrue_(r.IS_SYSTEM_ADMIN),
      STATUS: up_(r.STATUS) === 'INACTIVE' ? 'INACTIVE' : 'ACTIVE', REMARKS: s_(r.REMARKS)
    });
    write_('ROLES', rec, old ? old._row : null);
  });
}

function admin_deleteRole(token, roleId) {
  return admWrite_(token, () => {
    roleId = s_(roleId);
    const used = read_('ACCESS').filter(a => s_(a.ROLE_ID) === roleId).length;
    if (used) throw new Error('This role is given to ' + used + ' user(s). Change their access first.');
    if (!rewrite_('ROLES', r => s_(r.ROLE_ID) !== roleId)) throw new Error('Role not found.');
  });
}

/** One user's access: list = [{SYSTEM_ID, ROLE_ID ('' = no access), STATUS, VALID_FROM, VALID_TO}] */
function admin_setUserAccess(token, userId, list) {
  return admWrite_(token, me => {
    const u = findUserById_(userId);
    if (!u) throw new Error('User not found.');
    const uid = s_(u.USER_ID);
    (list || []).forEach(a => {
      const sysId = up_(a.SYSTEM_ID), roleId = s_(a.ROLE_ID);
      if (!sysId) return;
      const same = r => s_(r.USER_ID) === uid && up_(r.SYSTEM_ID) === sysId;
      if (!roleId) { rewrite_('ACCESS', r => !same(r)); return; }
      const role = read_('ROLES').find(r => s_(r.ROLE_ID) === roleId);
      if (!role || up_(role.SYSTEM_ID) !== sysId) throw new Error('Role ' + roleId + ' does not belong to ' + sysId + '.');
      const vf = dateIn_(a.VALID_FROM), vt = dateIn_(a.VALID_TO);
      if (vf && vt && vt < vf) throw new Error(sysId + ': Valid To is before Valid From.');
      const rec = { USER_ID: uid, SYSTEM_ID: sysId, ROLE_ID: roleId, STATUS: up_(a.STATUS) === 'INACTIVE' ? 'INACTIVE' : 'ACTIVE', VALID_FROM: vf, VALID_TO: vt };
      const cur = read_('ACCESS').filter(same);
      if (cur.length) {
        const keep = cur[0];
        if (cur.length > 1) rewrite_('ACCESS', r => !(same(r) && s_(r.ACCESS_ID) !== s_(keep.ACCESS_ID)));
        if (s_(keep.ROLE_ID) !== roleId) { rec.GRANTED_BY = s_(me.USERNAME); rec.GRANTED_ON = new Date(); }
        write_('ACCESS', rec, read_('ACCESS').find(r => s_(r.ACCESS_ID) === s_(keep.ACCESS_ID))._row);
      } else {
        rec.ACCESS_ID = nextId_('ACCESS', 'ACCESS_ID', 'A', 5);
        rec.GRANTED_BY = s_(me.USERNAME); rec.GRANTED_ON = new Date();
        write_('ACCESS', rec, null);
      }
    });
  });
}

/* ───────────────────────── SETUP (run from the editor) ───────────────────────── */
/** Creates the 4 sheets with their headers (row 1) and the first Super Admin when there are no users. */
function setupSheets() {
  Object.keys(SHEETS).forEach(k => sheet_(k));
  ['USERS', 'ACCESS'].forEach(k => sheet_(k).getRange('A:A').setNumberFormat('@'));
  const pw = headers_(sheet_('USERS')).indexOf('PASSWORD') + 1;
  if (pw) sheet_('USERS').getRange(1, pw, sheet_('USERS').getMaxRows(), 1).setNumberFormat('@');
  secret_();
  if (!read_('USERS').some(u => s_(u.USER_ID))) {
    const a = CFG.FIRST_ADMIN;
    checkPassword_(a.PASSWORD);
    write_('USERS', { USER_ID: 'U0001', USERNAME: lc_(a.USERNAME), EMAIL: lc_(a.EMAIL), FULL_NAME: a.FULL_NAME,
      PASSWORD: a.PASSWORD, IS_SUPER_ADMIN: true, STATUS: 'ACTIVE', CREATED_ON: new Date() }, null);
    Logger.log('First Super Admin created → username: ' + a.USERNAME + ' | password: ' + a.PASSWORD);
  }
  Logger.log('Sheets ready: ' + Object.keys(SHEETS).map(k => SHEETS[k]).join(', ') + ' (spreadsheet: ' + ss_().getName() + ')');
}


/** Run once from the editor: gives permission to send the OTP emails. */
function authorizeMail() { Logger.log('Mail OK. Emails left today: ' + MailApp.getRemainingDailyQuota()); }


/* ───────────────────────── CONNECTED SYSTEMS (run once from the editor) ─────────────────────────
   Adds Delegation / Checklist / O2D / E2O to AUTH_SYSTEMS, creates a "User" role for each,
   and gives every ACTIVE user access to all four. Safe to run again: it only adds what is missing. */
const CONNECTED_SYSTEMS = [
  { SYSTEM_ID: 'DELEGATION', SYSTEM_NAME: 'Delegation', ICON: '📋', COLOR: '#262262', CATEGORY: 'OPERATIONS', SORT_ORDER: 1,
    DESCRIPTION: 'Delegation ERP — tasks, doer dashboard, score card',
    WEBAPP_URL: 'https://script.google.com/macros/s/AKfycbz-O___1c6VPJgGZT18UB5P3Lgme4PHsrNGg62_l9NTasTzX5barXtRkqCL5ACgIYZF/exec?page=delegation&embed=1' },
  { SYSTEM_ID: 'CHECKLIST', SYSTEM_NAME: 'Checklist', ICON: '✅', COLOR: '#4B3FC8', CATEGORY: 'OPERATIONS', SORT_ORDER: 2,
    DESCRIPTION: 'Recurring checklist tasks',
    WEBAPP_URL: 'https://script.google.com/macros/s/AKfycbz-O___1c6VPJgGZT18UB5P3Lgme4PHsrNGg62_l9NTasTzX5barXtRkqCL5ACgIYZF/exec?page=checklist&embed=1' },
  { SYSTEM_ID: 'O2D', SYSTEM_NAME: 'O2D System', ICON: '🚚', COLOR: '#0E8A4C', CATEGORY: 'SALES', SORT_ORDER: 3,
    DESCRIPTION: 'Order to Dispatch',
    WEBAPP_URL: 'https://script.google.com/macros/s/AKfycbxuuei41YQwXnVsrEGjvvHsZoJilddCUVCNpDBwmJtxvkCr1ilYFA4OQMrBZSaPgFJk/exec' },
  { SYSTEM_ID: 'E2O', SYSTEM_NAME: 'E2O System', ICON: '📝', COLOR: '#F5821F', CATEGORY: 'SALES', SORT_ORDER: 4,
    DESCRIPTION: 'Enquiry to Order',
    WEBAPP_URL: 'https://script.google.com/macros/s/AKfycbxSo-y3wHUXtWDxL4OPNY746uOECnPL0p1ICf6MWa4urkgR6AZMI3XPAq51WErcWmzcHw/exec' },
  { SYSTEM_ID: 'HELP_TICKET', SYSTEM_NAME: 'Help Ticket', ICON: '🎫', COLOR: '#1ABC9C', CATEGORY: 'OPERATIONS', SORT_ORDER: 5,
    DESCRIPTION: 'Raise and track help tickets',
    WEBAPP_URL: 'https://script.google.com/macros/s/AKfycbz-O___1c6VPJgGZT18UB5P3Lgme4PHsrNGg62_l9NTasTzX5barXtRkqCL5ACgIYZF/exec?page=helpticket&embed=1' }
];

function setupConnectedSystems_RUN_ONCE() {
  withLock_(() => {
    invalidate_();

    // 1) Remove the wrong rows written earlier (link was saved in SYSTEM_NAME)
    const removed = rewrite_('SYSTEMS', r => !/^https:\/\//i.test(s_(r.SYSTEM_NAME)));
    if (removed) Logger.log('Removed ' + removed + ' wrong row(s) from ' + SHEETS.SYSTEMS);

    CONNECTED_SYSTEMS.forEach(sys => {
      // 2) System row — update if it exists, else add
      const old = read_('SYSTEMS').find(x => up_(x.SYSTEM_ID) === sys.SYSTEM_ID);
      const rec = Object.assign({}, sys, { OPEN_MODE: 'IFRAME', STATUS: 'ACTIVE', MAINTENANCE_MSG: '', REMARKS: 'Access: all users' });
      if (!old) rec.CREATED_ON = new Date();
      write_('SYSTEMS', rec, old ? old._row : null);
      Logger.log((old ? 'Updated system ' : 'Added system ') + sys.SYSTEM_ID);

      // 3) "User" role for this system
      const roleId = sys.SYSTEM_ID + '_USER';
      if (!read_('ROLES').some(r => s_(r.ROLE_ID) === roleId)) {
        write_('ROLES', { ROLE_ID: roleId, SYSTEM_ID: sys.SYSTEM_ID, ROLE_CODE: 'USER', ROLE_NAME: 'User',
          IS_SYSTEM_ADMIN: false, STATUS: 'ACTIVE', REMARKS: '' }, null);
        Logger.log('Added role ' + roleId);
      }

      // 4) Access for every ACTIVE user who does not have it yet
      let given = 0;
      read_('USERS').filter(u => s_(u.USER_ID) && up_(u.STATUS) === 'ACTIVE').forEach(u => {
        const has = read_('ACCESS').some(a => s_(a.USER_ID) === s_(u.USER_ID) && up_(a.SYSTEM_ID) === sys.SYSTEM_ID);
        if (has) return;
        write_('ACCESS', { ACCESS_ID: nextId_('ACCESS', 'ACCESS_ID', 'A', 5), USER_ID: s_(u.USER_ID), SYSTEM_ID: sys.SYSTEM_ID,
          ROLE_ID: roleId, STATUS: 'ACTIVE', VALID_FROM: '', VALID_TO: '', GRANTED_BY: 'setup', GRANTED_ON: new Date(), REMARKS: '' }, null);
        given++;
      });
      Logger.log(sys.SYSTEM_ID + ': access given to ' + given + ' user(s)');
    });
  });
  invalidate_();
}

/* ───────────────────────── HRMS + ATTENDANCE (run once from the editor) ─────────────────────────
   Adds the two systems and their roles. Gives NO access: the Super Admin does that per user.
   Safe to run again: it only adds what is missing. */
const HR_SYSTEMS = [
  { SYSTEM_ID: 'HRMS', SYSTEM_NAME: 'HRMS', ICON: '👥', COLOR: '#0B4F6E', CATEGORY: 'HR', SORT_ORDER: 6,
    DESCRIPTION: 'Recruitment and onboarding', OPEN_MODE: 'IFRAME', ROLES: ['ADMIN', 'HR'],
    WEBAPP_URL: 'https://script.google.com/macros/s/AKfycbwtiQWeHTXqhoUunq1O5433cQR8Jb8JtdYhIWahTLyYbr3hFyVsr7ZJrECeVvEV5z-cBA/exec' },
  /* NEW_TAB: punch-in needs the browser location, which the Control Center frame does not allow */
  { SYSTEM_ID: 'ATTENDANCE', SYSTEM_NAME: 'Attendance', ICON: '🕒', COLOR: '#4B3FA8', CATEGORY: 'HR', SORT_ORDER: 7,
    DESCRIPTION: 'Punch in / out, leave and overtime', OPEN_MODE: 'NEW_TAB', ROLES: ['ADMIN', 'EMPLOYEE'],
    WEBAPP_URL: 'https://script.google.com/macros/s/AKfycbyg-XYE9gx2wfKh099e54DHhB5c-6AVXO3xjSnaKp79Ie011EZXE3QLKEP8aDsdtqr4/exec' }
];

function setupHrSystems_RUN_ONCE() {
  withLock_(() => {
    invalidate_();
    HR_SYSTEMS.forEach(sys => {
      if (!read_('SYSTEMS').some(x => up_(x.SYSTEM_ID) === sys.SYSTEM_ID)) {
        const rec = Object.assign({ STATUS: 'ACTIVE', CREATED_ON: new Date() }, sys);
        delete rec.ROLES;
        write_('SYSTEMS', rec, null);
        Logger.log('Added system ' + sys.SYSTEM_ID);
      }
      sys.ROLES.forEach(code => {
        const roleId = sys.SYSTEM_ID + '_' + code;
        if (read_('ROLES').some(r => s_(r.ROLE_ID) === roleId)) return;
        write_('ROLES', { ROLE_ID: roleId, SYSTEM_ID: sys.SYSTEM_ID, ROLE_CODE: code,
          ROLE_NAME: code === 'HR' ? 'HR' : code.charAt(0) + code.slice(1).toLowerCase(),
          IS_SYSTEM_ADMIN: code === 'ADMIN', STATUS: 'ACTIVE', REMARKS: '' }, null);
        Logger.log('Added role ' + roleId);
      });
    });
  });
  invalidate_();
}

/* Attendance spreadsheet: holds the Employees and Employee_Locations tabs that Employees.js edits. */
const ATTENDANCE_SS_ID = '14GFtmzWca9fXlK2yBdh_HS2osstsDGhJpyNVpJWOOX0';

function testLogin() {
  const r = login('Radha', 'Radha@123');
  Logger.log('Sheet: ' + ss_().getName());
  Logger.log('Login result: ' + (r.ok ? 'OK' : r.error));
  Logger.log('This project /exec: ' + ScriptApp.getService().getUrl());
}