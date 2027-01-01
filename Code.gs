/**
 * ============================================================================
 *  REAL-ESTATE INVENTORY MANAGER  —  Google Apps Script backend (API only)
 * ----------------------------------------------------------------------------
 *  Multi-tenant: this file serves one tenant per request, in that tenant's own
 *  spreadsheet. Platform.gs (same project) holds tenants, subscriptions and
 *  billing. See GOLIVE.md.
 *
 *  Sheets in each tenant spreadsheet
 *    Inventory  – one row per listing (soft delete, nothing is ever lost)
 *    AuditLog   – every add / edit / close / delete / restore
 *    Users      – login accounts (salted SHA-256 hashes, roles admin | staff)
 *    Settings   – branding for shared images, stale-listing threshold
 *    Enquiries  – customers and follow-ups
 *
 *  Roles
 *    admin  – everything (address, owner, commission, delete, restore, settings)
 *    staff  – add / edit listings; never receives address, owner or commission
 * ============================================================================
 */

var API_VERSION = '3.0.0';
var TENANT = null;       // the tenant this request belongs to
var TENANT_SS = null;    // and its spreadsheet
var MIN_PASSWORD = 8;
var TZ = 'Asia/Kolkata';
var SESSION_SECONDS = 6 * 60 * 60;       // CacheService maximum
var MAX_FAILED_LOGINS = 5;
var LOCKOUT_SECONDS = 10 * 60;
var AUDIT_DAYS = 400;                    // history sent to the dashboard (monthly chart needs ~12 months)
var AUDIT_MAX_ROWS = 5000;

var SHEETS = { INV: 'Inventory', LOG: 'AuditLog', USERS: 'Users', SET: 'Settings', ENQ: 'Enquiries' };

// [Header shown in the sheet, key used by the API]
var INV_COLS = [
  ['S/N', 'sn'], ['Building Name', 'building'], ['Listing Title', 'title'],
  ['Property Type', 'type'], ['Transaction', 'txn'], ['Status', 'status'],
  ['Locality', 'locality'], ['Address', 'address'], ['Flat / Unit No', 'flatNo'],
  ['Configuration', 'config'], ['Carpet Area (sq ft)', 'area'], ['Floor', 'floor'],
  ['Furnishing', 'furnishing'], ['Price', 'price'], ['Deposit', 'deposit'],
  ['Negotiable', 'negotiable'], ['Managed By (TMC / GP)', 'managedBy'], ['Agent Name', 'agent'],
  ['Owner Name', 'ownerName'], ['Owner Phone', 'ownerPhone'], ['Commission', 'commission'],
  ['Notes', 'notes'], ['Listed Date', 'listed'], ['Last Update', 'updated'],
  ['Closed Date', 'closed'], ['Weeks Old', 'weeksOld'], ['Deleted', 'deleted'],
  ['Deleted On', 'deletedOn'], ['Property Category', 'category'],
  ['Agreement End', 'agreementEnd'], ['Last Confirmed', 'confirmed'], ['Commission Received', 'commReceived'],
  ['Built-up Area (sq ft)', 'builtup'], ['Deposit Terms', 'depositTerm'], ['Agent No', 'agentPhone'], ['Price in Words', 'priceWords']
];

var ENQ_COLS = [
  ['ID', 'id'], ['Created', 'created'], ['Created By', 'createdBy'], ['Assigned To', 'assignedTo'],
  ['Name', 'name'], ['Phone', 'phone'], ['Rent / Sale', 'txn'], ['Property Type', 'type'],
  ['Property Category', 'category'], ['Configuration', 'config'], ['Locality', 'locality'], ['Budget', 'budget'],
  ['Source', 'source'], ['Referred By', 'sourceName'], ['Status', 'status'], ['Next Action', 'nextType'],
  ['Next Date', 'nextDate'], ['Notes', 'notes'], ['Last Update', 'updated'], ['Deleted', 'deleted']
];
var DATE_KEYS = { listed: 1, updated: 1, closed: 1, deletedOn: 1, agreementEnd: 1, confirmed: 1 };
var NUM_KEYS = { area: 1, builtup: 1, price: 1, deposit: 1, commission: 1, commReceived: 1 };
var ADMIN_ONLY = ['address', 'ownerName', 'ownerPhone', 'commission', 'commReceived'];
var EDITABLE = ['building', 'title', 'type', 'txn', 'status', 'locality', 'address', 'flatNo',
  'config', 'area', 'floor', 'furnishing', 'price', 'deposit', 'negotiable', 'managedBy',
  'agent', 'ownerName', 'ownerPhone', 'commission', 'notes', 'listed', 'closed', 'category', 'agreementEnd', 'commReceived',
  'builtup', 'depositTerm', 'agentPhone'];

var LISTS = {
  sources: ['Phone call', 'WhatsApp', 'Walk-in', 'Referral', 'Agent'],
  enqStatuses: ['New', 'Following up', 'Visit planned', 'Won', 'Lost'],
  nextTypes: ['Call', 'Site visit', 'Send options', 'Other'],
  categories: ['G.P Building', 'TMC Building'],
  types: ['Shop', 'Flat', 'Warehouse'],
  txns: ['Rent', 'Sale'],
  statuses: ['Available', 'On Hold', 'Sold', 'Rented', 'Withdrawn'],
  managedBy: ['Direct-TMC', 'Direct-GP', 'Via-TMC', 'Via-GP'],
  terms: ['Final', 'Negotiable'],
  furnishing: ['Unfurnished', 'Semi-Furnished', 'Furnished'],
  configs: ['1 RK', '1 BHK', '1.5 BHK', '2 BHK', '2.5 BHK', '3 BHK', '4+ BHK']
};

var SETTING_DEFAULTS = {
  businessName: 'Your Realty',
  agentName: '',
  phone: '',
  tagline: 'Trusted property partner',
  footerNote: 'Prices and availability subject to change. Contact us for site visits.',
  showBuilding: 'Yes',
  staleWeeks: '4',
  renewDays: '60'
};

// ---------------------------------------------------------------------------
//  Entry points
// ---------------------------------------------------------------------------

function doGet() {
  return json_({ ok: true, service: 'Real-Estate Inventory API', version: API_VERSION });
}

function doPost(e) {
  var out;
  try {
    var req = JSON.parse(e.postData.contents);
    out = route_(req);
  } catch (err) {
    out = { ok: false, code: err.code || 'ERROR', error: String(err.message || err) };
  }
  return json_(out);
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function fail_(code, msg) {
  var e = new Error(msg);
  e.code = code;
  throw e;
}

function route_(req) {
  TENANT = TENANT_SS = null;
  if (String(req.action).indexOf('p.') === 0) return platformRoute_(req);
  if (req.action === 'login') return login_(req);
  var user = auth_(req.token);

  switch (req.action) {
    case 'bootstrap':    return bootstrap_(user);
    case 'logout':       CacheService.getScriptCache().remove('tok_' + req.token); return { ok: true };
    case 'save':         return withLock_(function () { return save_(user, req); });
    case 'remove':       return withLock_(function () { return remove_(user, req, true); });
    case 'restore':      return withLock_(function () { return remove_(user, req, false); });
    case 'saveSettings': return withLock_(function () { return saveSettings_(user, req); });
    case 'changePassword': return withLock_(function () { return changePassword_(user, req); });
    case 'listUsers':    return listUsers_(user);
    case 'addUser':      return withLock_(function () { return addUser_(user, req); });
    case 'resetPassword': return withLock_(function () { return resetPassword_(user, req); });
    case 'setRole':      return withLock_(function () { return setRole_(user, req); });
    case 'removeUser':   return withLock_(function () { return removeUser_(user, req); });
    case 'saveEnquiry':  return withLock_(function () { return saveEnquiry_(user, req); });
    case 'removeEnquiry': return withLock_(function () { return removeEnquiry_(user, req); });
    case 'confirm':      return withLock_(function () { return confirm_(user, req); });
    case 'agreement':    return withLock_(function () { return agreement_(user, req); });
    case 'relist':       return withLock_(function () { return relist_(user, req); });
    default:             fail_('BAD_ACTION', 'Unknown action: ' + req.action);
  }
}

function withLock_(fn) {
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try { return fn(); } finally { lock.releaseLock(); }
}

// ---------------------------------------------------------------------------
//  Auth
// ---------------------------------------------------------------------------

function hash_(salt, password) {
  var bytes = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, salt + ':' + password, Utilities.Charset.UTF_8);
  return bytes.map(function (b) { return ('0' + (b & 0xff).toString(16)).slice(-2); }).join('');
}

function login_(req) {
  var teid = cleanTeid_(req.teid);
  var username = String(req.username || '').trim().toLowerCase();
  var password = String(req.password || '');
  if (!teid || !username || !password) fail_('LOGIN', 'Enter TEID, username and password.');

  var cache = CacheService.getScriptCache();
  var failKey = 'fail_' + teid + '|' + username;
  var fails = Number(cache.get(failKey) || 0);
  if (fails >= MAX_FAILED_LOGINS) fail_('LOCKED', 'Too many attempts. Try again in 10 minutes.');

  var t = tenant_(teid);
  if (t) {
    useTenant_(t);
    var u = findUser_(username);
    if (u && u.salt && u.hash && hash_(u.salt, password) === u.hash) {
      cache.remove(failKey);
      assertSubscribed_(t);   // said only to someone who knows the password
      return { ok: true, token: startSession_(u), user: { username: u.username, role: u.role } };
    }
  }
  cache.put(failKey, String(fails + 1), LOCKOUT_SECONDS);
  fail_('LOGIN', 'Wrong TEID, username or password.');
}

/** A session remembers part of the password hash, so a reset or removal ends it at once. */
function startSession_(u) {
  var token = Utilities.getUuid() + Utilities.getUuid().replace(/-/g, '');
  CacheService.getScriptCache().put('tok_' + token, JSON.stringify({ teid: TENANT.teid, username: u.username, v: u.hash.slice(0, 16) }), SESSION_SECONDS);
  return token;
}

/** The tenant always comes from the server-side session, never from the request. */
function auth_(token) {
  if (!token) fail_('AUTH', 'Please sign in.');
  var raw = CacheService.getScriptCache().get('tok_' + token);
  if (!raw) fail_('AUTH', 'Session expired. Please sign in again.');
  var session = JSON.parse(raw);
  var t = tenant_(session.teid);
  if (!t) fail_('AUTH', 'Your sign-in is no longer valid. Please sign in again.');
  assertSubscribed_(t);
  useTenant_(t);
  var u = findUser_(session.username);
  if (!u || u.hash.slice(0, 16) !== session.v) fail_('AUTH', 'Your sign-in is no longer valid. Please sign in again.');
  return { username: u.username, role: u.role };
}

// ---------------------------------------------------------------------------
//  Users: password change and staff management
// ---------------------------------------------------------------------------

function userRows_() {
  var rows = sheet_(SHEETS.USERS).getDataRange().getValues();
  var out = [];
  for (var i = 1; i < rows.length; i++) {
    var name = String(rows[i][0]).trim().toLowerCase();
    if (!name) continue;
    out.push({
      row: i + 1, username: name,
      role: String(rows[i][1]).trim().toLowerCase() === 'admin' ? 'admin' : 'staff',
      salt: String(rows[i][2] || ''), hash: String(rows[i][3] || '')
    });
  }
  return out;
}

function findUser_(username) {
  var name = String(username || '').trim().toLowerCase();
  var all = userRows_();
  for (var i = 0; i < all.length; i++) if (all[i].username === name) return all[i];
  return null;
}

function checkNewPassword_(pw) {
  pw = String(pw || '');
  if (pw.length < MIN_PASSWORD) fail_('INVALID', 'Password must be at least ' + MIN_PASSWORD + ' characters.');
  if (pw !== pw.trim()) fail_('INVALID', 'Password cannot start or end with a space.');
  return pw;
}

function writePassword_(u, pw) {
  var salt = Utilities.getUuid();
  u.salt = salt;
  u.hash = hash_(salt, pw);
  // Also clears column E, so an old pending password cannot overwrite this one later
  sheet_(SHEETS.USERS).getRange(u.row, 3, 1, 3).setValues([[u.salt, u.hash, '']]);
}

function changePassword_(user, req) {
  var u = findUser_(user.username);
  var cache = CacheService.getScriptCache();
  var failKey = 'fail_' + TENANT.teid + '|' + user.username;
  var fails = Number(cache.get(failKey) || 0);
  if (fails >= MAX_FAILED_LOGINS) fail_('LOCKED', 'Too many attempts. Try again in 10 minutes.');
  if (hash_(u.salt, String(req.current || '')) !== u.hash) {
    cache.put(failKey, String(fails + 1), LOCKOUT_SECONDS);
    fail_('INVALID', 'Current password is wrong.');
  }
  var next = checkNewPassword_(req.password);
  if (next === String(req.current)) fail_('INVALID', 'Choose a password different from the current one.');
  writePassword_(u, next);
  cache.remove(failKey);
  log_(user, 'USER', '', 'Changed own password', null);
  return { ok: true, token: startSession_(u) };
}

function publicUsers_() {
  return userRows_().map(function (u) { return { username: u.username, role: u.role, ready: !!u.hash }; });
}

function listUsers_(user) {
  requireAdmin_(user);
  return { ok: true, users: publicUsers_() };
}

function addUser_(user, req) {
  requireAdmin_(user);
  if (TENANT.maxUsers && userRows_().length >= TENANT.maxUsers) {
    fail_('LIMIT', 'Your plan allows ' + TENANT.maxUsers + ' logins. Remove one or upgrade the plan.');
  }
  var name = String(req.username || '').trim().toLowerCase();
  if (!/^[a-z][a-z0-9._-]{2,29}$/.test(name)) {
    fail_('INVALID', 'Username: 3 to 30 characters, starting with a letter. Use letters, numbers, dot, dash or underscore.');
  }
  if (findUser_(name)) fail_('INVALID', 'That username already exists.');
  var pw = checkNewPassword_(req.password);
  var role = req.role === 'admin' ? 'admin' : 'staff';
  var salt = Utilities.getUuid();
  sheet_(SHEETS.USERS).appendRow([name, role, salt, hash_(salt, pw), '']);
  log_(user, 'USER', '', 'Added ' + role + ' login: ' + name, null);
  return { ok: true, users: publicUsers_() };
}

function otherUser_(user, req) {
  requireAdmin_(user);
  var u = findUser_(req.username);
  if (!u) fail_('NOT_FOUND', 'That user no longer exists.');
  if (u.username === user.username) fail_('INVALID', 'You cannot do this to your own login. Use Change password, or ask another admin.');
  return u;
}

function resetPassword_(user, req) {
  var u = otherUser_(user, req);
  writePassword_(u, checkNewPassword_(req.password));
  CacheService.getScriptCache().remove('fail_' + TENANT.teid + '|' + u.username);
  log_(user, 'USER', '', 'Reset password for ' + u.username, null);
  return { ok: true, users: publicUsers_() };
}

function setRole_(user, req) {
  var u = otherUser_(user, req);
  var role = req.role === 'admin' ? 'admin' : 'staff';
  sheet_(SHEETS.USERS).getRange(u.row, 2).setValue(role);
  log_(user, 'USER', '', 'Made ' + u.username + ' ' + role, null);
  return { ok: true, users: publicUsers_() };
}

function removeUser_(user, req) {
  var u = otherUser_(user, req);
  sheet_(SHEETS.USERS).deleteRow(u.row);
  log_(user, 'USER', '', 'Removed login: ' + u.username, null);
  return { ok: true, users: publicUsers_() };
}

function requireAdmin_(user) {
  if (user.role !== 'admin') fail_('FORBIDDEN', 'Only an admin can do this.');
}

// ---------------------------------------------------------------------------
//  Sheet helpers
// ---------------------------------------------------------------------------

function ss_() {
  // Never fall back to another spreadsheet: that is how one tenant would see another's data
  if (!TENANT_SS) fail_('SETUP', 'No tenant selected.');
  return TENANT_SS;
}

function sheet_(name) {
  var sh = ss_().getSheetByName(name);
  if (!sh) fail_('SETUP', 'Sheet "' + name + '" is missing from this tenant\'s spreadsheet.');
  return sh;
}

function colIndex_(key) {
  for (var i = 0; i < INV_COLS.length; i++) if (INV_COLS[i][1] === key) return i;
  return -1;
}

function iso_(d) { return Utilities.formatDate(d, TZ, "yyyy-MM-dd'T'HH:mm:ssXXX"); }

function parseDate_(v) {
  if (!v) return '';
  if (v instanceof Date) return v;
  v = String(v);
  if (/^\d{4}-\d{2}-\d{2}$/.test(v)) return Utilities.parseDate(v, TZ, 'yyyy-MM-dd');
  var d = new Date(v);
  return isNaN(d.getTime()) ? '' : d;
}

function isClosed_(status) { return status === 'Sold' || status === 'Rented'; }

function weeksOld_(o, now) {
  if (!o.listed) return '';
  var end = (isClosed_(o.status) && o.closed) ? new Date(o.closed) : now;
  var w = Math.floor((end.getTime() - new Date(o.listed).getTime()) / (7 * 86400000));
  return w < 0 ? 0 : w;
}

/** Indian numbering in words, for example 2550000 -> "Rupees Twenty Five Lakh Fifty Thousand only". */
function words_(n) {
  n = Math.round(Number(n));
  if (!isFinite(n) || n <= 0) return '';
  var one = ['', 'One', 'Two', 'Three', 'Four', 'Five', 'Six', 'Seven', 'Eight', 'Nine', 'Ten', 'Eleven', 'Twelve',
    'Thirteen', 'Fourteen', 'Fifteen', 'Sixteen', 'Seventeen', 'Eighteen', 'Nineteen'];
  var ten = ['', '', 'Twenty', 'Thirty', 'Forty', 'Fifty', 'Sixty', 'Seventy', 'Eighty', 'Ninety'];
  function two(x) { return x < 20 ? one[x] : ten[Math.floor(x / 10)] + (x % 10 ? ' ' + one[x % 10] : ''); }
  function say(x) {
    var out = [];
    if (x >= 1e7) { out.push(say(Math.floor(x / 1e7)) + ' Crore'); x %= 1e7; }
    if (x >= 1e5) { out.push(two(Math.floor(x / 1e5)) + ' Lakh'); x %= 1e5; }
    if (x >= 1e3) { out.push(two(Math.floor(x / 1e3)) + ' Thousand'); x %= 1e3; }
    if (x >= 100) { out.push(one[Math.floor(x / 100)] + ' Hundred'); x %= 100; }
    if (x) out.push(two(x));
    return out.join(' ');
  }
  return 'Rupees ' + say(n) + ' only';
}

function isVia_(managedBy) { return /^Via/.test(String(managedBy)); }

/** "Direct-GP" -> "G.P Building". Empty for the old plain "Direct" / "Via". */
function categoryOf_(managedBy) {
  var m = String(managedBy);
  return /-TMC$/.test(m) ? 'TMC Building' : (/-GP$/.test(m) ? 'G.P Building' : '');
}

/** Joins the old two fields: "Direct" + "TMC Building" -> "Direct-TMC". */
function joinManaged_(managedBy, category) {
  var m = String(managedBy || '').trim();
  if (m !== 'Direct' && m !== 'Via') return m;
  if (category === 'TMC Building') return m + '-TMC';
  if (category === 'G.P Building') return m + '-GP';
  return m;
}

/** A warning, not a block: rows that still say plain "Direct" / "Via" must stay saveable. */
function managedRule_() {
  return SpreadsheetApp.newDataValidation().requireValueInList(LISTS.managedBy, true).setAllowInvalid(true).build();
}

/** Version 2.1: renames two headers and turns "Direct" + category into "Direct-TMC" etc. */
function upgradeManaged_(sh) {
  var col = colIndex_('managedBy') + 1;
  if (String(sh.getRange(1, col).getValue()).trim() !== 'Managed By') return;
  var rows = Math.max(sh.getMaxRows() - 1, 1);
  sh.getRange(2, col, rows, 1).clearDataValidations();
  var last = sh.getLastRow();
  if (last > 1) {
    var cat = colIndex_('category') + 1;
    var hasCat = String(sh.getRange(1, cat).getValue()).trim() === 'Property Category';
    var cats = hasCat ? sh.getRange(2, cat, last - 1, 1).getValues() : [];
    var range = sh.getRange(2, col, last - 1, 1);
    range.setValues(range.getValues().map(function (r, i) { return [joinManaged_(r[0], cats[i] ? cats[i][0] : '')]; }));
  }
  sh.getRange(2, col, rows, 1).setDataValidation(managedRule_());
  sh.getRange(1, colIndex_('area') + 1).setValue(INV_COLS[colIndex_('area')][0]);
  // Written last, so an interrupted upgrade runs again
  sh.getRange(1, col).setValue(INV_COLS[col - 1][0]);
}

/** Adds columns introduced by later versions to an older Inventory sheet, without moving existing data. */
function ensureColumns_(sh) {
  var first = colIndex_('category') + 1;
  var need = INV_COLS.length;
  if (sh.getMaxColumns() < need) sh.insertColumnsAfter(sh.getMaxColumns(), need - sh.getMaxColumns());
  for (var col = first; col <= need; col++) {
    var header = INV_COLS[col - 1][0];
    var found = String(sh.getRange(1, col).getValue()).trim();
    if (found === header) continue;
    // Something else was typed there by hand: move it right instead of overwriting it
    if (found) sh.insertColumnBefore(col);
    var rows = Math.max(sh.getMaxRows() - 1, 1);
    sh.getRange(1, col).setValue(header).setFontWeight('bold').setBackground('#ffff00').setFontColor('#111111').setWrap(true);
    var data = sh.getRange(2, col, rows, 1).clearDataValidations();
    var key = INV_COLS[col - 1][1];
    if (key === 'category') data.setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(LISTS.categories, true).setAllowInvalid(false).build());
    if (DATE_KEYS[key]) data.setNumberFormat('dd-mmm-yyyy');
    if (NUM_KEYS[key]) data.setNumberFormat('#,##0');
    if (key === 'priceWords' && sh.getLastRow() > 1) {
      var prices = sh.getRange(2, colIndex_('price') + 1, sh.getLastRow() - 1, 1).getValues();
      sh.getRange(2, col, prices.length, 1).setValues(prices.map(function (r) { return [words_(r[0])]; }));
    }
    sh.setColumnWidth(col, key === 'priceWords' ? 320 : 150);
  }
  upgradeManaged_(sh);
}

function readAll_() {
  var sh = sheet_(SHEETS.INV);
  ensureColumns_(sh);
  var last = sh.getLastRow();
  if (last < 2) return [];
  var vals = sh.getRange(2, 1, last - 1, INV_COLS.length).getValues();
  var now = new Date();
  var out = [];
  for (var i = 0; i < vals.length; i++) {
    var o = { _row: i + 2 };
    for (var j = 0; j < INV_COLS.length; j++) {
      var key = INV_COLS[j][1], v = vals[i][j];
      if (DATE_KEYS[key]) v = (v instanceof Date) ? iso_(v) : '';
      else if (v === null || v === undefined) v = '';
      o[key] = v;
    }
    if (o.sn === '') continue;
    o.negotiable = (o.negotiable === true || o.negotiable === 'Yes');
    o.deleted = (o.deleted === true || o.deleted === 'Yes');
    o.weeksOld = weeksOld_(o, now);
    o.managedBy = joinManaged_(o.managedBy, o.category);
    o.category = categoryOf_(o.managedBy) || o.category;
    o.agentPhone = String(o.agentPhone);
    out.push(o);
  }
  return out;
}

function safe_(v) {
  return (typeof v === 'string' && /^[=+\-@]/.test(v)) ? "'" + v : v;
}

function toRow_(o) {
  return INV_COLS.map(function (c) {
    var k = c[1], v = o[k];
    if (k === 'priceWords') return words_(o.price);
    if (v === undefined || v === null) return '';
    if (k === 'agentPhone') return v ? "'" + v : '';
    if (DATE_KEYS[k]) return v ? parseDate_(v) : '';
    if (k === 'negotiable') return v ? 'Yes' : 'No';
    if (k === 'deleted') return v ? 'Yes' : '';
    return safe_(v);
  });
}

function view_(o, role) {
  var c = {};
  for (var k in o) if (k !== '_row') c[k] = o[k];
  if (role !== 'admin') ADMIN_ONLY.forEach(function (key) { delete c[key]; });
  return c;
}

// ---------------------------------------------------------------------------
//  Settings & audit
// ---------------------------------------------------------------------------

function getSettings_() {
  var s = {}, k;
  for (k in SETTING_DEFAULTS) s[k] = SETTING_DEFAULTS[k];
  var sh = ss_().getSheetByName(SHEETS.SET);
  if (sh && sh.getLastRow() > 1) {
    sh.getRange(2, 1, sh.getLastRow() - 1, 2).getValues().forEach(function (r) {
      if (r[0] && SETTING_DEFAULTS.hasOwnProperty(r[0])) s[r[0]] = String(r[1]);
    });
  }
  return s;
}

function saveSettings_(user, req) {
  requireAdmin_(user);
  var incoming = req.settings || {};
  var sh = sheet_(SHEETS.SET);
  var current = getSettings_();
  for (var k in SETTING_DEFAULTS) if (incoming.hasOwnProperty(k)) current[k] = String(incoming[k]).slice(0, 300);
  var staleWeeks = Number(current.staleWeeks);
  current.staleWeeks = String(isFinite(staleWeeks) && staleWeeks >= 1 ? Math.round(staleWeeks) : 4);
  var renewDays = Number(current.renewDays);
  current.renewDays = String(isFinite(renewDays) && renewDays >= 1 ? Math.round(renewDays) : 60);
  current.showBuilding = current.showBuilding === 'No' ? 'No' : 'Yes';

  var rows = Object.keys(SETTING_DEFAULTS).map(function (key) { return [key, safe_(current[key])]; });
  sh.getRange(2, 1, Math.max(sh.getMaxRows() - 1, 1), 2).clearContent();
  sh.getRange(2, 1, rows.length, 2).setValues(rows);
  log_(user, 'SETTINGS', '', 'Updated settings', null);
  return { ok: true, settings: current };
}

function log_(user, action, sn, summary, changes) {
  sheet_(SHEETS.LOG).appendRow([new Date(), user.username, action, sn, summary, changes ? JSON.stringify(changes) : '']);
}

function readAudit_(role, username) {
  var sh = sheet_(SHEETS.LOG);
  var last = sh.getLastRow();
  if (last < 2) return [];
  var from = Math.max(2, last - AUDIT_MAX_ROWS + 1);
  var vals = sh.getRange(from, 1, last - from + 1, 6).getValues();
  var cutoff = Date.now() - AUDIT_DAYS * 86400000;
  var out = [];
  vals.forEach(function (r) {
    if (!(r[0] instanceof Date) || r[0].getTime() < cutoff) return;
    if (role !== 'admin' && r[2] === 'ENQ' && String(r[1]) !== username) return;
    var e = { ts: iso_(r[0]), user: r[1], action: r[2], sn: r[3], summary: r[4] };
    if (role === 'admin' && r[5]) e.changes = r[5];
    out.push(e);
  });
  return out;
}

// ---------------------------------------------------------------------------
//  Bootstrap (one call loads everything the UI needs)
// ---------------------------------------------------------------------------

function bootstrap_(user) {
  var all = readAll_();
  var listings = all
    .filter(function (o) { return user.role === 'admin' || !o.deleted; })
    .map(function (o) { return view_(o, user.role); });
  return {
    ok: true,
    user: user,
    tenant: { teid: TENANT.teid, name: TENANT.name },
    subscription: subscription_(TENANT),
    serverTime: iso_(new Date()),
    listings: listings,
    audit: readAudit_(user.role, user.username),
    enquiries: readEnquiries_().filter(function (q) { return !q.deleted && canSee_(user, q); }).map(strip_),
    team: user.role === 'admin' ? userRows_().map(function (u) { return u.username; }) : [user.username],
    settings: getSettings_(),
    lists: LISTS
  };
}

// ---------------------------------------------------------------------------
//  Save (add + edit)
// ---------------------------------------------------------------------------

function clean_(item) {
  var c = {};
  EDITABLE.forEach(function (k) {
    if (!item.hasOwnProperty(k)) return;
    var v = item[k];
    if (k === 'negotiable') { c[k] = (v === true || v === 'Yes'); return; }
    if (NUM_KEYS[k]) {
      if (v === '' || v === null) { c[k] = ''; return; }
      var n = Number(String(v).replace(/,/g, ''));
      if (!isFinite(n) || n < 0) fail_('INVALID', 'Invalid number for ' + k + '.');
      c[k] = n;
      return;
    }
    c[k] = (v === null || v === undefined) ? '' : String(v).trim().slice(0, 500);
  });
  return c;
}

function validate_(m) {
  function need(cond, msg) { if (!cond) fail_('INVALID', msg); }
  need(m.building, 'Building name is required.');
  need(m.locality, 'Locality is required (shown to customers).');
  need(LISTS.types.indexOf(m.type) > -1, 'Choose a property type.');
  need(LISTS.txns.indexOf(m.txn) > -1, 'Choose Rent or Sale.');
  need(LISTS.statuses.indexOf(m.status) > -1, 'Choose a valid status.');
  need(m.price !== '' && m.price > 0, 'Price is required.');
  need(LISTS.managedBy.indexOf(m.managedBy) > -1, 'Choose Direct-TMC, Direct-GP, Via-TMC or Via-GP.');
  if (m.type === 'Flat') need(m.flatNo, 'Flat number is required for flats.');
  if (isVia_(m.managedBy)) {
    need(m.agent, 'Agent name is required when managed Via an agent.');
    need(last10_(m.agentPhone).length === 10, 'Enter the agent\'s number (at least 10 digits).');
  }
  if (m.depositTerm) need(LISTS.terms.indexOf(m.depositTerm) > -1, 'Choose Final or Negotiable for the deposit.');
  if (m.status === 'Sold') need(m.txn === 'Sale', 'Only a Sale listing can be marked Sold.');
  if (m.status === 'Rented') need(m.txn === 'Rent', 'Only a Rent listing can be marked Rented.');
  if (m.furnishing) need(LISTS.furnishing.indexOf(m.furnishing) > -1, 'Invalid furnishing.');
}

function autoTitle_(m) {
  var parts = [];
  if (m.type === 'Flat' && m.config) parts.push(m.config);
  parts.push(m.type);
  parts.push(m.txn === 'Rent' ? 'for Rent' : 'for Sale');
  return parts.join(' ') + ' in ' + (m.building || m.locality) + (m.building && m.locality ? ', ' + m.locality : '');
}

function norm_(v) { return String(v === undefined || v === null ? '' : v).trim().toLowerCase(); }

function findDuplicate_(all, m, ignoreSn) {
  if (m.type !== 'Flat' || !m.flatNo) return null;
  for (var i = 0; i < all.length; i++) {
    var o = all[i];
    if (o.deleted || o.sn === ignoreSn) continue;
    if (o.status !== 'Available' && o.status !== 'On Hold') continue;
    if (norm_(o.building) === norm_(m.building) && norm_(o.flatNo) === norm_(m.flatNo) &&
        o.txn === m.txn && o.type === m.type) return o;
  }
  return null;
}

function save_(user, req) {
  var item = req.item || {};
  var now = new Date();
  var all = readAll_();
  var isNew = !item.sn;
  var existing = null;

  if (!isNew) {
    for (var i = 0; i < all.length; i++) if (String(all[i].sn) === String(item.sn)) { existing = all[i]; break; }
    if (!existing) fail_('NOT_FOUND', 'Listing #' + item.sn + ' no longer exists.');
    if (existing.deleted) fail_('DELETED', 'Listing #' + item.sn + ' is deleted. Restore it first.');
  }

  if (isNew) checkListingLimit_(all);
  var incoming = clean_(item);
  if (user.role !== 'admin') ADMIN_ONLY.forEach(function (k) { delete incoming[k]; });

  var m = {};
  if (existing) for (var key in existing) m[key] = existing[key];
  else m = { status: 'Available', negotiable: false, address: '', ownerName: '', ownerPhone: '', commission: '' };
  for (var k in incoming) m[k] = incoming[k];

  validate_(m);
  m.category = categoryOf_(m.managedBy);
  if (!isVia_(m.managedBy)) { m.agent = ''; m.agentPhone = ''; }
  if (m.txn !== 'Rent') { m.deposit = ''; m.depositTerm = ''; }
  else if (m.deposit === '' || m.deposit === undefined) m.depositTerm = '';
  if (!m.title) m.title = autoTitle_(m);

  if (!req.force) {
    var dup = findDuplicate_(all, m, existing ? existing.sn : null);
    if (dup) fail_('DUPLICATE', 'Flat ' + dup.flatNo + ' in ' + dup.building + ' is already listed for ' +
      dup.txn.toLowerCase() + ' (#' + dup.sn + ').');
  }

  // Dates
  if (!m.listed) m.listed = iso_(now);
  else if (/^\d{4}-\d{2}-\d{2}$/.test(m.listed)) m.listed = iso_(parseDate_(m.listed));

  var wasClosed = existing && isClosed_(existing.status);
  var nowClosed = isClosed_(m.status);
  var closedChanged = false;
  if (nowClosed) {
    var userClosed = incoming.closed;
    if (userClosed && /^\d{4}-\d{2}-\d{2}$/.test(userClosed)) m.closed = iso_(parseDate_(userClosed));
    else if (!wasClosed || !m.closed) m.closed = iso_(now);
    closedChanged = !wasClosed;
  } else {
    m.closed = '';
  }
  if (m.status !== 'Rented') m.agreementEnd = '';
  else if (/^\d{4}-\d{2}-\d{2}$/.test(m.agreementEnd)) m.agreementEnd = iso_(parseDate_(m.agreementEnd));
  if (!nowClosed) m.commReceived = '';
  m.updated = iso_(now);
  m.deleted = false;
  m.deletedOn = '';
  m.weeksOld = weeksOld_(m, now);

  var sh = sheet_(SHEETS.INV);

  if (isNew) {
    var max = 0;
    all.forEach(function (o) { var n = Number(o.sn); if (n > max) max = n; });
    m.sn = max + 1;
    var row = toRow_(m);
    sh.appendRow(row);
    var newRow = sh.getLastRow();
    formatRow_(sh, newRow);
    log_(user, 'ADD', m.sn, 'Added ' + m.title, null);
    return { ok: true, item: view_(m, user.role), created: true };
  }

  // Diff
  var changes = {}, names = [];
  EDITABLE.forEach(function (key) {
    if (key === 'closed') return;
    var a = existing[key], b = m[key];
    if (key === 'listed' || key === 'agreementEnd') { a = String(a || '').slice(0, 10); b = String(b || '').slice(0, 10); }
    if (key === 'negotiable') { a = !!a; b = !!b; }
    if (norm_(a) !== norm_(b)) {
      changes[key] = [existing[key], m[key]];
      names.push(key);
    }
  });
  if (!names.length) return { ok: true, item: view_(existing, user.role), unchanged: true };

  m.sn = existing.sn;
  sh.getRange(existing._row, 1, 1, INV_COLS.length).setValues([toRow_(m)]);
  formatRow_(sh, existing._row);

  var visibleNames = names.map(function (n) { return n; }).join(', ');
  if (closedChanged) {
    log_(user, 'CLOSE', m.sn, 'Marked ' + m.status + ' — ' + m.title, changes);
  } else if (names.indexOf('status') > -1 && wasClosed && !nowClosed) {
    log_(user, 'EDIT', m.sn, 'Re-opened (' + m.status + ') — ' + m.title, changes);
  } else {
    log_(user, 'EDIT', m.sn, 'Edited ' + visibleNames + ' — ' + m.title, changes);
  }
  return { ok: true, item: view_(m, user.role) };
}

function remove_(user, req, doDelete) {
  requireAdmin_(user);
  var sn = String(req.sn);
  var all = readAll_();
  var target = null;
  for (var i = 0; i < all.length; i++) if (String(all[i].sn) === sn) { target = all[i]; break; }
  if (!target) fail_('NOT_FOUND', 'Listing #' + sn + ' not found.');
  if (!doDelete && target.deleted) checkListingLimit_(all);

  var now = new Date();
  var sh = sheet_(SHEETS.INV);
  target.deleted = doDelete;
  target.deletedOn = doDelete ? iso_(now) : '';
  target.updated = iso_(now);
  sh.getRange(target._row, 1, 1, INV_COLS.length).setValues([toRow_(target)]);
  formatRow_(sh, target._row);
  log_(user, doDelete ? 'DELETE' : 'RESTORE', target.sn, (doDelete ? 'Deleted ' : 'Restored ') + target.title, null);
  return { ok: true, item: view_(target, user.role) };
}

// ---------------------------------------------------------------------------
//  Enquiries (staff only ever receive the ones they added or were assigned)
// ---------------------------------------------------------------------------

function enquirySheet_() {
  var ss = ss_();
  var sh = ss.getSheetByName(SHEETS.ENQ);
  if (sh) return sh;
  sh = ss.insertSheet(SHEETS.ENQ);
  var headers = ENQ_COLS.map(function (c) { return c[0]; });
  sh.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight('bold').setBackground('#ffff00').setFontColor('#111111');
  sh.setFrozenRows(1);
  return sh;
}

function readEnquiries_() {
  var sh = enquirySheet_();
  var last = sh.getLastRow();
  if (last < 2) return [];
  return sh.getRange(2, 1, last - 1, ENQ_COLS.length).getValues().map(function (r, i) {
    var o = { _row: i + 2 };
    ENQ_COLS.forEach(function (c, j) {
      var v = r[j];
      o[c[1]] = v instanceof Date ? iso_(v) : (v === null || v === undefined ? '' : v);
    });
    o.phone = String(o.phone);
    o.deleted = o.deleted === 'Yes';
    return o;
  }).filter(function (o) { return o.id !== ''; });
}

function enquiryRow_(o) {
  return ENQ_COLS.map(function (c) {
    var k = c[1], v = o[k];
    if (v === undefined || v === null || v === '') return '';
    if (k === 'created' || k === 'updated' || k === 'nextDate') return parseDate_(v);
    if (k === 'deleted') return v ? 'Yes' : '';
    if (k === 'phone') return "'" + v;
    return safe_(v);
  });
}

function canSee_(user, q) {
  return user.role === 'admin' || String(q.createdBy) === user.username || String(q.assignedTo) === user.username;
}

function strip_(o) {
  var c = {};
  for (var k in o) if (k !== '_row') c[k] = o[k];
  return c;
}

function last10_(p) { return String(p || '').replace(/\D/g, '').slice(-10); }

function saveEnquiry_(user, req) {
  var item = req.item || {};
  var all = readEnquiries_();
  var existing = null;
  if (item.id) {
    all.forEach(function (q) { if (String(q.id) === String(item.id) && !q.deleted) existing = q; });
    if (!existing || !canSee_(user, existing)) fail_('NOT_FOUND', 'That enquiry is no longer available to you.');
  }

  var m = {};
  if (existing) for (var key in existing) m[key] = existing[key];
  else m = { status: 'New', createdBy: user.username, assignedTo: user.username };
  ['name', 'phone', 'txn', 'type', 'category', 'config', 'locality', 'budget', 'source', 'sourceName', 'status', 'nextType', 'nextDate', 'notes'].forEach(function (k) {
    if (item.hasOwnProperty(k)) m[k] = String(item[k] === null ? '' : item[k]).trim().slice(0, 500);
  });
  if (user.role === 'admin' && item.assignedTo) {
    if (!findUser_(item.assignedTo)) fail_('INVALID', 'That team member does not exist.');
    m.assignedTo = String(item.assignedTo).toLowerCase();
  }

  function need(cond, msg) { if (!cond) fail_('INVALID', msg); }
  function oneOf(v, list, msg) { need(!v || list.indexOf(v) > -1, msg); }
  need(m.name, 'Customer name is required.');
  need(last10_(m.phone).length === 10, 'Enter a phone number with at least 10 digits.');
  need(LISTS.txns.indexOf(m.txn) > -1, 'Choose Rent or Sale.');
  need(LISTS.enqStatuses.indexOf(m.status) > -1, 'Choose a valid status.');
  oneOf(m.type, LISTS.types, 'Invalid property type.');
  oneOf(m.category, LISTS.categories, 'Invalid category.');
  oneOf(m.source, LISTS.sources, 'Invalid source.');
  oneOf(m.nextType, LISTS.nextTypes, 'Invalid next action.');
  if (m.budget !== '' && m.budget !== undefined) {
    var budget = Number(String(m.budget).replace(/,/g, ''));
    need(isFinite(budget) && budget >= 0, 'Budget must be a number.');
    m.budget = budget || '';
  }
  if (m.status === 'Won' || m.status === 'Lost') { m.nextDate = ''; m.nextType = ''; }

  if (!req.force) {
    all.forEach(function (q) {
      if (q.deleted || String(q.id) === String(m.id) || q.status === 'Won' || q.status === 'Lost') return;
      if (last10_(q.phone) !== last10_(m.phone)) return;
      fail_('DUPLICATE', canSee_(user, q)
        ? 'This number already has an open enquiry: ' + q.name + '.'
        : 'This number already has an open enquiry with another team member.');
    });
  }

  var now = iso_(new Date());
  m.updated = now;
  var sh = enquirySheet_();
  if (!existing) {
    var max = 0;
    all.forEach(function (q) { if (Number(q.id) > max) max = Number(q.id); });
    m.id = max + 1;
    m.created = now;
    sh.appendRow(enquiryRow_(m));
    log_(user, 'ENQ', '', 'New enquiry: ' + m.name, null);
  } else {
    sh.getRange(existing._row, 1, 1, ENQ_COLS.length).setValues([enquiryRow_(m)]);
    log_(user, 'ENQ', '', 'Updated enquiry: ' + m.name + ' (' + m.status + ')', null);
  }
  return { ok: true, item: strip_(m) };
}

function removeEnquiry_(user, req) {
  requireAdmin_(user);
  var target = null;
  readEnquiries_().forEach(function (q) { if (String(q.id) === String(req.id)) target = q; });
  if (!target) fail_('NOT_FOUND', 'Enquiry not found.');
  target.deleted = true;
  target.updated = iso_(new Date());
  enquirySheet_().getRange(target._row, 1, 1, ENQ_COLS.length).setValues([enquiryRow_(target)]);
  log_(user, 'ENQ', '', 'Deleted enquiry: ' + target.name, null);
  return { ok: true };
}

// ---------------------------------------------------------------------------
//  Owner confirmation and rent agreements
// ---------------------------------------------------------------------------

function findListing_(all, sn) {
  for (var i = 0; i < all.length; i++) if (String(all[i].sn) === String(sn) && !all[i].deleted) return all[i];
  fail_('NOT_FOUND', 'Listing #' + sn + ' not found.');
}

function writeListing_(o) {
  var sh = sheet_(SHEETS.INV);
  sh.getRange(o._row, 1, 1, INV_COLS.length).setValues([toRow_(o)]);
  formatRow_(sh, o._row);
}

function confirm_(user, req) {
  var o = findListing_(readAll_(), req.sn);
  o.confirmed = iso_(new Date());
  writeListing_(o);
  log_(user, 'CONFIRM', o.sn, 'Confirmed still available: ' + o.title, null);
  return { ok: true };
}

function agreement_(user, req) {
  var o = findListing_(readAll_(), req.sn);
  if (o.status !== 'Rented') fail_('INVALID', 'Only a rented listing has an agreement.');
  if (!/^\d{4}-\d{2}-\d{2}$/.test(String(req.end))) fail_('INVALID', 'Choose the new agreement end date.');
  o.agreementEnd = iso_(parseDate_(req.end));
  o.updated = iso_(new Date());
  writeListing_(o);
  log_(user, 'EDIT', o.sn, 'Agreement renewed to ' + req.end + ': ' + o.title, null);
  return { ok: true };
}

function checkListingLimit_(all) {
  if (!TENANT.maxListings) return;
  var n = all.filter(function (o) { return !o.deleted; }).length;
  if (n >= TENANT.maxListings) fail_('LIMIT', 'Your plan allows ' + TENANT.maxListings + ' listings. Delete old ones or upgrade the plan.');
}

/** Puts a rented property back on the market as a new listing; the old deal stays on record. */
function relist_(user, req) {
  var all = readAll_();
  var old = findListing_(all, req.sn);
  if (old.status !== 'Rented' || !old.agreementEnd) fail_('INVALID', 'This listing has no agreement waiting.');
  var now = iso_(new Date());
  checkListingLimit_(all);
  var m = {};
  for (var k in old) m[k] = old[k];
  var max = 0;
  all.forEach(function (o) { if (Number(o.sn) > max) max = Number(o.sn); });
  m.sn = max + 1;
  m.status = 'Available';
  m.listed = m.updated = m.confirmed = now;
  m.closed = m.agreementEnd = m.commReceived = '';
  m.weeksOld = 0;
  var sh = sheet_(SHEETS.INV);
  sh.appendRow(toRow_(m));
  formatRow_(sh, sh.getLastRow());
  old.agreementEnd = '';
  writeListing_(old);
  log_(user, 'ADD', m.sn, 'Listed again after rent: ' + m.title, null);
  return { ok: true };
}

// ---------------------------------------------------------------------------
//  Sheet setup & maintenance (run from the editor or the "Inventory Manager" menu)
// ---------------------------------------------------------------------------

/** Builds the tabs of a new tenant spreadsheet. opt: { admin, password, settings } */
function setupTenantSheets_(ss, opt) {
  ss.setSpreadsheetTimeZone(TZ);

  // Inventory
  var inv = ss.getSheetByName(SHEETS.INV) || ss.insertSheet(SHEETS.INV);
  if (inv.getLastRow() > 0) ensureColumns_(inv);
  else if (inv.getMaxColumns() < INV_COLS.length) inv.insertColumnsAfter(inv.getMaxColumns(), INV_COLS.length - inv.getMaxColumns());
  var headers = INV_COLS.map(function (c) { return c[0]; });
  inv.getRange(1, 1, 1, headers.length).setValues([headers])
    .setFontWeight('bold').setBackground('#ffff00').setFontColor('#111111').setWrap(true).setVerticalAlignment('middle');
  inv.setFrozenRows(1);
  inv.setFrozenColumns(3);
  var rows = 2000;
  function dv(key, list) {
    var rule = SpreadsheetApp.newDataValidation().requireValueInList(list, true).setAllowInvalid(false).build();
    inv.getRange(2, colIndex_(key) + 1, rows, 1).setDataValidation(rule);
  }
  dv('category', LISTS.categories); dv('depositTerm', LISTS.terms); dv('type', LISTS.types); dv('txn', LISTS.txns); dv('status', LISTS.statuses);
  inv.getRange(2, colIndex_('managedBy') + 1, rows, 1).setDataValidation(managedRule_()); dv('furnishing', LISTS.furnishing);
  dv('negotiable', ['Yes', 'No']); dv('deleted', ['Yes']);
  ['area', 'builtup', 'price', 'deposit', 'commission', 'commReceived'].forEach(function (k) {
    inv.getRange(2, colIndex_(k) + 1, rows, 1).setNumberFormat('#,##0');
  });
  ['listed', 'updated', 'closed', 'deletedOn', 'agreementEnd', 'confirmed'].forEach(function (k) {
    inv.getRange(2, colIndex_(k) + 1, rows, 1).setNumberFormat('dd-mmm-yyyy');
  });
  inv.setColumnWidths(1, 1, 50);
  inv.setColumnWidth(colIndex_('title') + 1, 260);
  inv.setColumnWidth(colIndex_('notes') + 1, 220);
  var protect = inv.getRange(2, colIndex_('updated') + 1, rows, 1);
  protect.setBackground('#f3f3f3');
  inv.getRange(2, colIndex_('weeksOld') + 1, rows, 1).setBackground('#f3f3f3');

  var prev = TENANT_SS;
  TENANT_SS = ss;
  enquirySheet_();
  TENANT_SS = prev;

  // AuditLog
  var log = ss.getSheetByName(SHEETS.LOG) || ss.insertSheet(SHEETS.LOG);
  if (log.getLastRow() < 1) {
    log.getRange(1, 1, 1, 6).setValues([['Timestamp', 'User', 'Action', 'S/N', 'Summary', 'Changes (old → new)']])
      .setFontWeight('bold').setBackground('#ffff00');
    log.setFrozenRows(1);
    log.getRange('A2:A').setNumberFormat('dd-mmm-yyyy hh:mm');
    log.setColumnWidth(5, 380); log.setColumnWidth(6, 380);
  }

  // Users
  var users = ss.getSheetByName(SHEETS.USERS) || ss.insertSheet(SHEETS.USERS);
  if (users.getLastRow() < 1) {
    users.getRange(1, 1, 1, 5).setValues([['Username', 'Role (admin / staff)', 'Salt', 'Hash', '']])
      .setFontWeight('bold').setBackground('#ffff00');
    users.setFrozenRows(1);
    var salt = Utilities.getUuid();
    users.appendRow([opt.admin, 'admin', salt, hash_(salt, opt.password), '']);
  }

  // Settings
  var set = ss.getSheetByName(SHEETS.SET) || ss.insertSheet(SHEETS.SET);
  if (set.getLastRow() < 1) {
    set.getRange(1, 1, 1, 2).setValues([['Key', 'Value']]).setFontWeight('bold').setBackground('#ffff00');
    var defaults = Object.keys(SETTING_DEFAULTS).map(function (k) { return [k, safe_(opt.settings[k] || SETTING_DEFAULTS[k])]; });
    set.getRange(2, 1, defaults.length, 2).setValues(defaults);
    set.setColumnWidth(1, 160); set.setColumnWidth(2, 420);
  }

  var blank = ss.getSheetByName('Sheet1');
  if (blank && blank.getLastRow() === 0 && ss.getSheets().length > 1) ss.deleteSheet(blank);
}

function refreshTenantWeeks_() {
  var sh = sheet_(SHEETS.INV);
  var last = sh.getLastRow();
  if (last < 2) return;
  var all = readAll_();
  var col = colIndex_('weeksOld') + 1;
  var out = [];
  var byRow = {};
  all.forEach(function (o) { byRow[o._row] = o.weeksOld; });
  for (var r = 2; r <= last; r++) out.push([byRow[r] === undefined ? '' : byRow[r]]);
  sh.getRange(2, col, out.length, 1).setValues(out);
}

function formatRow_(sh, row) {
  sh.getRange(row, colIndex_('price') + 1).setNumberFormat('#,##0');
  sh.getRange(row, colIndex_('deposit') + 1).setNumberFormat('#,##0');
  sh.getRange(row, colIndex_('commission') + 1).setNumberFormat('#,##0');
  sh.getRange(row, colIndex_('commReceived') + 1).setNumberFormat('#,##0');
  ['listed', 'updated', 'closed', 'deletedOn', 'agreementEnd', 'confirmed'].forEach(function (k) {
    sh.getRange(row, colIndex_(k) + 1).setNumberFormat('dd-mmm-yyyy');
  });
}
