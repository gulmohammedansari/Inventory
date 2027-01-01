/**
 * ============================================================================
 *  PLATFORM  —  tenants, packages, subscriptions and billing
 * ----------------------------------------------------------------------------
 *  Lives next to Code.gs in ONE Apps Script project, bound to the MASTER
 *  Google Sheet. Run setupPlatform() once. Each tenant gets a separate Google
 *  Sheet, owned by the same Google account. Never share the master sheet or a
 *  tenant sheet with a tenant: anyone who can edit the master can edit the code.
 * ============================================================================
 */

var P_SHEETS = { TEN: 'Tenants', PKG: 'Packages', INV: 'Invoices', ADM: 'PlatformAdmins', SET: 'PlatformSettings', LOG: 'PlatformLog' };

var TEN_COLS = ['teid', 'name', 'contact', 'phone', 'email', 'address', 'gstin', 'sheetId', 'kind', 'tier',
  'maxUsers', 'maxListings', 'activatedOn', 'expiresOn', 'graceUntil', 'billedOn', 'suspended', 'notes', 'createdOn'];
var PKG_COLS = ['code', 'name', 'maxUsers', 'maxListings', 'monthlyPrice'];
var INVC_COLS = ['invoiceNo', 'teid', 'billedOn', 'tenantName', 'tenantAddress', 'tenantGstin', 'description', 'periodFrom', 'periodTo',
  'amount', 'taxRate', 'tax', 'total', 'status', 'paidOn', 'payMode', 'createdOn'];
var P_DATE_KEYS = { activatedOn: 1, expiresOn: 1, graceUntil: 1, billedOn: 1, createdOn: 1, periodFrom: 1, periodTo: 1, paidOn: 1 };
var P_NUM_KEYS = { maxUsers: 1, maxListings: 1, monthlyPrice: 1, amount: 1, taxRate: 1, tax: 1, total: 1 };

// Placeholder limits and no prices: set your own in the admin panel. 0 means unlimited.
var DEFAULT_PACKAGES = [['BASIC', 'Basic', 3, 300, 0], ['STANDARD', 'Standard', 8, 1500, 0], ['PREMIUM', 'Premium', 0, 0, 0]];

var P_SETTING_DEFAULTS = {
  sellerName: '', sellerAddress: '', sellerGstin: '', sellerPhone: '', sellerEmail: '', bankDetails: '',
  invoicePrefix: 'INV', taxRate: '18', sacCode: '', demoDays: '7', graceDays: '7', invoiceNote: ''
};

// ---------------------------------------------------------------------------
//  Master sheet access and small helpers
// ---------------------------------------------------------------------------

function master_() {
  var id = PropertiesService.getScriptProperties().getProperty('MASTER_ID');
  if (!id) fail_('SETUP', 'The platform is not set up. Run setupPlatform() from the Apps Script editor.');
  return SpreadsheetApp.openById(id);
}

function pSheet_(name) {
  var sh = master_().getSheetByName(name);
  if (!sh) fail_('SETUP', 'Master sheet "' + name + '" is missing. Run setupPlatform() again.');
  return sh;
}

function today_() { return Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd'); }

/** Calendar arithmetic on yyyy-MM-dd text, free of time-zone shifts. */
function addDays_(day, n) {
  var p = day.split('-');
  return new Date(Date.UTC(+p[0], +p[1] - 1, +p[2] + n)).toISOString().slice(0, 10);
}

/** Same day n months later; 31 Jan + 1 month is the end of February. */
function addMonths_(day, n) {
  var p = day.split('-');
  var lastDay = new Date(Date.UTC(+p[0], +p[1] - 1 + n + 1, 0)).getUTCDate();
  return new Date(Date.UTC(+p[0], +p[1] - 1 + n, Math.min(+p[2], lastDay))).toISOString().slice(0, 10);
}

function isDay_(v) { return /^\d{4}-\d{2}-\d{2}$/.test(String(v)) && addDays_(String(v), 0) === String(v); }

function readTable_(name, cols) {
  var sh = pSheet_(name);
  var last = sh.getLastRow();
  if (last < 2) return [];
  return sh.getRange(2, 1, last - 1, cols.length).getValues().map(function (r, i) {
    var o = { _row: i + 2 };
    cols.forEach(function (k, j) {
      var v = r[j];
      if (v instanceof Date) v = Utilities.formatDate(v, TZ, 'yyyy-MM-dd');
      if (v === null || v === undefined) v = '';
      o[k] = P_NUM_KEYS[k] ? Number(v || 0) : String(v);
    });
    return o;
  }).filter(function (o) { return o[cols[0]] !== '' && o[cols[0]] !== '0'; });
}

function rowOf_(o, cols) {
  return cols.map(function (k) {
    var v = o[k];
    if (v === undefined || v === null || v === '') return '';
    if (P_NUM_KEYS[k]) return Number(v);
    // A leading apostrophe keeps dates, phone numbers and IDs as text
    return "'" + v;
  });
}

function writeRow_(name, cols, o) {
  var sh = pSheet_(name);
  if (o._row) sh.getRange(o._row, 1, 1, cols.length).setValues([rowOf_(o, cols)]);
  else sh.appendRow(rowOf_(o, cols));
}

function pSettings_() {
  var s = {}, k;
  for (k in P_SETTING_DEFAULTS) s[k] = P_SETTING_DEFAULTS[k];
  var sh = pSheet_(P_SHEETS.SET);
  if (sh.getLastRow() > 1) {
    sh.getRange(2, 1, sh.getLastRow() - 1, 2).getValues().forEach(function (r) {
      if (P_SETTING_DEFAULTS.hasOwnProperty(r[0])) s[r[0]] = String(r[1]);
    });
  }
  return s;
}

function pLog_(admin, teid, summary) {
  pSheet_(P_SHEETS.LOG).appendRow([new Date(), admin, teid, safe_(summary)]);
}

// ---------------------------------------------------------------------------
//  Tenants and subscription state
// ---------------------------------------------------------------------------

function tenants_() { return readTable_(P_SHEETS.TEN, TEN_COLS); }

function cleanTeid_(v) { return String(v || '').trim().toUpperCase(); }

/** Cached for a minute; every admin change clears the entry, so changes apply at once. */
function tenant_(teid) {
  teid = cleanTeid_(teid);
  if (!teid) return null;
  var cache = CacheService.getScriptCache();
  var hit = cache.get('ten_' + teid);
  if (hit) return JSON.parse(hit);
  var all = tenants_();
  for (var i = 0; i < all.length; i++) {
    if (all[i].teid === teid) { cache.put('ten_' + teid, JSON.stringify(all[i]), 60); return all[i]; }
  }
  return null;
}

/**
 * Demo / Active / Grace can sign in. Everything else is blocked.
 * expiresOn and graceUntil are the last day of access, inclusive.
 */
function subscription_(t, today) {
  today = today || today_();
  var state;
  if (t.suspended === 'Yes') state = 'Suspended';
  else if (!t.activatedOn || !t.expiresOn) state = 'Not activated';
  else if (today < t.activatedOn) state = 'Scheduled';
  else if (today <= t.expiresOn) state = t.kind === 'Demo' ? 'Demo' : 'Active';
  else if (t.graceUntil && today <= t.graceUntil) state = 'Grace';
  else state = 'Expired';
  var allowed = state === 'Demo' || state === 'Active' || state === 'Grace';
  var end = state === 'Grace' ? t.graceUntil : t.expiresOn;
  var daysLeft = '';
  if (allowed) daysLeft = Math.round((Date.parse(end) - Date.parse(today)) / 86400000);
  return { state: state, allowed: allowed, endsOn: end || '', daysLeft: daysLeft, startsOn: t.activatedOn || '' };
}

/** Points every sheet helper at this tenant's own spreadsheet for the rest of the request. */
function useTenant_(t) {
  TENANT = t;
  TENANT_SS = SpreadsheetApp.openById(t.sheetId);
}

function assertSubscribed_(t) {
  var sub = subscription_(t);
  if (sub.allowed) return sub;
  var s = pSettings_();
  var who = [s.sellerName, s.sellerPhone].filter(String).join(', ');
  var why = sub.state === 'Scheduled' ? 'Your subscription starts on ' + sub.startsOn + '.'
    : sub.state === 'Suspended' ? 'This account is suspended.'
    : sub.state === 'Not activated' ? 'This account is not activated yet.'
    : 'Your subscription has ended.';
  fail_('SUBSCRIPTION', why + ' Please contact ' + (who || 'your service provider') + '.');
}

// ---------------------------------------------------------------------------
//  Platform admin sign-in
// ---------------------------------------------------------------------------

function adminRows_() {
  var sh = pSheet_(P_SHEETS.ADM);
  var last = sh.getLastRow();
  if (last < 2) return [];
  return sh.getRange(2, 1, last - 1, 3).getValues().map(function (r, i) {
    return { row: i + 2, username: String(r[0]).trim().toLowerCase(), salt: String(r[1]), hash: String(r[2]) };
  }).filter(function (a) { return a.username; });
}

function findAdmin_(name) {
  name = String(name || '').trim().toLowerCase();
  return adminRows_().filter(function (a) { return a.username === name; })[0] || null;
}

function adminLogin_(req) {
  var username = String(req.username || '').trim().toLowerCase();
  var cache = CacheService.getScriptCache();
  var failKey = 'pfail_' + username;
  var fails = Number(cache.get(failKey) || 0);
  if (fails >= MAX_FAILED_LOGINS) fail_('LOCKED', 'Too many attempts. Try again in 10 minutes.');
  var a = findAdmin_(username);
  if (a && a.hash && hash_(a.salt, String(req.password || '')) === a.hash) {
    cache.remove(failKey);
    return { ok: true, token: adminSession_(a), user: a.username };
  }
  cache.put(failKey, String(fails + 1), LOCKOUT_SECONDS);
  fail_('LOGIN', 'Wrong username or password.');
}

function adminSession_(a) {
  var token = Utilities.getUuid() + Utilities.getUuid().replace(/-/g, '');
  CacheService.getScriptCache().put('ptok_' + token, JSON.stringify({ username: a.username, v: a.hash.slice(0, 16) }), SESSION_SECONDS);
  return token;
}

/** Tenant tokens are stored under another prefix, so they can never open the admin panel. */
function adminAuth_(token) {
  var raw = token && CacheService.getScriptCache().get('ptok_' + token);
  if (!raw) fail_('AUTH', 'Please sign in again.');
  var s = JSON.parse(raw);
  var a = findAdmin_(s.username);
  if (!a || a.hash.slice(0, 16) !== s.v) fail_('AUTH', 'Your sign-in is no longer valid.');
  return a;
}

// ---------------------------------------------------------------------------
//  Admin panel API (action names start with "p.")
// ---------------------------------------------------------------------------

function platformRoute_(req) {
  if (req.action === 'p.login') return adminLogin_(req);
  var admin = adminAuth_(req.token);
  var run = {
    'p.bootstrap': function () { return pBootstrap_(admin); },
    'p.logout': function () { CacheService.getScriptCache().remove('ptok_' + req.token); return { ok: true }; },
    'p.tenant': function () { return pTenantDetail_(req); },
    'p.onboard': function () { return pOnboard_(admin, req); },
    'p.update': function () { return pUpdate_(admin, req); },
    'p.activate': function () { return pActivate_(admin, req); },
    'p.grace': function () { return pGrace_(admin, req); },
    'p.suspend': function () { return pSuspend_(admin, req); },
    'p.resetTenantPassword': function () { return pResetTenantPassword_(admin, req); },
    'p.package': function () { return pSavePackage_(admin, req); },
    'p.invoice': function () { return pUpdateInvoice_(admin, req); },
    'p.settings': function () { return pSaveSettings_(admin, req); },
    'p.changePassword': function () { return pChangePassword_(admin, req); }
  }[req.action];
  if (!run) fail_('BAD_ACTION', 'Unknown action: ' + req.action);
  return (req.action === 'p.bootstrap' || req.action === 'p.tenant') ? run() : withLock_(run);
}

function publicTenant_(t) {
  var o = {};
  TEN_COLS.forEach(function (k) { if (k !== 'sheetId') o[k] = t[k]; });
  o.sheetUrl = 'https://docs.google.com/spreadsheets/d/' + t.sheetId + '/edit';
  o.sub = subscription_(t);
  return o;
}

function pBootstrap_(admin) {
  var strip = function (o) { delete o._row; return o; };
  return {
    ok: true, user: admin.username, today: today_(),
    tenants: tenants_().map(publicTenant_),
    packages: readTable_(P_SHEETS.PKG, PKG_COLS).map(strip),
    invoices: readTable_(P_SHEETS.INV, INVC_COLS).map(strip),
    settings: pSettings_()
  };
}

function findTenant_(teid) {
  teid = cleanTeid_(teid);
  var t = tenants_().filter(function (x) { return x.teid === teid; })[0];
  if (!t) fail_('NOT_FOUND', 'Tenant ' + teid + ' was not found.');
  return t;
}

function saveTenant_(t) {
  writeRow_(P_SHEETS.TEN, TEN_COLS, t);
  CacheService.getScriptCache().remove('ten_' + t.teid);
}

function text_(v, max) { return String(v === undefined || v === null ? '' : v).trim().slice(0, max || 300); }

function pTenantDetail_(req) {
  var t = findTenant_(req.teid);
  useTenant_(t);
  var users = userRows_().map(function (u) { return { username: u.username, role: u.role }; });
  var listings = readAll_().filter(function (o) { return !o.deleted; }).length;
  return { ok: true, users: users, listings: listings };
}

var CONTACT_KEYS = ['name', 'contact', 'phone', 'email', 'address', 'gstin', 'notes'];

function checkContact_(t) {
  if (!t.name) fail_('INVALID', 'Business name is required.');
  if (t.gstin) {
    t.gstin = t.gstin.toUpperCase();
    if (!/^\d{2}[A-Z0-9]{13}$/.test(t.gstin)) fail_('INVALID', 'GSTIN must be 15 characters, starting with the 2-digit state code.');
  }
}

function nextTeid_(name, all) {
  var stem = name.toUpperCase().replace(/[^A-Z]/g, '').slice(0, 3);
  while (stem.length < 3) stem += 'X';
  var used = {};
  all.forEach(function (t) { used[t.teid] = true; });
  var n = 1;
  while (used[stem + ('00' + n).slice(-3)]) n++;
  return stem + ('00' + n).slice(-3);
}

/** New tenant: either a fresh sheet, or an existing inventory sheet adopted as it is. */
function pOnboard_(admin, req) {
  var item = req.item || {};
  var all = tenants_();
  var t = {};
  CONTACT_KEYS.forEach(function (k) { t[k] = text_(item[k]); });
  checkContact_(t);
  t.teid = cleanTeid_(item.teid) || nextTeid_(t.name, all);
  if (!/^[A-Z0-9]{4,12}$/.test(t.teid)) fail_('INVALID', 'TEID must be 4 to 12 letters or numbers.');
  if (all.some(function (x) { return x.teid === t.teid; })) fail_('INVALID', 'TEID ' + t.teid + ' is already used.');

  var existing = text_(item.existingSheet);
  var adminName = text_(item.adminUsername).toLowerCase();
  var password = String(item.adminPassword || '');
  var ss;
  if (existing) {
    var m = existing.match(/[-\w]{25,}/);
    var id = m ? m[0] : existing;
    if (id === master_().getId()) fail_('INVALID', 'That is the master sheet.');
    if (all.some(function (x) { return x.sheetId === id; })) fail_('INVALID', 'That sheet already belongs to a tenant.');
    try { ss = SpreadsheetApp.openById(id); } catch (e) { fail_('INVALID', 'Cannot open that sheet. Check the link, and that this Google account owns it.'); }
    if (!ss.getSheetByName('Inventory') || !ss.getSheetByName('Users')) fail_('INVALID', 'That sheet has no Inventory and Users tabs.');
  } else {
    if (!/^[a-z][a-z0-9._-]{2,29}$/.test(adminName)) fail_('INVALID', 'Admin username: 3 to 30 characters, starting with a letter.');
    checkNewPassword_(password);
    ss = SpreadsheetApp.create('Tenant ' + t.teid + ' - ' + t.name);
    setupTenantSheets_(ss, { admin: adminName, password: password, settings: { businessName: t.name, agentName: t.contact, phone: t.phone } });
  }
  t.sheetId = ss.getId();
  t.createdOn = today_();
  t.maxUsers = 0;
  t.maxListings = 0;
  saveTenant_(t);
  pLog_(admin.username, t.teid, (existing ? 'Adopted existing sheet for ' : 'Onboarded ') + t.name);
  return { ok: true, teid: t.teid, adopted: !!existing };
}

function pUpdate_(admin, req) {
  var t = findTenant_(req.teid);
  var item = req.item || {};
  CONTACT_KEYS.forEach(function (k) { if (item.hasOwnProperty(k)) t[k] = text_(item[k]); });
  checkContact_(t);
  saveTenant_(t);
  pLog_(admin.username, t.teid, 'Updated tenant details');
  return { ok: true };
}

/**
 * Activates or renews. The end date is either given, or start + N months / days - 1.
 * For a paid activation an invoice can be raised in the same step.
 */
function pActivate_(admin, req) {
  var t = findTenant_(req.teid);
  var kind = req.kind === 'Demo' ? 'Demo' : 'Paid';
  var tier = readTable_(P_SHEETS.PKG, PKG_COLS).filter(function (p) { return p.code === req.tier; })[0];
  if (!tier) fail_('INVALID', 'Choose a package.');
  var start = String(req.start || today_());
  if (!isDay_(start)) fail_('INVALID', 'Choose a valid activation date.');
  var end = '', length = '';
  if (req.unit === 'date') {
    end = String(req.end || '');
    if (!isDay_(end)) fail_('INVALID', 'Choose a valid deactivation date.');
  } else {
    var qty = Number(req.qty);
    if (!(qty >= 1 && qty % 1 === 0 && qty <= (req.unit === 'months' ? 120 : 3650))) fail_('INVALID', 'Enter a whole number of months or days.');
    if (req.unit !== 'months' && req.unit !== 'days') fail_('INVALID', 'Choose months or days.');
    end = req.unit === 'months' ? addDays_(addMonths_(start, qty), -1) : addDays_(start, qty - 1);
    length = qty + ' ' + (qty === 1 ? req.unit.slice(0, -1) : req.unit);
  }
  if (end < start) fail_('INVALID', 'The deactivation date is before the activation date.');
  var billed = String(req.billedOn || '');
  if (billed && !isDay_(billed)) fail_('INVALID', 'Choose a valid billed date.');

  // A renewal raised before the current plan ends must not lock the tenant out until it starts
  var current = subscription_(t);
  var continues = current.allowed && t.expiresOn && start > today_() && start <= addDays_(t.expiresOn, 1);
  if (current.allowed && start > today_() && !continues) {
    fail_('INVALID', 'This start date leaves a gap, and the tenant would be locked out until then. Start on or before ' + addDays_(t.expiresOn, 1) + '.');
  }

  var invoiceNo = '';
  if (kind === 'Paid' && req.createInvoice) {
    billed = billed || today_();
    invoiceNo = raiseInvoice_(t, {
      billedOn: billed, from: start, to: end, amount: req.amount,
      description: tier.name + ' plan' + (length ? ', ' + length : '')
    });
  }

  t.kind = kind;
  t.tier = tier.code;
  t.maxUsers = tier.maxUsers;
  t.maxListings = tier.maxListings;
  if (!continues) t.activatedOn = start;
  t.expiresOn = end;
  t.graceUntil = '';
  if (billed) t.billedOn = billed;
  saveTenant_(t);
  pLog_(admin.username, t.teid, (kind === 'Demo' ? 'Demo' : 'Activated') + ' ' + tier.name + ' ' + start + ' to ' + end + (invoiceNo ? ', invoice ' + invoiceNo : ''));
  return { ok: true, invoiceNo: invoiceNo };
}

/** Extra days of full access after the plan ends (or from today if it already has). */
function pGrace_(admin, req) {
  var t = findTenant_(req.teid);
  if (!t.expiresOn) fail_('INVALID', 'Activate this tenant before giving a grace period.');
  var days = Number(req.days);
  if (!(days >= 0 && days % 1 === 0 && days <= 365)) fail_('INVALID', 'Grace days must be a whole number from 0 to 365.');
  var yesterday = addDays_(today_(), -1);
  var from = t.expiresOn > yesterday ? t.expiresOn : yesterday;
  t.graceUntil = days ? addDays_(from, days) : '';
  saveTenant_(t);
  pLog_(admin.username, t.teid, days ? 'Grace until ' + t.graceUntil : 'Grace removed');
  return { ok: true, graceUntil: t.graceUntil };
}

function pSuspend_(admin, req) {
  var t = findTenant_(req.teid);
  t.suspended = req.on ? 'Yes' : '';
  saveTenant_(t);
  pLog_(admin.username, t.teid, req.on ? 'Suspended' : 'Suspension lifted');
  return { ok: true };
}

function pResetTenantPassword_(admin, req) {
  var t = findTenant_(req.teid);
  useTenant_(t);
  var u = findUser_(req.username);
  if (!u) fail_('NOT_FOUND', 'That login does not exist for this tenant.');
  writePassword_(u, checkNewPassword_(req.password));
  CacheService.getScriptCache().remove('fail_' + t.teid + '|' + u.username);
  pLog_(admin.username, t.teid, 'Reset password for ' + u.username);
  return { ok: true };
}

function pSavePackage_(admin, req) {
  var item = req.item || {};
  var code = text_(item.code, 20).toUpperCase().replace(/[^A-Z0-9]/g, '');
  var name = text_(item.name, 40);
  if (!code || !name) fail_('INVALID', 'Package code and name are required.');
  var p = readTable_(P_SHEETS.PKG, PKG_COLS).filter(function (x) { return x.code === code; })[0] || {};
  p.code = code;
  p.name = name;
  ['maxUsers', 'maxListings', 'monthlyPrice'].forEach(function (k) {
    var n = Number(item[k] || 0);
    if (!(isFinite(n) && n >= 0)) fail_('INVALID', 'Limits and price must be zero or more.');
    p[k] = n;
  });
  writeRow_(P_SHEETS.PKG, PKG_COLS, p);
  pLog_(admin.username, '', 'Saved package ' + code);
  return { ok: true };
}

// ---------------------------------------------------------------------------
//  Invoices
// ---------------------------------------------------------------------------

/** Indian financial year, April to March: 2027-01-01 is "26-27". */
function finYear_(day) {
  var y = +day.slice(0, 4), m = +day.slice(5, 7);
  var start = m >= 4 ? y : y - 1;
  return String(start).slice(2) + '-' + String(start + 1).slice(2);
}

function raiseInvoice_(t, d) {
  var s = pSettings_();
  var amount = Math.round(Number(d.amount) * 100) / 100;
  if (!(amount > 0)) fail_('INVALID', 'Enter the invoice amount, or untick "Create invoice".');
  var rate = s.sellerGstin ? Number(s.taxRate) || 0 : 0;   // no GSTIN, no tax charged
  var tax = Math.round(amount * rate) / 100;
  var stem = (s.invoicePrefix || 'INV') + '/' + finYear_(d.billedOn) + '/';
  var max = 0;
  readTable_(P_SHEETS.INV, INVC_COLS).forEach(function (i) {
    if (i.invoiceNo.indexOf(stem) === 0) max = Math.max(max, Number(i.invoiceNo.slice(stem.length)) || 0);
  });
  var inv = {
    invoiceNo: stem + ('000' + (max + 1)).slice(-4), teid: t.teid, billedOn: d.billedOn,
    tenantName: t.name, tenantAddress: t.address, tenantGstin: t.gstin,
    description: d.description, periodFrom: d.from, periodTo: d.to,
    amount: amount, taxRate: rate, tax: tax, total: Math.round((amount + tax) * 100) / 100,
    status: 'Unpaid', createdOn: today_()
  };
  writeRow_(P_SHEETS.INV, INVC_COLS, inv);
  return inv.invoiceNo;
}

/** Invoices are never deleted: mark them Paid or Cancelled. */
function pUpdateInvoice_(admin, req) {
  var inv = readTable_(P_SHEETS.INV, INVC_COLS).filter(function (i) { return i.invoiceNo === req.invoiceNo; })[0];
  if (!inv) fail_('NOT_FOUND', 'Invoice not found.');
  if (['Unpaid', 'Paid', 'Cancelled'].indexOf(req.status) < 0) fail_('INVALID', 'Choose a status.');
  inv.status = req.status;
  inv.paidOn = req.status === 'Paid' ? (isDay_(req.paidOn) ? req.paidOn : today_()) : '';
  inv.payMode = req.status === 'Paid' ? text_(req.payMode, 60) : '';
  writeRow_(P_SHEETS.INV, INVC_COLS, inv);
  pLog_(admin.username, inv.teid, 'Invoice ' + inv.invoiceNo + ' marked ' + inv.status);
  return { ok: true };
}

function pSaveSettings_(admin, req) {
  var incoming = req.settings || {};
  var s = pSettings_();
  for (var k in P_SETTING_DEFAULTS) if (incoming.hasOwnProperty(k)) s[k] = text_(incoming[k], 500);
  var rate = Number(s.taxRate);
  if (!(rate >= 0 && rate <= 50)) fail_('INVALID', 'Tax rate must be between 0 and 50.');
  s.sellerGstin = s.sellerGstin.toUpperCase();
  var rows = Object.keys(P_SETTING_DEFAULTS).map(function (key) { return [key, "'" + s[key]]; });
  pSheet_(P_SHEETS.SET).getRange(2, 1, rows.length, 2).setValues(rows);
  pLog_(admin.username, '', 'Updated platform settings');
  return { ok: true };
}

function pChangePassword_(admin, req) {
  if (hash_(admin.salt, String(req.current || '')) !== admin.hash) fail_('INVALID', 'Current password is wrong.');
  var next = checkNewPassword_(req.password);
  admin.salt = Utilities.getUuid();
  admin.hash = hash_(admin.salt, next);
  pSheet_(P_SHEETS.ADM).getRange(admin.row, 2, 1, 2).setValues([[admin.salt, admin.hash]]);
  pLog_(admin.username, '', 'Changed admin password');
  return { ok: true, token: adminSession_(admin) };
}

// ---------------------------------------------------------------------------
//  One-time setup and maintenance (run from the editor or the Platform menu)
// ---------------------------------------------------------------------------

function onOpen() {
  SpreadsheetApp.getUi().createMenu('Platform')
    .addItem('Set up / repair master sheet', 'setupPlatform')
    .addItem('Reset platform admin password', 'resetPlatformAdmin')
    .addToUi();
}

function tempPassword_() { return 'Adm-' + Utilities.getUuid().replace(/-/g, '').slice(0, 12); }

function setupPlatform() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  // Guard: the master must be a new sheet, never a tenant's inventory
  if (ss.getSheetByName('Inventory')) throw new Error('This sheet holds inventory. Create a new, empty Google Sheet for the master, and paste the code there.');
  PropertiesService.getScriptProperties().setProperty('MASTER_ID', ss.getId());
  ss.setSpreadsheetTimeZone(TZ);

  function tab(name, headers) {
    var sh = ss.getSheetByName(name) || ss.insertSheet(name);
    sh.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight('bold').setBackground('#ffff00').setFontColor('#111111');
    sh.setFrozenRows(1);
    return sh;
  }
  tab(P_SHEETS.TEN, TEN_COLS);
  var pkg = tab(P_SHEETS.PKG, PKG_COLS);
  if (pkg.getLastRow() < 2) DEFAULT_PACKAGES.forEach(function (r) { pkg.appendRow(r); });
  tab(P_SHEETS.INV, INVC_COLS);
  var adm = tab(P_SHEETS.ADM, ['Username', 'Salt', 'Hash']);
  var set = tab(P_SHEETS.SET, ['Key', 'Value']);
  if (set.getLastRow() < 2) Object.keys(P_SETTING_DEFAULTS).forEach(function (k) { set.appendRow([k, "'" + P_SETTING_DEFAULTS[k]]); });
  tab(P_SHEETS.LOG, ['Timestamp', 'Admin', 'TEID', 'What']);

  var blank = ss.getSheetByName('Sheet1');
  if (blank && blank.getLastRow() === 0 && ss.getSheets().length > 1) ss.deleteSheet(blank);

  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === 'refreshWeeksOld') ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('refreshWeeksOld').timeBased().everyDays(1).atHour(1).inTimezone(TZ).create();

  var message = 'Platform ready.';
  if (adm.getLastRow() < 2) {
    var pw = tempPassword_(), salt = Utilities.getUuid();
    adm.appendRow(['admin', salt, hash_(salt, pw)]);
    message += '\n\nAdmin panel login\nUsername: admin\nPassword: ' + pw + '\n\nNote it now. It is shown only once; change it after signing in.';
  }
  try { SpreadsheetApp.getUi().alert(message); } catch (e) { Logger.log(message); }
}

function resetPlatformAdmin() {
  var a = findAdmin_('admin');
  var pw = tempPassword_(), salt = Utilities.getUuid();
  var row = [['admin', salt, hash_(salt, pw)]];
  var sh = pSheet_(P_SHEETS.ADM);
  if (a) sh.getRange(a.row, 1, 1, 3).setValues(row); else sh.appendRow(row[0]);
  var message = 'New admin password: ' + pw;
  try { SpreadsheetApp.getUi().alert(message); } catch (e) { Logger.log(message); }
}

/** Daily trigger: keeps "Weeks Old" fresh in every tenant sheet. One broken sheet does not stop the rest. */
function refreshWeeksOld() {
  tenants_().forEach(function (t) {
    try { useTenant_(t); refreshTenantWeeks_(); } catch (e) { Logger.log(t.teid + ': ' + e.message); }
  });
}
