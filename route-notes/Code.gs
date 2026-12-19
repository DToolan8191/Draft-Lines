/**
 * Team Toolan Route Notes: Google Sheet back end.
 *
 * Paste this whole file into Extensions > Apps Script in the Route Notes sheet,
 * then Deploy > New deployment > Web app, Execute as: Me, Who has access: Anyone.
 * The app only answers when it is sent the team code kept in the Settings tab.
 * Everyone who has the code sees every route. Names set to "viewer" in the Users tab can read but not change anything.
 *
 * Supplier page (route-notes/supplier/): beer supplier reps log market visits with their own supplier code
 * from the Suppliers tab. They only see account names and towns, never contacts or notes, and never the team code.
 * Beer or wine: set type in the Routes tab (beer or wine) and in the Suppliers tab. A supplier visit goes to every rep
 * on that account number whose route has the supplier's type. When none match, or a type is blank, it goes to
 * every rep on that account number. Accounts with no account number go to the rep on that account.
 */

var SETTINGS = [
  ['team_code', '', 'Type a team code in column B, at least 4 characters. Everyone enters it once on their phone. Change it to lock out anyone who should no longer have access.'],
  ['app_url', '', 'The app link, for your own reference.'],
  ['imports_done', '', 'Filled in by the script. Lists route files it has already copied in, so it never copies one twice.'],
  ['email_alerts', 'yes', 'Type no to stop all change emails. When yes, a change to an account emails its rep and its route manager (not the person who made the change).'],
  ['alert_manager', 'Dan Toolan', 'Name from the Users tab who gets change emails for any route with no manager in the Routes tab.'],
  ['always_copy', 'Dan Toolan', 'Names from the Users tab, separated by commas, copied on every change email whatever the route (except their own changes). A name that is also in daily_summary gets the summary instead.'],
  ['daily_summary', 'Dan Toolan', 'Names from the Users tab, separated by commas, who get one email a day listing every account change and note, in place of an email for each change. They still get change emails for accounts where they are the rep. Leave blank to turn the summary off.'],
  ['daily_summary_hour', '18', 'Hour the daily summary goes out, 0 to 23 (18 is 6 PM). After changing it, run setupDailySummary once in Apps Script.'],
  ['supplier_alerts', 'yes', 'Type no to stop supplier visit emails. When yes, a supplier visit emails the account rep, copies the route manager and the always_copy names, and a reply goes to the supplier rep.'],
  ['supplier_self_add', 'yes', 'When yes, a supplier rep who is not in the Supplier reps tab can add their own name and email on the supplier page. Type no to allow only the names you add.']
];

// Route files to copy into this sheet once (their Accounts and Routes tabs), the first time the app loads.
// Accounts whose id is already here are skipped. After the copy, the file isn't needed.
// A file can also have a Changes tab (tab, id, account, field, from, to): each change is made only while the
// sheet still holds the "from" value, so anything someone typed in the app since is never overwritten.
var IMPORTS = [
  { id: '156qb9si2_vSQ3xqWWakJMU3LetXLVGaTxXPCgFAkjL8', name: "Scott St. Louis route" },
  { id: '1JEIo1F3aB4nN5opb10rH-g3TZRh8kSt01IgC7qNCtbk', name: "Erik's updated notes" }
];

var FIELDS = ['route', 'rep', 'account', 'acctNo', 'type', 'town', 'address', 'callDays', 'deliveryDays', 'eft',
  'contact1', 'contact1Role', 'contact1Phone', 'contact1Email', 'contact2', 'contact2Role', 'contact2Phone', 'contact2Email',
  'bestTime', 'notes'];

var TABS = {
  Accounts: ['id'].concat(FIELDS).concat(['active', 'updatedAt', 'updatedBy']),
  Routes: ['route', 'rep', 'about', 'manager', 'type'],
  Users: ['name', 'role', 'active', 'email'],
  History: ['at', 'by', 'accountId', 'account', 'field', 'before', 'after'],
  Suppliers: ['supplier', 'type', 'code', 'active', 'notes'],
  'Supplier reps': ['supplier', 'name', 'email', 'active', 'addedAt'],
  'Supplier visits': ['id', 'at', 'visitDate', 'supplier', 'supplierRep', 'supplierEmail', 'accountId', 'account', 'town', 'route',
    'pineStateRep', 'kinds', 'note', 'emailedTo', 'accountIds']
};

function doGet(e) { return handle_(e.parameter || {}); }

function doPost(e) {
  var body = {};
  try { body = JSON.parse(e.postData.contents || '{}'); } catch (err) { return out_({ ok: false, error: 'Bad request' }); }
  return handle_(body);
}

function handle_(req) {
  try {
    if (String(req.action || '').indexOf('supplier') === 0) return supplierHandle_(req);
    if (lockedNow_()) return out_({ ok: false, error: LOCKED_MSG });
    if (!checkCode_(req.code)) {
      if (String(req.code || '').trim()) noteWrongCode_();
      return out_({ ok: false, error: lockedNow_() ? LOCKED_MSG : 'wrong_code' });
    }
    var action = req.action || 'load';
    if (action === 'load') return out_({ ok: true, data: loadAll_() });

    var p = req.payload || {};
    if (!canEdit_(p.by)) return out_({ ok: false, error: 'This name can only view. Ask Dan to change it in the Users tab.' });
    var lock = LockService.getScriptLock();
    var alert = null;
    lock.waitLock(20000);
    try {
      if (action === 'saveAccount') alert = saveAccount_(p);
      else if (action === 'addNote') alert = addNote_(p);
      else if (action === 'setActive') alert = setActive_(p);
      else return out_({ ok: false, error: 'Unknown action' });
      SpreadsheetApp.flush();
    } finally {
      lock.releaseLock();
    }
    if (alert) { try { sendAlert_(alert); } catch (e) { console.log('Alert email not sent: ' + e); } }
    return out_({ ok: true, data: loadAll_() });
  } catch (err) {
    return out_({ ok: false, error: String(err && err.message || err) });
  }
}

// Wrong-code lockout: after MAX_WRONG_CODES wrong team codes in one clock hour, the app
// takes no codes at all (right or wrong) for LOCK_MINUTES. Guessing the code then gets nowhere.
var MAX_WRONG_CODES = 10;
var LOCK_MINUTES = 60;
var LOCKED_MSG = 'Too many wrong team codes were tried, so the app is paused for up to an hour. Try again later.';

function lockedNow_() {
  var until = Number(PropertiesService.getScriptProperties().getProperty('locked_until') || 0);
  return until > Date.now();
}

function noteWrongCode_() {
  var props = PropertiesService.getScriptProperties();
  var bucket = 'wrong_' + Math.floor(Date.now() / 3600000);
  var all = props.getProperties();
  Object.keys(all).forEach(function (k) { if (k.indexOf('wrong_') === 0 && k !== bucket) props.deleteProperty(k); });
  var n = Number(all[bucket] || 0) + 1;
  if (n >= MAX_WRONG_CODES) {
    props.setProperty('locked_until', String(Date.now() + LOCK_MINUTES * 60000));
    props.setProperty('last_lockout', new Date().toISOString());
    props.deleteProperty(bucket);
  } else {
    props.setProperty(bucket, String(n));
  }
}

// Run this from the Apps Script editor (pick it in the toolbar, press Run) to end a lockout early.
function clearLockout() {
  PropertiesService.getScriptProperties().deleteProperty('locked_until');
}

function out_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function checkCode_(code) {
  ensureSetup_();
  importPending_();
  var real = setting_('team_code');
  return real.length >= 4 && String(code || '').trim() === real;
}

// Adds any missing Settings rows, tabs and columns, without touching what is there.
function ensureSetup_() {
  var ss = SpreadsheetApp.getActive();
  var typesAdded = false;
  var st = ss.getSheetByName('Settings');
  if (!st) { st = ss.insertSheet('Settings'); st.getRange(1, 1, 1, 3).setValues([['setting', 'value', 'what it does']]); }
  var have = st.getDataRange().getValues().map(function (r) { return String(r[0]).trim().toLowerCase(); });
  SETTINGS.forEach(function (row) { if (have.indexOf(row[0]) < 0) st.appendRow(row); });
  Object.keys(TABS).forEach(function (name) {
    var fresh = !ss.getSheetByName(name);
    var sh = sheet_(name);
    var want = TABS[name];
    var head = sh.getRange(1, 1, 1, Math.max(sh.getLastColumn(), 1)).getValues()[0].map(String);
    want.forEach(function (h) {
      if (head.indexOf(h) < 0) {
        sh.getRange(1, head.length + 1).setValue(h); head.push(h);
        if (name === 'Routes' && h === 'type') typesAdded = true;
      }
    });
    if (fresh && name === 'Suppliers') {
      ['Foundation', 'Rising Tide', 'Hobbs'].forEach(function (n) { append_('Suppliers', { supplier: n, type: 'beer', active: 'yes' }); });
    }
  });
  renameScottsRoute_();
  if (typesAdded) setDefaultRouteTypes_();
  fillSupplierCodes_();
}

// Scott's route is Route 78. Renames "Scott's route" in the Routes and Accounts tabs, once.
function renameScottsRoute_() {
  var routes = read_('Routes');
  var old = routes.filter(function (r) { return supKey_(r.route) === "scott's route"; })[0];
  if (!old || routes.some(function (r) { return supKey_(r.route) === 'route 78'; })) return;
  var rc = head_('Routes').indexOf('route') + 1;
  sheet_('Routes').getRange(old._row, rc).setValue('Route 78');
  var ac = head_('Accounts').indexOf('route') + 1;
  var sh = sheet_('Accounts');
  read_('Accounts').forEach(function (a) { if (supKey_(a.route) === "scott's route") sh.getRange(a._row, ac).setValue('Route 78'); });
}

// The first time the Routes tab gets its type column: Routes 48, 77 and 78 are beer, the rest wine.
var BEER_ROUTES = ['route 48', 'route 77', 'route 78'];
function setDefaultRouteTypes_() {
  var tc = head_('Routes').indexOf('type') + 1;
  var sh = sheet_('Routes');
  read_('Routes').forEach(function (r) {
    if (!r.route || clean_(r.type)) return;
    sh.getRange(r._row, tc).setValue(BEER_ROUTES.indexOf(supKey_(r.route)) >= 0 ? 'beer' : 'wine');
  });
}

// Copies in any route file from IMPORTS not yet listed in Settings imports_done. Never throws.
function importPending_() {
  var done = setting_('imports_done');
  var todo = IMPORTS.filter(function (imp) { return done.indexOf(imp.id) < 0; });
  if (!todo.length) return;
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000);
    done = setting_('imports_done');
    todo.forEach(function (imp) {
      if (done.indexOf(imp.id) >= 0) return;
      try {
        var src = SpreadsheetApp.openById(imp.id);
        var haveIds = {}; read_('Accounts').forEach(function (a) { haveIds[a.id] = true; });
        var haveRoutes = {}; read_('Routes').forEach(function (r) { haveRoutes[String(r.route).trim().toLowerCase()] = true; });
        copyTab_(src, 'Accounts', function (o) { return o.id && !haveIds[o.id]; });
        copyTab_(src, 'Routes', function (o) { return o.route && !haveRoutes[String(o.route).trim().toLowerCase()]; });
        applyChanges_(src, imp.name);
        done = (done ? done + ', ' : '') + imp.id;
        setSetting_('imports_done', done);
      } catch (err) { /* leave it for the next load */ }
    });
  } catch (err) {
  } finally { try { lock.releaseLock(); } catch (e) {} }
}

// Makes the changes listed in an import file's Changes tab. A change goes in only if the cell still holds
// its "from" value (for notes, if the notes still contain it), and every change made or skipped goes in History.
function applyChanges_(src, label) {
  var sh = src.getSheetByName('Changes');
  if (!sh) return;
  var vals = sh.getDataRange().getValues();
  if (vals.length < 2) return;
  var h = vals[0].map(String), at = now_();
  var list = vals.slice(1).map(function (r) {
    var o = {}; h.forEach(function (k, i) { o[k] = String(r[i] === null || r[i] === undefined ? '' : r[i]); }); return o;
  }).filter(function (c) { return c.id && c.field; });
  ['Accounts', 'Routes'].forEach(function (tab) {
    var mine = list.filter(function (c) { return (c.tab || 'Accounts') === tab; });
    if (!mine.length) return;
    var key = tab === 'Routes' ? 'route' : 'id';
    var byKey = {}; read_(tab).forEach(function (r) { byKey[String(r[key]).trim()] = r; });
    var touched = {};
    mine.forEach(function (c) {
      var cur = byKey[c.id.trim()];
      if (!cur || !(c.field in cur)) return;
      var now = cur[c.field], next = null;
      if (now === c.to) return;
      if (now === c.from) next = c.to;
      else if (c.field === 'notes' && c.from && now.indexOf(c.from) >= 0) next = now.replace(c.from, c.to);
      var name = tab === 'Routes' ? cur.route : cur.account;
      if (next === null) {
        append_('History', { at: at, by: label, accountId: tab === 'Routes' ? '' : cur.id, account: name, field: c.field,
          before: now, after: 'Not changed (edited in the app since). ' + label + ' had: ' + c.to });
        return;
      }
      cur[c.field] = next; touched[c.id.trim()] = cur;
      append_('History', { at: at, by: label, accountId: tab === 'Routes' ? '' : cur.id, account: name, field: c.field, before: now, after: next });
    });
    Object.keys(touched).forEach(function (k) {
      var cur = touched[k];
      if (tab === 'Accounts') { cur.updatedAt = at; cur.updatedBy = label; }
      writeRow_(tab, cur._row, cur);
    });
  });
}

function copyTab_(src, name, keep) {
  var sh = src.getSheetByName(name);
  if (!sh) return;
  var vals = sh.getDataRange().getValues();
  if (vals.length < 2) return;
  var srcHead = vals[0].map(String);
  var head = head_(name);
  var rows = vals.slice(1).map(function (r) {
    var o = {}; srcHead.forEach(function (h, i) { o[h] = String(r[i] === null || r[i] === undefined ? '' : r[i]); }); return o;
  }).filter(keep).map(function (o) { return head.map(function (h) { return cell_(o[h]); }); });
  if (!rows.length) return;
  var dest = sheet_(name);
  var start = dest.getLastRow() + 1;
  dest.getRange(start, 1, rows.length, head.length).setNumberFormat('@').setValues(rows);
}

function setSetting_(key, value) {
  var sh = SpreadsheetApp.getActive().getSheetByName('Settings');
  var rows = sh.getDataRange().getValues();
  for (var i = 0; i < rows.length; i++) {
    if (String(rows[i][0]).trim().toLowerCase() === key) { sh.getRange(i + 1, 2).setValue(value); return; }
  }
  sh.appendRow([key, value, '']);
}

function setting_(key) {
  var sh = SpreadsheetApp.getActive().getSheetByName('Settings');
  if (!sh) return '';
  var rows = sh.getDataRange().getValues();
  for (var i = 0; i < rows.length; i++) {
    if (String(rows[i][0]).trim().toLowerCase() === key) return String(rows[i][1]).trim();
  }
  return '';
}

function sheet_(name) {
  var ss = SpreadsheetApp.getActive();
  var sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    sh.getRange(1, 1, 1, TABS[name].length).setValues([TABS[name]]);
  }
  return sh;
}

// Reads a tab into objects keyed by its header row. Everything comes back as text.
function read_(name) {
  var vals = sheet_(name).getDataRange().getValues();
  if (vals.length < 2) return [];
  var head = vals[0].map(String);
  var rows = [];
  for (var r = 1; r < vals.length; r++) {
    var o = { _row: r + 1 }, empty = true;
    for (var c = 0; c < head.length; c++) {
      if (!head[c]) continue;
      var v = vals[r][c];
      if (v instanceof Date) v = v.toISOString();
      v = (v === null || v === undefined) ? '' : String(v);
      o[head[c]] = v;
      if (v !== '') empty = false;
    }
    if (!empty) rows.push(o);
  }
  return rows;
}

function head_(name) {
  var sh = sheet_(name);
  return sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0].map(String);
}

function writeRow_(name, rowNum, obj) {
  var head = head_(name);
  sheet_(name).getRange(rowNum, 1, 1, head.length).setValues([head.map(function (h) { return cell_(obj[h]); })]);
}

function append_(name, obj) {
  var head = head_(name);
  sheet_(name).appendRow(head.map(function (h) { return cell_(obj[h]); }));
}

// Keep typed text as plain text so nothing a user types runs as a formula.
function cell_(v) {
  if (v === undefined || v === null) return '';
  v = String(v);
  if (/^[=+\-@]/.test(v)) return "'" + v;
  return v;
}

function now_() { return new Date().toISOString(); }

function users_() {
  return read_('Users').filter(function (u) { return u.name && String(u.active).toLowerCase() !== 'no'; });
}

function canEdit_(by) {
  var n = String(by || '').trim().toLowerCase();
  var u = users_().filter(function (x) { return String(x.name).trim().toLowerCase() === n; })[0];
  return !!u && String(u.role).trim().toLowerCase() !== 'viewer';
}

function loadAll_() {
  return {
    version: 1,
    accounts: read_('Accounts').map(function (a) { delete a._row; return a; }),
    routes: read_('Routes').map(function (r) { delete r._row; return r; }),
    users: users_().map(function (u) { return { name: u.name, role: u.role }; }),
    history: read_('History').slice(-400).map(function (h) { delete h._row; return h; }),
    supplierVisits: read_('Supplier visits').slice(-600).map(function (v) { delete v._row; delete v.emailedTo; return v; })
  };
}

function clean_(v) { return String(v === undefined || v === null ? '' : v).trim(); }

// Saves changes to one account, or adds a new one when there is no id.
// Refuses when someone else saved the same account after this person opened it.
function saveAccount_(p) {
  var f = p.fields || {};
  var by = clean_(p.by), at = now_();
  if ((!p.id || 'account' in f) && !clean_(f.account)) throw new Error('The account needs a name.');
  if ((!p.id || 'route' in f) && !clean_(f.route)) throw new Error('Pick a route for the account.');
  if (!p.id) {
    var a = { id: 'acc' + Utilities.getUuid().replace(/-/g, '').slice(0, 14), active: 'yes', updatedAt: at, updatedBy: by };
    FIELDS.forEach(function (k) { a[k] = clean_(f[k]); });
    append_('Accounts', a);
    append_('History', { at: at, by: by, accountId: a.id, account: a.account, field: 'added', before: '', after: a.route });
    return { kind: 'added', by: by, acct: a, oldRep: '', oldRoute: '' };
  }
  var cur = read_('Accounts').filter(function (x) { return x.id === p.id; })[0];
  if (!cur) throw new Error('That account is no longer in the sheet.');
  if (p.baseUpdatedAt && cur.updatedAt && cur.updatedAt !== p.baseUpdatedAt) {
    throw new Error('changed:' + (cur.updatedBy || 'Someone else'));
  }
  var changed = [], oldRep = cur.rep, oldRoute = cur.route;
  FIELDS.forEach(function (k) {
    if (!(k in f)) return;
    var nv = clean_(f[k]);
    if (nv !== clean_(cur[k])) { changed.push({ field: k, before: cur[k], after: nv }); cur[k] = nv; }
  });
  if (!changed.length) return null;
  cur.updatedAt = at; cur.updatedBy = by;
  writeRow_('Accounts', cur._row, cur);
  changed.forEach(function (c) {
    append_('History', { at: at, by: by, accountId: cur.id, account: cur.account, field: c.field, before: c.before, after: c.after });
  });
  return { kind: 'edit', by: by, acct: cur, changes: changed, oldRep: oldRep, oldRoute: oldRoute };
}

// Puts a dated note at the top of the account's notes, so a quick update never overwrites anyone.
function addNote_(p) {
  var text = clean_(p.text);
  if (!text) throw new Error('The note is empty.');
  var cur = read_('Accounts').filter(function (x) { return x.id === p.id; })[0];
  if (!cur) throw new Error('That account is no longer in the sheet.');
  var by = clean_(p.by), at = now_();
  var stamp = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'MMM d, yyyy');
  var line = stamp + ' (' + by + '): ' + text;
  var before = cur.notes;
  cur.notes = cur.notes ? line + '\n\n' + cur.notes : line;
  cur.updatedAt = at; cur.updatedBy = by;
  writeRow_('Accounts', cur._row, cur);
  append_('History', { at: at, by: by, accountId: cur.id, account: cur.account, field: 'note', before: '', after: text });
  return { kind: 'note', by: by, acct: cur, text: text, oldRep: cur.rep, oldRoute: cur.route };
}

// Hides an account from the main list (closed, lost or moved), or brings it back.
function setActive_(p) {
  var cur = read_('Accounts').filter(function (x) { return x.id === p.id; })[0];
  if (!cur) throw new Error('That account is no longer in the sheet.');
  var by = clean_(p.by), at = now_(), nv = p.active ? 'yes' : 'no';
  if (String(cur.active || 'yes').toLowerCase() === nv) return null;
  var before = cur.active;
  cur.active = nv; cur.updatedAt = at; cur.updatedBy = by;
  writeRow_('Accounts', cur._row, cur);
  append_('History', { at: at, by: by, accountId: cur.id, account: cur.account, field: 'active', before: before, after: nv });
  return { kind: nv === 'yes' ? 'shown' : 'hidden', by: by, acct: cur, oldRep: cur.rep, oldRoute: cur.route };
}

// ---- Change emails ----
// A change emails the account's rep and its route's manager, never the person who made it.
// Sent from the Google account that deployed the script. Stops for the day at DAILY_EMAIL_CAP recipients.
var DAILY_EMAIL_CAP = 40;
var LABELS = {
  route: 'Route', rep: 'Rep', account: 'Account name', acctNo: 'Account #', type: 'Type', town: 'Town', address: 'Address',
  callDays: 'Call days', deliveryDays: 'Delivery days', eft: 'EFT', contact1: 'Contact', contact1Role: 'Contact role',
  contact1Phone: 'Contact phone', contact1Email: 'Contact email', contact2: 'Second contact', contact2Role: 'Second contact role',
  contact2Phone: 'Second contact phone', contact2Email: 'Second contact email', bestTime: 'Best time', notes: 'Notes'
};

function alertRecipients_(al) {
  var key = function (n) { return String(n || '').trim().toLowerCase(); };
  var byName = {};
  read_('Users').forEach(function (u) {
    if (u.name && String(u.active).toLowerCase() !== 'no') byName[key(u.name)] = String(u.email || '').trim();
  });
  var routes = {};
  read_('Routes').forEach(function (r) { routes[key(r.route)] = clean_(r.manager); });
  var fallback = setting_('alert_manager');
  var names = [al.acct.rep, al.oldRep, routes[key(al.acct.route)] || fallback];
  if (al.oldRoute && key(al.oldRoute) !== key(al.acct.route)) names.push(routes[key(al.oldRoute)] || fallback);
  setting_('always_copy').split(',').forEach(function (n) { names.push(n); });
  // Daily summary names get today's changes in one email, unless the account is theirs.
  var digest = {};
  summaryNames_().forEach(function (n) { digest[key(n)] = true; });
  var seen = {}, out = [];
  names.forEach(function (n) {
    var k = key(n);
    if (!k || seen[k] || k === key(al.by)) return;
    if (digest[k] && k !== key(al.acct.rep) && k !== key(al.oldRep)) return;
    seen[k] = true;
    var email = byName[k];
    if (email && /^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(email)) out.push(email);
  });
  return out;
}

function alertBody_(al) {
  var a = al.acct, lines = [];
  var where = [a.town, a.route].filter(String).join(', ');
  if (al.kind === 'note') lines.push(al.by + ' added a note to ' + a.account + (where ? ' (' + where + ')' : '') + ':', '', al.text);
  else if (al.kind === 'added') lines.push(al.by + ' added a new account, ' + a.account + (where ? ' (' + where + ')' : '') + '.');
  else if (al.kind === 'hidden') lines.push(al.by + ' marked ' + a.account + (where ? ' (' + where + ')' : '') + ' as closed or moved. It is hidden from the main list.');
  else if (al.kind === 'shown') lines.push(al.by + ' brought ' + a.account + (where ? ' (' + where + ')' : '') + ' back to the main list.');
  else {
    lines.push(al.by + ' updated ' + a.account + (where ? ' (' + where + ')' : '') + ':', '');
    al.changes.forEach(function (c) {
      var label = LABELS[c.field] || c.field;
      if (c.field === 'notes') lines.push('- Notes were edited.');
      else lines.push('- ' + label + ': ' + (clean_(c.before) || '(blank)') + ' -> ' + (clean_(c.after) || '(blank)'));
    });
  }
  var url = setting_('app_url');
  if (url) lines.push('', 'Open the route notes app: ' + url);
  lines.push('', 'You get this email because you are the rep or route manager for this account.');
  return lines.join('\n');
}

function sendAlert_(al) {
  if (String(setting_('email_alerts') || 'yes').toLowerCase() === 'no') return;
  // No email when the account's own rep changes it (unless the account moved to another rep).
  var k = function (n) { return String(n || '').trim().toLowerCase(); };
  if (k(al.by) && k(al.by) === k(al.acct.rep) && k(al.oldRep || al.acct.rep) === k(al.acct.rep)) return;
  var to = alertRecipients_(al);
  if (!to.length) return;
  sendMail_({
    to: to.join(','),
    subject: 'Route notes: ' + al.acct.account + (al.kind === 'note' ? ' (new note)' : ' (updated)'),
    body: alertBody_(al)
  }, to.length, true);
}

// Every email the script sends goes through here. It sends from the Google account that deployed
// the script, so moving the sheet and script to another account (Workspace) needs no change here.
// count = recipients on the email. capped = counts toward DAILY_EMAIL_CAP for the day.
function sendMail_(msg, count, capped) {
  var props = PropertiesService.getScriptProperties();
  var day = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd');
  var used = Number(props.getProperty('emails_' + day) || 0);
  if (capped && used + count > DAILY_EMAIL_CAP) return false;
  if (MailApp.getRemainingDailyQuota() < count + 5) return false;
  msg.name = 'Route Notes';
  MailApp.sendEmail(msg);
  if (capped) props.setProperty('emails_' + day, String(used + count));
  return true;
}

// ---- Daily summary ----
// One email a day to the daily_summary names, listing every account change and note since the last one.
// Supplier visits are left out because those emails already copy the same people.
function summaryNames_() {
  return setting_('daily_summary').split(',').map(function (n) { return String(n).trim(); }).filter(String);
}

// Run this once from the Apps Script editor (pick it in the toolbar, press Run, then Allow).
// It sets the summary to go out every day at daily_summary_hour. Running it again replaces the old schedule.
function setupDailySummary() {
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === 'sendDailySummary') ScriptApp.deleteTrigger(t);
  });
  var hour = Math.floor(Number(setting_('daily_summary_hour')));
  if (!(hour >= 0 && hour <= 23)) hour = 18;
  ScriptApp.newTrigger('sendDailySummary').timeBased().everyDays(1).atHour(hour).create();
  PropertiesService.getScriptProperties().setProperty('summary_last', new Date().toISOString());
}

function sendDailySummary() {
  var props = PropertiesService.getScriptProperties();
  var now = new Date(), tz = Session.getScriptTimeZone();
  var since = props.getProperty('summary_last') || new Date(now.getTime() - 24 * 3600 * 1000).toISOString();
  var key = function (n) { return String(n || '').trim().toLowerCase(); };
  var byName = {};
  read_('Users').forEach(function (u) { if (u.name && isOn_(u.active)) byName[key(u.name)] = String(u.email || '').trim(); });
  var to = [];
  summaryNames_().forEach(function (n) {
    var e = byName[key(n)];
    if (e && validEmail_(e) && to.indexOf(e) < 0) to.push(e);
  });
  var rows = read_('History').filter(function (h) {
    return h.at && h.at > since && h.at <= now.toISOString() && h.field !== 'supplierVisit';
  });
  if (!to.length || !rows.length) { props.setProperty('summary_last', now.toISOString()); return; }
  var accts = {};
  read_('Accounts').forEach(function (a) { accts[a.id] = a; });
  var groups = [], byId = {};
  rows.forEach(function (h) {
    var id = h.accountId || ('?' + h.account);
    if (!byId[id]) { byId[id] = { acct: accts[h.accountId], name: h.account, items: [] }; groups.push(byId[id]); }
    byId[id].items.push(h);
  });
  var lines = [], MAX = 400, shown = 0;
  var when = function (at) { try { return Utilities.formatDate(new Date(at), tz, 'h:mm a'); } catch (e) { return ''; } };
  groups.forEach(function (g) {
    if (shown >= MAX) return;
    var a = g.acct || {};
    var where = [a.town, a.route, a.rep ? 'rep ' + a.rep : ''].filter(String).join(', ');
    lines.push((a.account || g.name) + (where ? ' (' + where + ')' : ''));
    g.items.forEach(function (h) {
      if (shown >= MAX) return;
      var t = when(h.at), by = h.by || 'Someone';
      var line;
      if (h.field === 'note') line = by + ' added a note: ' + clean_(h.after);
      else if (h.field === 'added') line = by + ' added this account.';
      else if (h.field === 'active') line = by + (clean_(h.after) === 'no' ? ' marked it closed or moved (hidden).' : ' brought it back to the main list.');
      else if (h.field === 'notes') line = by + ' edited the notes.';
      else line = by + ' changed ' + (LABELS[h.field] || h.field) + ': ' + (clean_(h.before) || '(blank)') + ' -> ' + (clean_(h.after) || '(blank)');
      lines.push('- ' + (t ? t + ' ' : '') + line);
      shown++;
    });
    lines.push('');
  });
  if (shown < rows.length) lines.push('...and ' + (rows.length - shown) + ' more changes in the History tab of the sheet.', '');
  var url = setting_('app_url');
  if (url) lines.push('Open the route notes app: ' + url);
  lines.push('You get this once a day because your name is in daily_summary in the Settings tab.');
  var day = Utilities.formatDate(now, tz, 'EEE, MMM d');
  var head = rows.length + (rows.length === 1 ? ' change' : ' changes') + ' on ' + groups.length + (groups.length === 1 ? ' account' : ' accounts');
  var ok = sendMail_({ to: to.join(','), subject: 'Route notes: ' + head + ', ' + day, body: head + ' since the last summary.\n\n' + lines.join('\n') }, to.length, false);
  if (ok) props.setProperty('summary_last', now.toISOString());
}

// Run this once from the Apps Script editor (pick it in the toolbar, press Run) to allow
// the script to send mail. It sends one test email to you and no one else.
function testAlertEmail() {
  var me = Session.getEffectiveUser().getEmail();
  MailApp.sendEmail({
    to: me,
    subject: 'Route notes: test email',
    body: 'Change emails from the route notes app are set up. Reps and route managers get them once their email is in the Users tab.',
    name: 'Route Notes'
  });
}

// ---- Supplier market work ----
// Supplier reps (Foundation, Rising Tide, Hobbs...) use the supplier page with their own supplier code.
// Each row in the Suppliers tab is one supplier: set active to no to shut that supplier out,
// or clear its code to get a new one made on the next load. Codes are never the team code.
// A visit is saved to the Supplier visits tab, shows on the account in the team app, and emails the
// account's rep with the route manager and always_copy names copied. Replies go to the supplier rep.

var SUP_MAX_WRONG = 10;
var SUP_LOCK_MINUTES = 60;
var SUP_LOCKED_MSG = 'Too many wrong supplier codes were tried, so the supplier page is paused for up to an hour. Try again later.';
var SUP_DAILY_VISITS = 40;
var VISIT_KINDS = ['Tasting', 'Placement', 'Staff training', 'Display or POS', 'Menu or tap list', 'Follow-up needed'];

function supplierHandle_(req) {
  try {
    if (supLockedNow_()) return out_({ ok: false, error: SUP_LOCKED_MSG });
    ensureSetup_();
    var sup = supplierByCode_(req.code);
    if (!sup) {
      if (String(req.code || '').trim()) noteWrongSupCode_();
      return out_({ ok: false, error: supLockedNow_() ? SUP_LOCKED_MSG : 'wrong_code' });
    }
    if (req.action === 'supplierLoad') return out_({ ok: true, data: supplierData_(sup) });
    if (req.action !== 'supplierVisit') return out_({ ok: false, error: 'Unknown action' });
    var p = req.payload || {};
    var lock = LockService.getScriptLock();
    var sent;
    lock.waitLock(20000);
    try {
      sent = addSupplierVisit_(sup, p);
      SpreadsheetApp.flush();
    } finally {
      lock.releaseLock();
    }
    var mailed = false;
    try { mailed = sendSupplierAlert_(sent); } catch (e) { console.log('Supplier email not sent: ' + e); }
    if (!mailed) { try { sheet_('Supplier visits').getRange(sent.row, head_('Supplier visits').indexOf('emailedTo') + 1).setValue('not sent'); } catch (e) {} }
    var data = supplierData_(sup);
    data.saved = { emailed: mailed, onList: !!sent.visit.accountId };
    return out_({ ok: true, data: data });
  } catch (err) {
    return out_({ ok: false, error: String(err && err.message || err) });
  }
}

function supLockedNow_() {
  var until = Number(PropertiesService.getScriptProperties().getProperty('sup_locked_until') || 0);
  return until > Date.now();
}

function noteWrongSupCode_() {
  var props = PropertiesService.getScriptProperties();
  var bucket = 'sup_wrong_' + Math.floor(Date.now() / 3600000);
  var all = props.getProperties();
  Object.keys(all).forEach(function (k) { if (k.indexOf('sup_wrong_') === 0 && k !== bucket) props.deleteProperty(k); });
  var n = Number(all[bucket] || 0) + 1;
  if (n >= SUP_MAX_WRONG) {
    props.setProperty('sup_locked_until', String(Date.now() + SUP_LOCK_MINUTES * 60000));
    props.setProperty('sup_last_lockout', new Date().toISOString());
    props.deleteProperty(bucket);
  } else {
    props.setProperty(bucket, String(n));
  }
}

// Run this from the Apps Script editor to end a supplier page lockout early.
function clearSupplierLockout() {
  PropertiesService.getScriptProperties().deleteProperty('sup_locked_until');
}

function isOn_(v) { return String(v || '').trim().toLowerCase() !== 'no'; }

// Gives every active supplier with no code a new 8-character code. Run it from the editor too, if you like.
function fillSupplierCodes_() {
  var sh = SpreadsheetApp.getActive().getSheetByName('Suppliers');
  if (!sh) return;
  var vals = sh.getDataRange().getValues();
  if (vals.length < 2) return;
  var head = vals[0].map(String), ci = head.indexOf('code'), ni = head.indexOf('supplier'), ai = head.indexOf('active');
  if (ci < 0 || ni < 0) return;
  var abc = 'ABCDEFGHJKMNPQRSTUVWXYZ23456789';
  for (var r = 1; r < vals.length; r++) {
    if (!String(vals[r][ni]).trim() || String(vals[r][ci]).trim() || (ai >= 0 && !isOn_(vals[r][ai]))) continue;
    var code = '';
    for (var i = 0; i < 8; i++) code += abc.charAt(Math.floor(Math.random() * abc.length));
    sh.getRange(r + 1, ci + 1).setValue(code);
  }
}
function makeSupplierCodes() { fillSupplierCodes_(); }

function supplierByCode_(code) {
  var c = String(code || '').trim().toUpperCase();
  if (c.length < 6) return null;
  var team = setting_('team_code').toUpperCase();
  return read_('Suppliers').filter(function (s) {
    var sc = String(s.code || '').trim().toUpperCase();
    return s.supplier && isOn_(s.active) && sc.length >= 6 && sc !== team && sc === c;
  })[0] || null;
}

function supKey_(v) { return String(v || '').trim().toLowerCase(); }

function supplierReps_(sup) {
  return read_('Supplier reps').filter(function (r) { return r.name && supKey_(r.supplier) === supKey_(sup.supplier); });
}

// What the supplier page gets: account names and towns to pick from, and its own rep names. Nothing else:
// no contacts, notes, routes, Pine State rep names or past visits (its own included). Suppliers can only submit.
function supplierData_(sup) {
  var accounts = read_('Accounts').filter(function (a) { return a.id && a.account && isOn_(a.active); })
    .map(function (a) { return { id: a.id, account: a.account, town: a.town || '' }; })
    .sort(function (x, y) { return x.account.toLowerCase() < y.account.toLowerCase() ? -1 : 1; });
  // One entry per account number (Bow Street on a beer route and a wine route shows once), else per name and town.
  var nums = {};
  read_('Accounts').forEach(function (a) { nums[a.id] = acctKey_(a.acctNo); });
  var seen = {}, unique = [];
  accounts.forEach(function (a) {
    var k = nums[a.id] ? 'n|' + nums[a.id] : supKey_(a.account) + '|' + supKey_(a.town);
    if (seen[k] === undefined) { seen[k] = unique.length; unique.push(a); return; }
    var cur = unique[seen[k]];
    if ((!cur.town && a.town) || (!!cur.town === !!a.town && a.account.length < cur.account.length)) unique[seen[k]] = a;
  });
  unique.sort(function (x, y) { return x.account.toLowerCase() < y.account.toLowerCase() ? -1 : 1; });
  var reps = supplierReps_(sup).filter(function (r) { return isOn_(r.active); })
    .map(function (r) { return { name: String(r.name).trim(), hasEmail: /@/.test(String(r.email || '')) }; });
  return { supplier: sup.supplier, reps: reps, selfAdd: isOn_(setting_('supplier_self_add')), kinds: VISIT_KINDS, accounts: unique };
}

function acctKey_(n) { return String(n || '').replace(/\s+/g, '').toUpperCase(); }

// The accounts a visit reaches: every active row with the same account number, or just this row when it has none.
// Of those, the ones on a route with the supplier's type (beer or wine); all of them when none match or a type is blank.
function visitTargets_(sup, acct) {
  var key = acctKey_(acct.acctNo);
  var group = key ? read_('Accounts').filter(function (a) { return isOn_(a.active) && acctKey_(a.acctNo) === key; }) : [acct];
  if (!group.some(function (a) { return a.id === acct.id; })) group.unshift(acct);
  var type = supKey_(sup.type);
  var rtype = {};
  read_('Routes').forEach(function (r) { rtype[supKey_(r.route)] = supKey_(r.type); });
  var match = (type === 'beer' || type === 'wine') ? group.filter(function (a) { return rtype[supKey_(a.route)] === type; }) : [];
  return { group: group, to: match.length ? match : group };
}

function uniq_(list) {
  var seen = {}, out = [];
  list.forEach(function (x) { var k = supKey_(x); if (k && !seen[k]) { seen[k] = true; out.push(String(x).trim()); } });
  return out;
}

function validEmail_(e) { return /^[^@\s,;<>]+@[^@\s,;<>]+\.[^@\s,;<>]+$/.test(String(e || '').trim()); }

function addSupplierVisit_(sup, p) {
  var name = clean_(p.repName).slice(0, 80);
  if (!name) throw new Error('Pick your name first.');
  var note = clean_(p.note).slice(0, 3000);
  if (!note) throw new Error('Type what happened on the visit.');
  var kinds = (Array.isArray(p.kinds) ? p.kinds : []).map(clean_).filter(function (k) { return VISIT_KINDS.indexOf(k) >= 0; });

  // Visit date: today or up to 60 days back.
  var tz = Session.getScriptTimeZone();
  var today = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd');
  var vd = clean_(p.visitDate) || today;
  if (!/^\d{4}-\d{2}-\d{2}$/.test(vd)) throw new Error('Pick the visit date.');
  var back = Utilities.formatDate(new Date(Date.now() - 60 * 86400000), tz, 'yyyy-MM-dd');
  if (vd > today) throw new Error('The visit date can not be in the future.');
  if (vd < back) throw new Error('Visits older than 60 days can not be logged here.');

  // The supplier rep: on the list, or added now when self-add is on.
  var repSheet = sheet_('Supplier reps');
  var rep = supplierReps_(sup).filter(function (r) { return supKey_(r.name) === supKey_(name); })[0];
  var given = clean_(p.repEmail);
  if (rep && !isOn_(rep.active)) throw new Error('That name is turned off. Ask Dan Toolan at Pine State.');
  if (!rep) {
    if (!isOn_(setting_('supplier_self_add'))) throw new Error('That name is not on the list. Ask Dan Toolan at Pine State to add you.');
    if (!validEmail_(given)) throw new Error('Type your work email so the Pine State rep can reply to you.');
    rep = { supplier: sup.supplier, name: name, email: given, active: 'yes', addedAt: now_() };
    append_('Supplier reps', rep);
  } else if (!validEmail_(rep.email)) {
    if (!validEmail_(given)) throw new Error('Type your work email so the Pine State rep can reply to you.');
    rep.email = given;
    writeRow_('Supplier reps', rep._row, rep);
  }

  // Count today's visits for this supplier.
  var todays = read_('Supplier visits').filter(function (v) {
    return supKey_(v.supplier) === supKey_(sup.supplier) && String(v.at).slice(0, 10) === new Date().toISOString().slice(0, 10);
  }).length;
  if (todays >= SUP_DAILY_VISITS) throw new Error('That is a lot of visits for one day. Try again tomorrow, or send them to Dan Toolan.');

  var acct = null, accountName = '', town = '';
  if (clean_(p.accountId)) {
    acct = read_('Accounts').filter(function (a) { return a.id === clean_(p.accountId) && isOn_(a.active); })[0];
    if (!acct) throw new Error('That account is no longer on the list. Pick it again.');
    accountName = acct.account; town = acct.town || '';
  } else {
    accountName = clean_(p.otherAccount).slice(0, 120);
    town = clean_(p.otherTown).slice(0, 60);
    if (!accountName) throw new Error('Pick the account, or type its name.');
  }

  var targets = acct ? visitTargets_(sup, acct) : { group: [], to: [] };
  var visit = {
    id: 'sv' + Utilities.getUuid().replace(/-/g, '').slice(0, 14), at: now_(), visitDate: vd,
    supplier: sup.supplier, supplierRep: String(rep.name).trim(), supplierEmail: String(rep.email).trim(),
    accountId: acct ? acct.id : '', account: accountName, town: town,
    route: uniq_(targets.to.map(function (a) { return a.route; })).join(', '),
    pineStateRep: uniq_(targets.to.map(function (a) { return a.rep; })).join(', '),
    kinds: kinds.join(', '), note: note, emailedTo: '',
    accountIds: targets.group.map(function (a) { return a.id; }).join(',')
  };
  var to = supplierRecipients_(visit, targets.to);
  visit.emailedTo = to.names.join(', ');
  append_('Supplier visits', visit);
  var row = sheet_('Supplier visits').getLastRow();
  append_('History', { at: visit.at, by: visit.supplierRep + ' (' + visit.supplier + ')', accountId: visit.accountId, account: visit.account,
    field: 'supplierVisit', before: '', after: (visit.kinds ? visit.kinds + ': ' : '') + note });
  return { visit: visit, row: row, to: to };
}

// To: the reps on the target accounts. Copied: their route managers and the always_copy names.
// An account not on the list goes to the alert_manager and always_copy names.
function supplierRecipients_(v, targets) {
  var byName = {};
  read_('Users').forEach(function (u) { if (u.name && isOn_(u.active)) byName[supKey_(u.name)] = String(u.email || '').trim(); });
  var routes = {};
  read_('Routes').forEach(function (r) { routes[supKey_(r.route)] = clean_(r.manager); });
  var fallback = setting_('alert_manager');
  targets = targets || [];
  var toNames = targets.map(function (a) { return a.rep; });
  var ccNames = (targets.length ? targets.map(function (a) { return routes[supKey_(a.route)] || fallback; }) : [fallback])
    .concat(setting_('always_copy').split(','));
  var seen = {}, res = { to: [], cc: [], names: [] };
  var add = function (n, list) {
    var k = supKey_(n);
    if (!k || seen[k]) return;
    seen[k] = true;
    var e = byName[k];
    if (e && validEmail_(e)) { res[list].push(e); res.names.push(String(n).trim()); }
  };
  toNames.forEach(function (n) { add(n, 'to'); });
  ccNames.forEach(function (n) { add(n, 'cc'); });
  if (!res.to.length && res.cc.length) { res.to = res.cc; res.cc = []; }
  return res;
}

function supplierBody_(v) {
  var where = [v.town, v.route].filter(String).join(', ');
  var first = String(v.supplierRep).split(' ')[0];
  var dateText = v.visitDate;
  try { dateText = Utilities.formatDate(new Date(v.visitDate + 'T12:00:00'), Session.getScriptTimeZone(), 'EEE, MMM d'); } catch (e) {}
  var lines = [v.supplierRep + ' from ' + v.supplier + ' logged market work at ' + v.account + (where ? ' (' + where + ')' : '') +
    (v.accountId ? '.' : '. This account is not on our route lists.'), ''];
  lines.push('Visit date: ' + dateText);
  if (v.kinds) lines.push('What happened: ' + v.kinds);
  lines.push('', v.note, '');
  lines.push('Reply to this email to answer ' + first + ' directly (' + v.supplierEmail + '). A quick thank-you for the market work goes a long way.');
  var url = setting_('app_url');
  if (url) lines.push('', 'It is also on the account in the route notes app: ' + url);
  lines.push('', 'You get this email because you are the rep or route manager for this account.');
  return lines.join('\n');
}

function sendSupplierAlert_(sent) {
  if (!isOn_(setting_('supplier_alerts'))) return false;
  var v = sent.visit, to = sent.to;
  var count = to.to.length + to.cc.length;
  if (!count) return false;
  var msg = {
    to: to.to.join(','),
    subject: 'Supplier visit: ' + v.supplier + ' at ' + v.account,
    body: supplierBody_(v),
    replyTo: v.supplierEmail
  };
  if (to.cc.length) msg.cc = to.cc.join(',');
  return sendMail_(msg, count, true);
}
