/**
 * Team Toolan Route Notes: Google Sheet back end.
 *
 * Paste this whole file into Extensions > Apps Script in the Route Notes sheet,
 * then Deploy > New deployment > Web app, Execute as: Me, Who has access: Anyone.
 * The app only answers when it is sent the team code kept in the Settings tab.
 * Everyone who has the code sees every route. Names set to "viewer" in the Users tab can read but not change anything.
 */

var SETTINGS = [
  ['team_code', '', 'Type a team code in column B, at least 4 characters. Everyone enters it once on their phone. Change it to lock out anyone who should no longer have access.'],
  ['app_url', '', 'The app link, for your own reference.'],
  ['imports_done', '', 'Filled in by the script. Lists route files it has already copied in, so it never copies one twice.'],
  ['email_alerts', 'yes', 'Type no to stop all change emails. When yes, a change to an account emails its rep and its route manager (not the person who made the change).'],
  ['alert_manager', 'Dan Toolan', 'Name from the Users tab who gets change emails for any route with no manager in the Routes tab.'],
  ['always_copy', 'Dan Toolan', 'Names from the Users tab, separated by commas, copied on every change email whatever the route (except their own changes).']
];

// Route files to copy into this sheet once (their Accounts and Routes tabs), the first time the app loads.
// Accounts whose id is already here are skipped. After the copy, the file isn't needed.
var IMPORTS = [
  { id: '156qb9si2_vSQ3xqWWakJMU3LetXLVGaTxXPCgFAkjL8', name: "Scott St. Louis route" }
];

var FIELDS = ['route', 'rep', 'account', 'acctNo', 'type', 'town', 'address', 'callDays', 'deliveryDays', 'eft',
  'contact1', 'contact1Role', 'contact1Phone', 'contact1Email', 'contact2', 'contact2Role', 'contact2Phone', 'contact2Email',
  'bestTime', 'notes'];

var TABS = {
  Accounts: ['id'].concat(FIELDS).concat(['active', 'updatedAt', 'updatedBy']),
  Routes: ['route', 'rep', 'about', 'manager'],
  Users: ['name', 'role', 'active', 'email'],
  History: ['at', 'by', 'accountId', 'account', 'field', 'before', 'after']
};

function doGet(e) { return handle_(e.parameter || {}); }

function doPost(e) {
  var body = {};
  try { body = JSON.parse(e.postData.contents || '{}'); } catch (err) { return out_({ ok: false, error: 'Bad request' }); }
  return handle_(body);
}

function handle_(req) {
  try {
    if (!checkCode_(req.code)) return out_({ ok: false, error: 'wrong_code' });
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
  var st = ss.getSheetByName('Settings');
  if (!st) { st = ss.insertSheet('Settings'); st.getRange(1, 1, 1, 3).setValues([['setting', 'value', 'what it does']]); }
  var have = st.getDataRange().getValues().map(function (r) { return String(r[0]).trim().toLowerCase(); });
  SETTINGS.forEach(function (row) { if (have.indexOf(row[0]) < 0) st.appendRow(row); });
  Object.keys(TABS).forEach(function (name) {
    var sh = sheet_(name);
    var want = TABS[name];
    var head = sh.getRange(1, 1, 1, Math.max(sh.getLastColumn(), 1)).getValues()[0].map(String);
    want.forEach(function (h) {
      if (head.indexOf(h) < 0) { sh.getRange(1, head.length + 1).setValue(h); head.push(h); }
    });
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
        done = (done ? done + ', ' : '') + imp.id;
        setSetting_('imports_done', done);
      } catch (err) { /* leave it for the next load */ }
    });
  } catch (err) {
  } finally { try { lock.releaseLock(); } catch (e) {} }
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
    history: read_('History').slice(-400).map(function (h) { delete h._row; return h; })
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
var DAILY_EMAIL_CAP = 80;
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
  var seen = {}, out = [];
  names.forEach(function (n) {
    var k = key(n);
    if (!k || seen[k] || k === key(al.by)) return;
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
  var to = alertRecipients_(al);
  if (!to.length) return;
  var props = PropertiesService.getScriptProperties();
  var day = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd');
  var used = props.getProperty('emails_' + day);
  used = used ? Number(used) : 0;
  if (used + to.length > DAILY_EMAIL_CAP) return;
  if (MailApp.getRemainingDailyQuota() < to.length + 5) return;
  MailApp.sendEmail({
    to: to.join(','),
    subject: 'Route notes: ' + al.acct.account + (al.kind === 'note' ? ' (new note)' : ' (updated)'),
    body: alertBody_(al),
    name: 'Team Toolan Route Notes'
  });
  props.setProperty('emails_' + day, String(used + to.length));
}

// Run this once from the Apps Script editor (pick it in the toolbar, press Run) to allow
// the script to send mail. It sends one test email to you and no one else.
function testAlertEmail() {
  var me = Session.getEffectiveUser().getEmail();
  MailApp.sendEmail({
    to: me,
    subject: 'Route notes: test email',
    body: 'Change emails from the route notes app are set up. Reps and route managers get them once their email is in the Users tab.',
    name: 'Team Toolan Route Notes'
  });
}
