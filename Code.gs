/**
 * Team Toolan Draft Lines: Google Sheet back end.
 *
 * Paste this whole file into Extensions > Apps Script in the Draft Lines sheet,
 * then Deploy > New deployment > Web app, Execute as: Me, Who has access: Anyone.
 * The app only answers when it is sent the team code kept in the Settings tab.
 *
 * Emails: the script can email people from your Gmail when something happens.
 * It only emails addresses typed into the sheet (Settings tab and the Users email column),
 * so nothing is sent until you fill those in.
 */

var SETTINGS = [
  ['team_code', '', 'Type a team code in column B, at least 4 characters. Everyone enters it once on their phone.'],
  ['service_email_to', '', 'Emails (comma separated) that get a note every time a service is logged.'],
  ['request_email_to', '', 'Emails (comma separated) that get a note when a rep requests a cleaning that needs approval.'],
  ['issue_email_to', '', 'Emails (comma separated) for draft issues that skip approval, like a foamy pour or a line down (for example Ricky and Matt).'],
  ['email_requester', 'yes', 'yes to email the rep who asked for a cleaning when it is approved, declined or done (uses the Users email column).'],
  ['email_account_rep', 'yes', 'yes to email the rep on the account when a service is logged there (uses the Users email column).'],
  ['daily_report_to', '', 'Emails (comma separated) for an end-of-day report of the services logged that day. Run setupDailyReport once to start it.'],
  ['app_url', '', 'The app link, added to the bottom of each email.'],
  ['new_item_email_to', '', 'Emails (comma separated) told when a rep puts a new beer on and asks for a clean line. Blank uses issue_email_to.'],
  ['tap_handle_email_to', '', 'Emails (comma separated) for tap handle requests. Blank uses issue_email_to.'],
  ['soda_email_to', '', 'Emails (comma separated) for Coca-Cola and soda service calls. Blank uses issue_email_to.'],
  ['monthly_report_to', '', 'Emails (comma separated) for the monthly cleaning report on the 1st, with a spreadsheet to check against iDig. Run setupMonthlyReport once to start it.']
];

var TABS = {
  Accounts: ['id', 'name', 'city', 'supervisor', 'rep', 'gmName', 'gmRole', 'phone', 'email',
             'hours', 'notes', 'cleaningProvider', 'detailsUpdatedAt', 'detailsUpdatedBy'],
  Lines: ['id', 'accountId', 'item', 'units2026', 'units2025', 'type', 'addedBy', 'addedAt'],
  Services: ['id', 'accountId', 'date', 'tech', 'serviceType', 'serviceNotes', 'workOrderId'],
  WorkOrders: ['id', 'accountId', 'accountName', 'city', 'requestedBy', 'requestedAt', 'note', 'priority',
               'status', 'approvedBy', 'approvedAt', 'declinedBy', 'declinedAt', 'declineReason',
               'completedBy', 'completedAt', 'issueType', 'tap', 'item', 'replacing'],
  Users: ['name', 'role', 'active', 'email'],
  Cities: ['city']
};

function doGet(e) {
  return handle_(e.parameter || {});
}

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

    var lock = LockService.getScriptLock();
    lock.waitLock(20000);
    try {
      var p = req.payload || {};
      if (action === 'setLines') setLines_(p.accountId, p.lines || [], p.by);
      else if (action === 'saveDetails') saveDetails_(p.accountId, p.details || {}, p.by);
      else if (action === 'createWorkOrder') createWorkOrder_(p);
      else if (action === 'updateWorkOrder') updateWorkOrder_(p.id, p.fields || {});
      else if (action === 'logService') logService_(p);
      else if (action === 'newItem') newItem_(p);
      else return out_({ ok: false, error: 'Unknown action' });
      SpreadsheetApp.flush();
    } finally {
      lock.releaseLock();
    }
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
  var sh = SpreadsheetApp.getActive().getSheetByName('Settings');
  if (!sh) return false;
  var rows = sh.getDataRange().getValues();
  for (var i = 0; i < rows.length; i++) {
    if (String(rows[i][0]).trim().toLowerCase() === 'team_code') {
      var real = String(rows[i][1]).trim();
      return real.length >= 4 && String(code || '').trim() === real;
    }
  }
  return false;
}

// Adds any missing Settings rows and the Users email column, without touching what is there.
function ensureSetup_() {
  var ss = SpreadsheetApp.getActive();
  var st = ss.getSheetByName('Settings');
  if (!st) { st = ss.insertSheet('Settings'); st.getRange(1, 1, 1, 3).setValues([['setting', 'value', 'what it does']]); }
  var have = st.getDataRange().getValues().map(function (r) { return String(r[0]).trim().toLowerCase(); });
  SETTINGS.forEach(function (row) { if (have.indexOf(row[0]) < 0) st.appendRow(row); });
  // Add any column a newer version of the app needs, in its place, leaving data where it is.
  Object.keys(TABS).forEach(function (name) {
    var sh = ss.getSheetByName(name);
    if (!sh) return;
    var want = TABS[name];
    var head = sh.getRange(1, 1, 1, Math.max(sh.getLastColumn(), want.length)).getValues()[0].map(String);
    if (want.every(function (h, i) { return head[i] === h; })) return;
    want.forEach(function (h, i) {
      var cur = String(sh.getRange(1, i + 1).getValue());
      if (cur === h) return;
      if (cur !== '') sh.insertColumnBefore(i + 1);
      sh.getRange(1, i + 1).setValue(h);
    });
  });
}

var ISSUE_LABEL = { cleaning: 'Line cleaning', foamy: 'Foamy or slow pour', line_down: 'Line down', gas: 'Gas or CO2 problem',
  new_line: 'New line or tap', remove_line: 'Remove a line', other: 'Other draft issue',
  new_item: 'New beer going on, clean the line', tap_handle: 'Tap handle request', soda: 'Coca-Cola or soda service' };

// Requests that can be open more than once at the same account.
var MULTI_OPEN = { new_item: true, tap_handle: true };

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

function read_(name) {
  var sh = sheet_(name);
  var vals = sh.getDataRange().getValues();
  if (vals.length < 2) return [];
  var head = vals[0].map(String);
  var rows = [];
  for (var r = 1; r < vals.length; r++) {
    var o = {}, empty = true;
    for (var c = 0; c < head.length; c++) {
      var v = vals[r][c];
      if (v instanceof Date) v = v.toISOString();
      o[head[c]] = v;
      if (v !== '' && v !== null) empty = false;
    }
    if (!empty) rows.push(o);
  }
  return rows;
}

function writeAll_(name, rows) {
  var sh = sheet_(name);
  var head = TABS[name];
  var last = sh.getLastRow();
  if (last > 1) sh.getRange(2, 1, last - 1, head.length).clearContent();
  if (!rows.length) return;
  var grid = rows.map(function (o) { return head.map(function (h) { return cell_(o[h]); }); });
  sh.getRange(2, 1, grid.length, head.length).setValues(grid);
}

function append_(name, obj) {
  var head = TABS[name];
  sheet_(name).appendRow(head.map(function (h) { return cell_(obj[h]); }));
}

// Keep typed text as plain text so nothing a user types runs as a formula.
function cell_(v) {
  if (v === undefined || v === null) return '';
  if (typeof v === 'string' && /^[=+\-@]/.test(v)) return "'" + v;
  return v;
}

function uid_() { return Utilities.getUuid(); }
function now_() { return new Date().toISOString(); }

function loadAll_() {
  return {
    version: 2,
    accounts: read_('Accounts'),
    lines: read_('Lines'),
    services: read_('Services'),
    workOrders: read_('WorkOrders'),
    users: read_('Users').map(function (u) { return { name: u.name, role: u.role, active: u.active }; }),
    cities: read_('Cities').map(function (r) { return r.city; })
  };
}

function setLines_(accountId, lines, by) {
  if (!accountId) throw new Error('No account');
  var all = read_('Lines');
  var keep = all.filter(function (l) { return l.accountId !== accountId; });
  var old = {};
  all.forEach(function (l) { if (l.accountId === accountId) old[l.id] = l; });
  lines.forEach(function (l) {
    var prev = l.id && old[l.id];
    keep.push({
      id: prev ? prev.id : uid_(),
      accountId: accountId,
      item: String(l.item || '').toUpperCase().trim(),
      units2026: Number(l.units2026) || 0,
      units2025: Number(l.units2025) || 0,
      type: l.type === 'Permanent' ? 'Permanent' : 'Rotating',
      addedBy: prev ? prev.addedBy : (by || ''),
      addedAt: prev ? prev.addedAt : now_()
    });
  });
  writeAll_('Lines', keep.filter(function (l) { return l.item; }));
}

function saveDetails_(accountId, d, by) {
  var all = read_('Accounts');
  var found = false;
  all.forEach(function (a) {
    if (a.id !== accountId) return;
    found = true;
    ['gmName', 'gmRole', 'phone', 'email', 'notes', 'cleaningProvider'].forEach(function (k) { a[k] = d[k] || ''; });
    a.hours = d.hours ? JSON.stringify(d.hours) : '';
    a.detailsUpdatedAt = now_();
    a.detailsUpdatedBy = by || '';
  });
  if (!found) throw new Error('Account not found');
  writeAll_('Accounts', all);
}

function createWorkOrder_(p) {
  var type = ISSUE_LABEL[p.issueType] ? p.issueType : 'cleaning';
  var open = read_('WorkOrders').filter(function (w) {
    return w.accountId === p.accountId && (w.status === 'pending' || w.status === 'approved') && (w.issueType || 'cleaning') === type;
  });
  if (open.length && !MULTI_OPEN[type]) throw new Error('This account already has an open ' + ISSUE_LABEL[type].toLowerCase() + ' request');
  // Cleanings wait for a manager's approval; every other issue goes straight to draft service.
  var wo = {
    id: uid_(), accountId: p.accountId, accountName: p.accountName, city: p.city,
    requestedBy: p.requestedBy, requestedAt: now_(), note: p.note || '',
    priority: p.priority === 'urgent' ? 'urgent' : 'normal', status: type === 'cleaning' ? 'pending' : 'approved',
    issueType: type, tap: p.tap || '', item: p.item || '', replacing: p.replacing || ''
  };
  append_('WorkOrders', wo);
  safe_(function () { mailRequest_(wo); });
  return wo;
}

// A rep puts a new beer on at an account: the beer goes on the account's taps, the beer it replaces
// comes off, and (if asked) draft service gets a request to clean the line before it goes on.
function newItem_(p) {
  var item = String(p.item || '').toUpperCase().trim();
  if (!p.accountId || !item) throw new Error('Pick the account and the beer');
  var a = account_(p.accountId);
  if (!a.id) throw new Error('Account not found');
  var all = read_('Lines');
  var replaced = '';
  var keep = all.filter(function (l) {
    if (l.accountId === p.accountId && p.replacingId && l.id === p.replacingId) { replaced = l.item; return false; }
    return true;
  });
  var already = keep.some(function (l) { return l.accountId === p.accountId && String(l.item).toUpperCase().trim() === item; });
  if (!already) {
    keep.push({ id: uid_(), accountId: p.accountId, item: item, units2026: 0, units2025: 0,
      type: p.type === 'Permanent' ? 'Permanent' : 'Rotating', addedBy: p.by || '', addedAt: now_() });
  }
  writeAll_('Lines', keep);
  if (p.requestClean) {
    createWorkOrder_({ accountId: a.id, accountName: a.name, city: a.city, requestedBy: p.by, note: p.note || '',
      priority: p.priority, issueType: 'new_item', item: item, replacing: replaced, tap: replaced });
  }
}

function updateWorkOrder_(id, f) {
  var all = read_('WorkOrders');
  var hit = false;
  all.forEach(function (w) {
    if (w.id !== id) return;
    hit = true;
    if (f.status === 'approved') { w.status = 'approved'; w.approvedBy = f.by; w.approvedAt = now_(); }
    else if (f.status === 'declined') { w.status = 'declined'; w.declinedBy = f.by; w.declinedAt = now_(); w.declineReason = f.reason || ''; }
    // Tap handle and soda requests are closed without logging a draft line service,
    // so they don't reset an account's cleaning clock.
    else if (f.status === 'completed') { w.status = 'completed'; w.completedBy = f.by; w.completedAt = now_(); }
  });
  if (!hit) throw new Error('Work order not found');
  writeAll_('WorkOrders', all);
  var w = all.filter(function (x) { return x.id === id; })[0];
  safe_(function () { mailDecision_(w); });
}

function logService_(p) {
  var svc = {
    id: uid_(), accountId: p.accountId, date: now_(), tech: p.tech,
    serviceType: p.serviceType || 'cleaning', serviceNotes: p.serviceNotes || '', workOrderId: p.workOrderId || ''
  };
  append_('Services', svc);
  var wo = null;
  if (p.workOrderId) {
    var all = read_('WorkOrders');
    all.forEach(function (w) {
      if (w.id === p.workOrderId) { w.status = 'completed'; w.completedBy = p.tech; w.completedAt = now_(); wo = w; }
    });
    writeAll_('WorkOrders', all);
  }
  safe_(function () { mailService_(svc, wo); });
}

/* ---------- Emails ---------- */

var TYPE_LABEL = { cleaning: 'Line cleaning', repair: 'Repair', install: 'New install', inspection: 'Inspection', other: 'Service' };

function safe_(fn) { try { fn(); } catch (err) { console.error('Email not sent: ' + err); } }

function list_(key) {
  return setting_(key).split(/[,;\s]+/).filter(function (x) { return /@/.test(x); });
}

function userEmail_(name) {
  var n = String(name || '').trim().toLowerCase();
  if (!n) return '';
  var u = read_('Users').filter(function (x) { return String(x.name).trim().toLowerCase() === n && String(x.active).toLowerCase() !== 'no'; })[0];
  return u && /@/.test(String(u.email)) ? String(u.email).trim() : '';
}

function yes_(key) { return /^y/i.test(setting_(key)); }

function when_(iso) {
  return Utilities.formatDate(new Date(iso), Session.getScriptTimeZone(), "EEE MMM d 'at' h:mm a");
}

function send_(to, subject, lines) {
  var uniq = [];
  to.forEach(function (a) { a = String(a).trim(); if (a && uniq.indexOf(a.toLowerCase()) < 0) uniq.push(a.toLowerCase()); });
  if (!uniq.length) return;
  var url = setting_('app_url');
  var body = lines.filter(function (l) { return l !== null; }).join('\n') + (url ? '\n\nOpen the app: ' + url : '');
  MailApp.sendEmail({ to: uniq.join(','), subject: subject, body: body, name: 'Team Toolan Draft Lines' });
}

function account_(id) { return read_('Accounts').filter(function (a) { return a.id === id; })[0] || {}; }

function mailService_(svc, wo) {
  var a = account_(svc.accountId);
  var to = list_('service_email_to');
  if (yes_('email_account_rep')) to.push(userEmail_(a.rep));
  if (wo && yes_('email_requester')) to.push(userEmail_(wo.requestedBy));
  var label = TYPE_LABEL[svc.serviceType] || 'Service';
  send_(to, label + ' done: ' + a.name + ' (' + a.city + ')', [
    svc.tech + ' logged ' + label.toLowerCase() + ' at ' + a.name + ' in ' + a.city + ' on ' + when_(svc.date) + '.',
    svc.serviceNotes ? '\nNotes: ' + svc.serviceNotes : null,
    wo ? '\nThis finishes the ' + (ISSUE_LABEL[wo.issueType] || 'Line cleaning').toLowerCase() + ' request ' + wo.requestedBy + ' made on ' + when_(wo.requestedAt) + ': "' + wo.note + '"' : null,
    a.rep ? '\nRep on the account: ' + a.rep : null
  ]);
}

function routed_(key) {
  var to = list_(key);
  return to.length ? to : list_('issue_email_to');
}

function mailRequest_(wo) {
  var urgent = wo.priority === 'urgent' ? 'URGENT ' : '';
  if (wo.issueType === 'new_item') {
    send_(routed_('new_item_email_to'), urgent + 'New beer going on, clean the line: ' + wo.accountName + ' (' + wo.city + ')', [
      wo.requestedBy + ' is putting ' + wo.item + ' on at ' + wo.accountName + ' in ' + wo.city + ' and asked for a clean line first.',
      wo.replacing ? '\nIt replaces: ' + wo.replacing : null,
      wo.note ? '\nNotes: ' + wo.note : null,
      '\nIt is on the Open list of the Work Orders tab in the app.'
    ]);
    return;
  }
  if (wo.issueType === 'tap_handle') {
    send_(routed_('tap_handle_email_to'), urgent + 'Tap handle request: ' + wo.accountName + ' (' + wo.city + ')', [
      wo.requestedBy + ' asked for a tap handle at ' + wo.accountName + ' in ' + wo.city + '.',
      wo.tap ? '\nBeer: ' + wo.tap : null,
      '\nDetails: ' + wo.note,
      '\nIt is on the Open list of the Work Orders tab in the app.'
    ]);
    return;
  }
  if (wo.issueType === 'soda') {
    send_(routed_('soda_email_to'), urgent + 'Coca-Cola service call: ' + wo.accountName + ' (' + wo.city + ')', [
      wo.requestedBy + ' asked for a Coca-Cola or soda service call at ' + wo.accountName + ' in ' + wo.city + '.',
      '\nWhat is going on: ' + wo.note,
      '\nIt is on the Open list of the Work Orders tab in the app.'
    ]);
    return;
  }
  if (wo.issueType && wo.issueType !== 'cleaning') {
    var label = ISSUE_LABEL[wo.issueType];
    send_(list_('issue_email_to'), (wo.priority === 'urgent' ? 'URGENT draft issue: ' : 'Draft issue: ') + label + ' at ' + wo.accountName + ' (' + wo.city + ')', [
      wo.requestedBy + ' reported ' + label.toLowerCase() + ' at ' + wo.accountName + ' in ' + wo.city + '.',
      wo.tap ? '\nTap: ' + wo.tap : null,
      '\nWhat is going on: ' + wo.note,
      '\nIt is on the Open list of the Work Orders tab in the app.'
    ]);
    return;
  }
  send_(list_('request_email_to'), (wo.priority === 'urgent' ? 'URGENT cleaning request: ' : 'Cleaning request to approve: ') + wo.accountName + ' (' + wo.city + ')', [
    wo.requestedBy + ' asked for a line cleaning at ' + wo.accountName + ' in ' + wo.city + '.',
    '\nReason: ' + wo.note,
    '\nApprove or decline it on the Work Orders tab of the app.'
  ]);
}

function mailDecision_(w) {
  if (!w || !yes_('email_requester')) return;
  var to = [userEmail_(w.requestedBy)];
  if (w.status === 'approved') {
    send_(to, 'Cleaning approved: ' + w.accountName, [
      w.approvedBy + ' approved your cleaning request for ' + w.accountName + ' in ' + w.city + '. It is now waiting for a tech visit.'
    ]);
  } else if (w.status === 'completed') {
    var label = ISSUE_LABEL[w.issueType] || 'Request';
    send_(to, label + ' done: ' + w.accountName, [
      w.completedBy + ' marked your ' + label.toLowerCase() + ' for ' + w.accountName + ' in ' + w.city + ' as done.'
    ]);
  } else if (w.status === 'declined') {
    send_(to, 'Cleaning request declined: ' + w.accountName, [
      w.declinedBy + ' declined your cleaning request for ' + w.accountName + ' in ' + w.city + '.',
      w.declineReason ? '\nReason: ' + w.declineReason : null
    ]);
  }
}

/* ---------- End-of-day report (optional) ---------- */

// Run this once from the Apps Script editor to send the daily report at about 5 PM each day.
function setupDailyReport() {
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === 'sendDailyReport') ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('sendDailyReport').timeBased().everyDays(1).atHour(17).create();
}

function sendDailyReport() {
  var to = list_('daily_report_to');
  if (!to.length) return;
  var tz = Session.getScriptTimeZone();
  var today = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd');
  var accts = {};
  read_('Accounts').forEach(function (a) { accts[a.id] = a; });
  var list = read_('Services').filter(function (s) { return Utilities.formatDate(new Date(s.date), tz, 'yyyy-MM-dd') === today; });
  if (!list.length) return;
  var lines = [list.length + ' service' + (list.length === 1 ? '' : 's') + ' logged today.', ''];
  list.forEach(function (s) {
    var a = accts[s.accountId] || {};
    lines.push('- ' + (TYPE_LABEL[s.serviceType] || 'Service') + ': ' + a.name + ' (' + a.city + '), ' +
      Utilities.formatDate(new Date(s.date), tz, 'h:mm a') + ', by ' + s.tech + (s.serviceNotes ? '. ' + s.serviceNotes : ''));
  });
  send_(to, 'Draft service report for ' + Utilities.formatDate(new Date(), tz, 'EEE MMM d'), lines);
}

/* ---------- Monthly cleaning report (optional) ---------- */

// Run this once from the Apps Script editor to email last month's cleaning report on the 1st of each month.
function setupMonthlyReport() {
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === 'sendMonthlyReport') ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('sendMonthlyReport').timeBased().onMonthDay(1).atHour(7).create();
}

// One row per account for a month, to check against the iDig report.
function monthRows_(year, month) {
  var tz = Session.getScriptTimeZone();
  var key = year + '-' + ('0' + (month + 1)).slice(-2);
  var inMonth = function (iso) { return iso && Utilities.formatDate(new Date(iso), tz, 'yyyy-MM') === key; };
  var end = new Date(year, month + 1, 1);
  var lines = {}, svc = {}, wos = {};
  read_('Lines').forEach(function (l) { (lines[l.accountId] = lines[l.accountId] || []).push(l); });
  read_('Services').forEach(function (s) { (svc[s.accountId] = svc[s.accountId] || []).push(s); });
  read_('WorkOrders').forEach(function (w) { (wos[w.accountId] = wos[w.accountId] || []).push(w); });
  var head = ['Account', 'City', 'Rep', 'Supervisor', 'Taps', 'Permanent', 'Rotating', 'Cleanings this month',
    'Other services this month', 'Last cleaning', 'Days since last cleaning', 'New beers put on this month', 'Open requests'];
  var rows = read_('Accounts').map(function (a) {
    var ls = lines[a.id] || [], ss = svc[a.id] || [], ws = wos[a.id] || [];
    var perm = ls.filter(function (l) { return l.type === 'Permanent'; }).length;
    var cleans = ss.filter(function (s) { return (s.serviceType || 'cleaning') === 'cleaning'; });
    var last = cleans.filter(function (s) { return new Date(s.date) < end; })
      .map(function (s) { return new Date(s.date); }).sort(function (x, y) { return y - x; })[0];
    return [a.name, a.city, a.rep, a.supervisor, ls.length, perm, ls.length - perm,
      cleans.filter(function (s) { return inMonth(s.date); }).length,
      ss.filter(function (s) { return (s.serviceType || 'cleaning') !== 'cleaning' && inMonth(s.date); }).length,
      last ? Utilities.formatDate(last, tz, 'yyyy-MM-dd') : '',
      last ? Math.floor((Math.min(end, new Date()) - last) / 86400000) : '',
      ws.filter(function (w) { return w.issueType === 'new_item' && inMonth(w.requestedAt); }).length,
      ws.filter(function (w) { return w.status === 'pending' || w.status === 'approved'; }).length];
  });
  rows.sort(function (x, y) { return String(x[1]).localeCompare(String(y[1])) || String(x[0]).localeCompare(String(y[0])); });
  return [head].concat(rows);
}

function csv_(rows) {
  return rows.map(function (r) {
    return r.map(function (v) { v = String(v === null || v === undefined ? '' : v); return /[",\n]/.test(v) ? '"' + v.replace(/"/g, '""') + '"' : v; }).join(',');
  }).join('\n');
}

function sendMonthlyReport() {
  var to = list_('monthly_report_to');
  if (!to.length) return;
  var tz = Session.getScriptTimeZone();
  var now = new Date();
  var first = new Date(now.getFullYear(), now.getMonth() - 1, 1);
  var rows = monthRows_(first.getFullYear(), first.getMonth());
  var body = rows.slice(1);
  var name = Utilities.formatDate(first, tz, 'MMMM yyyy');
  var cleaned = body.filter(function (r) { return r[7] > 0; }).length;
  var cleanings = body.reduce(function (s, r) { return s + r[7]; }, 0);
  var withTaps = body.filter(function (r) { return r[4] > 0; });
  var stale = withTaps.filter(function (r) { return r[10] === '' || r[10] > 60; }).length;
  var newBeers = body.reduce(function (s, r) { return s + r[11]; }, 0);
  var uniq = [];
  to.forEach(function (a) { a = String(a).trim().toLowerCase(); if (a && uniq.indexOf(a) < 0) uniq.push(a); });
  MailApp.sendEmail({
    to: uniq.join(','), name: 'Team Toolan Draft Lines',
    subject: 'Draft cleaning report for ' + name,
    body: [
      'Draft cleaning report for ' + name + '.',
      '',
      cleanings + ' cleaning' + (cleanings === 1 ? '' : 's') + ' at ' + cleaned + ' of ' + withTaps.length + ' accounts with taps.',
      stale + ' accounts with taps have gone more than 60 days without a cleaning, or have none logged.',
      newBeers + ' new beer' + (newBeers === 1 ? '' : 's') + ' put on with a clean-line request.',
      '',
      'The attached spreadsheet has one row per account, to check against the iDig report.'
    ].join('\n') + (setting_('app_url') ? '\n\nOpen the app: ' + setting_('app_url') : ''),
    attachments: [Utilities.newBlob(csv_(rows), 'text/csv', 'Draft cleaning ' + Utilities.formatDate(first, tz, 'yyyy-MM') + '.csv')]
  });
}

/* ---------- One-time import of a new draft report ---------- */

// Run importPreview once from the Apps Script editor to replace the Accounts, Lines and Cities tabs
// with the ones in the preview sheet built from the Draft App Master Report.
// Services and WorkOrders are not touched. Account details already typed in (GM, phone, hours, notes)
// are kept for every account that is still on the list, and taps added in the app are kept too.
var PREVIEW_ID = '1w7kPfhEeyogoYbveRe3Gf6SD5sgYpNpe6yRMd4eXq7M';

function importPreview() {
  var src = SpreadsheetApp.openById(PREVIEW_ID);
  function rows(name) {
    var sh = src.getSheetByName(name);
    if (!sh) throw new Error('The preview has no ' + name + ' tab, so nothing was changed.');
    var vals = sh.getDataRange().getValues();
    var head = vals[0].map(String);
    return vals.slice(1).filter(function (r) { return String(r[0]) !== ''; }).map(function (r) {
      var o = {};
      head.forEach(function (h, i) { o[h] = r[i]; });
      return o;
    });
  }
  var newA = rows('Accounts'), newL = rows('Lines'), newC = rows('Cities');
  if (newA.length < 100 || newL.length < 500 || newC.length < 10) {
    throw new Error('The preview looks incomplete, so nothing was changed.');
  }

  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    var oldA = {};
    read_('Accounts').forEach(function (a) { oldA[a.id] = a; });
    var details = ['gmName', 'gmRole', 'phone', 'email', 'hours', 'notes', 'cleaningProvider',
                   'detailsUpdatedAt', 'detailsUpdatedBy'];
    var keep = {};
    var accounts = newA.map(function (a) {
      var o = { id: a.id, name: a.name, city: a.city, supervisor: a.supervisor, rep: a.rep };
      var old = oldA[a.id] || {};
      details.forEach(function (k) { o[k] = old[k] || ''; });
      keep[a.id] = true;
      return o;
    });

    var have = {};
    newL.forEach(function (l) { have[l.accountId + '||' + l.item] = true; });
    var added = read_('Lines').filter(function (l) {
      return l.addedBy && keep[l.accountId] && !have[l.accountId + '||' + l.item];
    });

    writeAll_('Accounts', accounts);
    writeAll_('Lines', newL.concat(added));
    writeAll_('Cities', newC);
    SpreadsheetApp.flush();
    Logger.log('Done: ' + accounts.length + ' accounts, ' + (newL.length + added.length) + ' taps (' +
      added.length + ' added in the app kept), ' + newC.length + ' cities.');
  } finally {
    lock.releaseLock();
  }
}
