/**
 * Team Toolan Draft Lines: Google Sheet back end.
 *
 * Paste this whole file into Extensions > Apps Script in the Draft Lines sheet,
 * then Deploy > New deployment > Web app, Execute as: Me, Who has access: Anyone.
 * The app only answers when it is sent the team code kept in the Settings tab.
 */

var TABS = {
  Accounts: ['id', 'name', 'city', 'supervisor', 'rep', 'gmName', 'gmRole', 'phone', 'email',
             'hours', 'notes', 'cleaningProvider', 'detailsUpdatedAt', 'detailsUpdatedBy'],
  Lines: ['id', 'accountId', 'item', 'units2026', 'units2025', 'type', 'addedBy', 'addedAt'],
  Services: ['id', 'accountId', 'date', 'tech', 'serviceType', 'serviceNotes', 'workOrderId'],
  WorkOrders: ['id', 'accountId', 'accountName', 'city', 'requestedBy', 'requestedAt', 'note', 'priority',
               'status', 'approvedBy', 'approvedAt', 'declinedBy', 'declinedAt', 'declineReason',
               'completedBy', 'completedAt'],
  Users: ['name', 'role', 'active'],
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
  var head = vals[0];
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
    accounts: read_('Accounts'),
    lines: read_('Lines'),
    services: read_('Services'),
    workOrders: read_('WorkOrders'),
    users: read_('Users'),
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
  var open = read_('WorkOrders').filter(function (w) {
    return w.accountId === p.accountId && (w.status === 'pending' || w.status === 'approved');
  });
  if (open.length) throw new Error('This account already has an open request');
  append_('WorkOrders', {
    id: uid_(), accountId: p.accountId, accountName: p.accountName, city: p.city,
    requestedBy: p.requestedBy, requestedAt: now_(), note: p.note,
    priority: p.priority === 'urgent' ? 'urgent' : 'normal', status: 'pending'
  });
}

function updateWorkOrder_(id, f) {
  var all = read_('WorkOrders');
  var hit = false;
  all.forEach(function (w) {
    if (w.id !== id) return;
    hit = true;
    if (f.status === 'approved') { w.status = 'approved'; w.approvedBy = f.by; w.approvedAt = now_(); }
    else if (f.status === 'declined') { w.status = 'declined'; w.declinedBy = f.by; w.declinedAt = now_(); w.declineReason = f.reason || ''; }
  });
  if (!hit) throw new Error('Work order not found');
  writeAll_('WorkOrders', all);
}

function logService_(p) {
  append_('Services', {
    id: uid_(), accountId: p.accountId, date: now_(), tech: p.tech,
    serviceType: p.serviceType || 'cleaning', serviceNotes: p.serviceNotes || '', workOrderId: p.workOrderId || ''
  });
  if (p.workOrderId) {
    var all = read_('WorkOrders');
    all.forEach(function (w) {
      if (w.id === p.workOrderId) { w.status = 'completed'; w.completedBy = p.tech; w.completedAt = now_(); }
    });
    writeAll_('WorkOrders', all);
  }
}
