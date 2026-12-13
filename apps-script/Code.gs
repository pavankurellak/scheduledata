/**
 * Rotary works job tracker: Google Sheet storage.
 * Paste this whole file into Extensions > Apps Script of the data sheet,
 * then Deploy > New deployment > Web app (Execute as: Me, Who has access: Anyone).
 * Copy the web app URL into the app (Settings > Google Sheet link).
 */
var TABS = { staff: 'Staff', jobs: 'Jobs', log: 'Status history', work: 'Work log', att: 'Attendance', set: 'Settings' };

function doGet() {
  return out_(loadAll_());
}

function doPost(e) {
  var lock = LockService.getScriptLock();
  lock.waitLock(25000);
  try {
    var body = JSON.parse(e.postData.contents || '{}');
    var ops = body.ops || [];
    for (var i = 0; i < ops.length; i++) apply_(ops[i]);
    SpreadsheetApp.flush();
    return out_({ ok: true, applied: ops.length });
  } catch (err) {
    return out_({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}

function out_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

function sheet_(name) {
  return SpreadsheetApp.getActiveSpreadsheet().getSheetByName(name);
}

function day_(v) {
  if (v instanceof Date) return Utilities.formatDate(v, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  return String(v || '');
}

function rows_(name) {
  var sh = sheet_(name), last = sh.getLastRow();
  if (last < 2) return [];
  return sh.getRange(2, 1, last - 1, sh.getLastColumn()).getValues();
}

function loadAll_() {
  var r = { ok: true, staff: {}, jobs: {}, att: {}, set: null };
  rows_(TABS.staff).forEach(function (x) { try { if (x[0]) r.staff[x[0]] = JSON.parse(x[8]); } catch (e) {} });
  rows_(TABS.jobs).forEach(function (x) { try { if (x[0]) r.jobs[x[0]] = JSON.parse(x[15]); } catch (e) {} });
  rows_(TABS.att).forEach(function (x) {
    var d = day_(x[0]);
    try { if (d && x[1]) { (r.att[d] = r.att[d] || { r: {} }).r[x[1]] = JSON.parse(x[11]); } } catch (e) {}
  });
  rows_(TABS.set).forEach(function (x) { if (x[0] === 'app') { try { r.set = JSON.parse(x[1]); } catch (e) {} } });
  return r;
}

/* Text format keeps dates, times and phone numbers exactly as the app sends them. */
function write_(sh, row, values) {
  var rg = sh.getRange(row, 1, values.length, values[0].length);
  rg.setNumberFormat('@');
  rg.setValues(values);
}

function upsert_(name, key, values) {
  var sh = sheet_(name), last = sh.getLastRow();
  if (last >= 2) {
    var ids = sh.getRange(2, 1, last - 1, 1).getValues();
    for (var i = 0; i < ids.length; i++) {
      if (String(ids[i][0]) === key) { write_(sh, i + 2, [values]); return; }
    }
  }
  write_(sh, last + 1, [values]);
}

/* Delete every row whose first column matches key, then append the new rows. */
function replace_(name, key, values, isDate) {
  var sh = sheet_(name), last = sh.getLastRow();
  if (last >= 2) {
    var ids = sh.getRange(2, 1, last - 1, 1).getValues();
    for (var i = ids.length - 1; i >= 0; i--) {
      var v = isDate ? day_(ids[i][0]) : String(ids[i][0]);
      if (v !== key) continue;
      var end = i;
      while (i > 0 && (isDate ? day_(ids[i - 1][0]) : String(ids[i - 1][0])) === key) i--;
      sh.deleteRows(i + 2, end - i + 1);
    }
  }
  if (values && values.length) write_(sh, sh.getLastRow() + 1, values);
}

function remove_(name, key) { replace_(name, key, [], false); }

function apply_(op) {
  var v = op.v || {};
  if (op.c === 'staff') {
    if (op.t === 'del') return remove_(TABS.staff, op.id);
    upsert_(TABS.staff, op.id, v.main.concat([JSON.stringify(op.d)]));
  } else if (op.c === 'jobs') {
    if (op.t === 'del') { remove_(TABS.jobs, op.id); remove_(TABS.log, op.id); remove_(TABS.work, op.id); return; }
    upsert_(TABS.jobs, op.id, v.main.concat([JSON.stringify(op.d)]));
    replace_(TABS.log, op.id, v.log || [], false);
    replace_(TABS.work, op.id, v.work || [], false);
  } else if (op.c === 'att') {
    replace_(TABS.att, op.id, op.t === 'del' ? [] : (v.rows || []), true);
  } else if (op.c === 'set') {
    upsert_(TABS.set, 'app', ['app', JSON.stringify(op.d)]);
  }
}
