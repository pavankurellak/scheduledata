/**
 * Rotary works job tracker: Google Sheet storage.
 * Paste this whole file into Extensions > Apps Script of the data sheet,
 * then Deploy > New deployment > Web app (Execute as: Me, Who has access: Anyone).
 * Copy the web app URL into the app (Settings > Google Sheet link).
 * Job card files are saved in Google Drive, in a folder named "Rotary Works Job Files",
 * one subfolder per job card. Anyone with a file's link can view it.
 */
var TABS = { staff: 'Staff', jobs: 'Jobs', log: 'Status history', work: 'Work log', att: 'Attendance', set: 'Settings' };

function doGet() {
  return out_(loadAll_());
}

function doPost(e) {
  var body0;
  try { body0 = JSON.parse(e.postData.contents || '{}'); } catch (err) { return out_({ ok: false, error: 'Bad request' }); }
  if (body0.file) {
    try { return out_(file_(body0.file)); } catch (err) { return out_({ ok: false, error: String(err && err.message || err) }); }
  }
  var lock = LockService.getScriptLock();
  lock.waitLock(25000);
  try {
    var body = body0;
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

/* ---------- Job card files (Google Drive) ---------- */
var FILES_FOLDER = 'Rotary Works Job Files';

function filesRoot_() {
  var p = PropertiesService.getScriptProperties(), id = p.getProperty('FILES_FOLDER');
  if (id) { try { var f = DriveApp.getFolderById(id); if (!f.isTrashed()) return f; } catch (e) {} }
  var it = DriveApp.getFoldersByName(FILES_FOLDER), root = it.hasNext() ? it.next() : DriveApp.createFolder(FILES_FOLDER);
  p.setProperty('FILES_FOLDER', root.getId());
  return root;
}

function jobFolder_(name) {
  var root = filesRoot_(), it = root.getFoldersByName(name);
  return it.hasNext() ? it.next() : root.createFolder(name);
}

function share_(file) {
  try { file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW); } catch (e) {}
}

/* Large files arrive in pieces of about 4 MB and are passed on to a Drive resumable upload. */
function file_(o) {
  var cache = CacheService.getScriptCache();
  if (o.a === 'ping') return { ok: true, files: true };
  if (o.a === 'start') {
    var folder = jobFolder_(String(o.job || 'Other').replace(/[\\\/]/g, '-'));
    var type = o.type || 'application/octet-stream';
    if (!o.size) { var f0 = folder.createFile(Utilities.newBlob('', type, o.name || 'file')); share_(f0); return { ok: true, done: true, id: f0.getId() }; }
    var res = UrlFetchApp.fetch('https://www.googleapis.com/upload/drive/v3/files?uploadType=resumable&supportsAllDrives=true', {
      method: 'post', contentType: 'application/json; charset=UTF-8',
      payload: JSON.stringify({ name: o.name || 'file', parents: [folder.getId()] }),
      headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken(), 'X-Upload-Content-Type': type, 'X-Upload-Content-Length': String(o.size) },
      muteHttpExceptions: true, followRedirects: false
    });
    if (res.getResponseCode() !== 200) throw new Error('Drive refused the upload (' + res.getResponseCode() + ')');
    var h = res.getAllHeaders(), loc = h.Location || h.location;
    var u = Utilities.getUuid();
    cache.put('up_' + u, loc, 21600);
    return { ok: true, u: u };
  }
  if (o.a === 'chunk') {
    var url = cache.get('up_' + o.u);
    if (!url) throw new Error('Upload expired, please try again');
    var r = UrlFetchApp.fetch(url, {
      method: 'put', contentType: 'application/octet-stream', payload: Utilities.base64Decode(o.data || ''),
      headers: { 'Content-Range': 'bytes ' + o.start + '-' + (o.end - 1) + '/' + o.total },
      muteHttpExceptions: true, followRedirects: false
    });
    var c = r.getResponseCode();
    if (c === 308) return { ok: true, next: true };
    if (c === 200 || c === 201) {
      var id = JSON.parse(r.getContentText()).id;
      share_(DriveApp.getFileById(id));
      cache.remove('up_' + o.u);
      return { ok: true, done: true, id: id };
    }
    throw new Error('Drive error ' + c);
  }
  if (o.a === 'del') { DriveApp.getFileById(o.id).setTrashed(true); return { ok: true }; }
  if (o.a === 'ren') { DriveApp.getFileById(o.id).setName(String(o.name || '')); return { ok: true }; }
  throw new Error('unknown file action');
}

/* Run this once from the editor after pasting, so Google asks for the Drive permission. */
function authorizeFiles() {
  filesRoot_();
  UrlFetchApp.fetch('https://www.googleapis.com/drive/v3/about?fields=user', { headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() } });
}
