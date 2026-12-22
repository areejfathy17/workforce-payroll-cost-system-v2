/**
 * Central supervisor entry system (Web App).
 * One spreadsheet, hidden/protected tabs, one private link per supervisor (?k=secret).
 * Master data (supervisors / workers / projects) comes from Excel through CSV files
 * placed in a Google Drive folder (button "Sync with form" in the workbook).
 *
 * Tabs (created by setup()):
 *   Config   : B1 month (yyyy-mm), B2 Drive folder id, B3 web app url, B4 Log export sheet id, B5 holidays (comma separated yyyy-mm-dd)
 *   Sups     : code | name | dept | secret
 *   Workers  : code | name | supCode | defaultProject | active
 *   Projects : code | name | status
 *   Entries  : date | workerCode | status | project | ot | supCode | enteredAt   (exceptions only)
 *   Log      : Date | WorkerCode | DayType | CCCode | OTHours | SupCode      (read by Excel import)
 */
var STATUSES = ['عمل', 'غياب', 'إجازة مرضية', 'إصابة عمل', 'إجازة سنوية', 'استقالة', 'عيد'];
var FRIDAY = 'جمعة', WORK = 'عمل', MAX_OT = 6;

function ss_() { return SpreadsheetApp.getActive(); }
function cfg_(cell) { return String(ss_().getSheetByName('Config').getRange(cell).getDisplayValue()).trim(); }

/* ---------- one-time setup (run once from the editor) ---------- */
function setup() {
  var ss = ss_();
  var defs = {
    Config: [['month', '2026-03'], ['drive folder id', ''], ['web app url', '']],
    Sups: [['code', 'name', 'dept', 'secret']],
    Workers: [['code', 'name', 'supCode', 'defaultProject', 'active']],
    Projects: [['code', 'name', 'status']],
    Entries: [['date', 'workerCode', 'status', 'project', 'ot', 'supCode', 'enteredAt']],
    Log: [['Date', 'WorkerCode', 'DayType', 'CCCode', 'OTHours', 'SupCode']]
  };
  Object.keys(defs).forEach(function (n) {
    var s = ss.getSheetByName(n) || ss.insertSheet(n);
    if (s.getLastRow() === 0) s.getRange(1, 1, defs[n].length, defs[n][0].length).setValues(defs[n]);
    s.getRange(1, 1, 1, defs[n][0].length).setFontWeight('bold');
    s.getRange(1, 1, s.getMaxRows(), Math.max(6, defs[n][0].length)).setNumberFormat('@');
    s.hideSheet && n !== 'Log' && s.hideSheet();
  });
  var first = ss.getSheets()[0];
  if (first.getName() === 'Sheet1' || first.getName() === 'Sheet 1') ss.deleteSheet(first);
  ScriptApp.getProjectTriggers().forEach(function (t) { ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('syncFromDrive').timeBased().everyMinutes(10).create();
  SpreadsheetApp.getUi && 0;
}

/* ---------- sync master data from Excel CSVs ---------- */
function syncFromDrive() {
  var id = cfg_('B2'); if (!id) return 'no folder';
  var folder = DriveApp.getFolderById(id), ss = ss_();
  var changed = false;
  [['supervisors.csv', 'Sups'], ['workers.csv', 'Workers'], ['projects.csv', 'Projects']].forEach(function (p) {
    var it = folder.getFilesByName(p[0]); if (!it.hasNext()) return;
    var f = it.next(), key = 'ts_' + p[0];
    var props = PropertiesService.getScriptProperties();
    if (props.getProperty(key) === String(f.getLastUpdated().getTime())) return;
    var rows = Utilities.parseCsv(f.getBlob().getDataAsString('UTF-8').replace(/^\uFEFF/, ''));
    rows.shift(); // header
    rows = rows.filter(function (r) { return String(r[0]).trim() !== ''; });
    var s = ss.getSheetByName(p[1]);
    if (p[1] === 'Sups') {
      var old = {}; s.getRange(2, 1, Math.max(s.getLastRow() - 1, 1), 4).getValues().forEach(function (r) { if (r[0]) old[r[0]] = r[3]; });
      rows = rows.map(function (r) { return [r[0], r[1], r[2], old[r[0]] || newSecret_()]; });
    }
    var w = p[1] === 'Sups' ? 4 : p[1] === 'Workers' ? 5 : 3;
    rows = rows.map(function (r) { var o = r.slice(0, w); while (o.length < w) o.push(''); return o; });
    s.getRange(2, 1, Math.max(s.getLastRow() - 1, 1), w).clearContent();
    if (rows.length) s.getRange(2, 1, rows.length, w).setNumberFormat('@').setValues(rows);
    props.setProperty(key, String(f.getLastUpdated().getTime()));
    changed = true;
  });
  if (changed) { writeLinksCsv_(folder); rebuildLog(); }
  return changed ? 'synced' : 'no change';
}

function newSecret_() {
  var c = 'ABCDEFGHJKLMNPQRSTUVWXYZ23456789', s = '';
  for (var i = 0; i < 8; i++) s += c.charAt(Math.floor(Math.random() * c.length));
  return s;
}

/* Excel reads this file back to show each supervisor's private link */
function writeLinksCsv_(folder) {
  var url = cfg_('B3'), rows = ss_().getSheetByName('Sups').getDataRange().getValues().slice(1);
  var out = 'code,secret,link\n' + rows.filter(function (r) { return r[0]; })
    .map(function (r) { return [r[0], r[3], url ? url + '?k=' + r[3] : ''].join(','); }).join('\n');
  var it = folder.getFilesByName('links.csv');
  if (it.hasNext()) it.next().setContent(out); else folder.createFile('links.csv', out, MimeType.CSV);
}

/* ---------- web app ---------- */
function doGet(e) {
  var key = (e && e.parameter && e.parameter.k) || '';
  var sup = supByKey_(key);
  if (!sup) return HtmlService.createHtmlOutput('<div dir="rtl" style="font-family:Arial;margin:40px">الرابط غير صحيح. اطلب الرابط من المسؤول.</div>');
  var t = HtmlService.createTemplateFromFile('Page');
  t.key = key;
  return t.evaluate().setTitle('إدخال الحضور').addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function supByKey_(key) {
  if (!key) return null;
  var rows = ss_().getSheetByName('Sups').getDataRange().getValues().slice(1);
  for (var i = 0; i < rows.length; i++) if (rows[i][0] && String(rows[i][3]) === String(key)) return { code: rows[i][0], name: rows[i][1] };
  return null;
}

function getSetup(key) {
  var sup = supByKey_(key); if (!sup) throw new Error('unauthorized');
  var ss = ss_();
  var workers = ss.getSheetByName('Workers').getDataRange().getValues().slice(1)
    .filter(function (r) { return r[0] && r[2] === sup.code && String(r[4]).toLowerCase() !== 'false' && r[4] !== 'لا'; })
    .map(function (r) { return { code: r[0], name: r[1], proj: r[3] }; });
  var projects = ss.getSheetByName('Projects').getDataRange().getValues().slice(1)
    .filter(function (r) { return r[0] && String(r[2]) !== 'منتهي' && String(r[2]).toLowerCase() !== 'closed'; })
    .map(function (r) { return { code: r[0], name: r[1] }; });
  return { sup: sup, month: cfg_('B1'), workers: workers, projects: projects, statuses: STATUSES };
}

function lastEntries(key) {
  var sup = supByKey_(key); if (!sup) throw new Error('unauthorized');
  var s = ss_().getSheetByName('Entries'), n = s.getLastRow() - 1; if (n < 1) return [];
  var rows = s.getRange(2, 1, n, 6).getDisplayValues(), out = [];
  for (var i = rows.length - 1; i >= 0 && out.length < 10; i--)
    if (rows[i][0] && rows[i][5] === sup.code) out.push({ row: i + 2, date: rows[i][0], code: rows[i][1], status: rows[i][2], proj: rows[i][3], ot: rows[i][4] });
  return out;
}

function submitEntry(key, e) {
  var setup = getSetup(key), errs = [];
  if (!/^\d{4}-\d{2}-\d{2}$/.test(e.date || '')) errs.push('التاريخ غير صحيح');
  else if (e.date.substring(0, 7) !== setup.month) errs.push('التاريخ لازم يكون داخل شهر ' + setup.month);
  else if (e.date > Utilities.formatDate(new Date(), 'Africa/Cairo', 'yyyy-MM-dd')) errs.push('لا يمكن تسجيل تاريخ في المستقبل');
  var wk = setup.workers.filter(function (x) { return x.code === e.code; })[0];
  if (!wk) errs.push('اختر العامل من القائمة');
  if (STATUSES.indexOf(e.status) < 0) errs.push('اختر الحالة من القائمة');
  var proj = e.proj || '';
  if (proj && !setup.projects.some(function (p) { return p.code === proj; })) errs.push('المشروع غير موجود أو منتهي');
  var ot = (e.ot === '' || e.ot == null) ? '' : Number(e.ot);
  if (ot !== '' && (isNaN(ot) || ot < 0 || ot > MAX_OT)) errs.push('الإضافي من 0 إلى ' + MAX_OT + ' ساعات');
  if (e.status !== WORK && (proj || ot)) errs.push('المشروع والإضافي مع حالة "عمل" فقط');
  if (errs.length) return { ok: false, msg: errs.join(' - ') };
  var lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    var s = ss_().getSheetByName('Entries'), n = Math.max(s.getLastRow() - 1, 0);
    var data = n ? s.getRange(2, 1, n, 2).getDisplayValues() : [], row = 0;
    for (var i = 0; i < data.length; i++) if (data[i][0] === e.date && data[i][1] === e.code) { row = i + 2; break; }
    var upd = row > 0; if (!row) row = s.getLastRow() + 1;
    s.getRange(row, 1, 1, 7).setNumberFormat('@').setValues([[e.date, e.code, e.status, proj, ot, setup.sup.code, new Date().toISOString()]]);
    rebuildLog_();
    return { ok: true, msg: upd ? 'تم تعديل التسجيل الموجود لنفس العامل واليوم' : 'تم الحفظ' };
  } finally { lock.releaseLock(); }
}

function deleteEntry(key, row) {
  var sup = supByKey_(key); if (!sup) throw new Error('unauthorized');
  var lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    var s = ss_().getSheetByName('Entries');
    if (row >= 2 && row <= s.getLastRow() && String(s.getRange(row, 6).getDisplayValue()) === sup.code) {
      s.deleteRow(row); rebuildLog_();
    }
  } finally { lock.releaseLock(); }
  return true;
}

/* ---------- Log: every day of the month for every worker ---------- */
function rebuildLog() { var l = LockService.getScriptLock(); l.waitLock(20000); try { rebuildLog_(); } finally { l.releaseLock(); } }

function rebuildLog_() {
  var ss = ss_(), month = cfg_('B1'), y = +month.slice(0, 4), m = +month.slice(5, 7), days = new Date(y, m, 0).getDate();
  var workers = ss.getSheetByName('Workers').getDataRange().getValues().slice(1)
    .filter(function (r) { return r[0] && r[2] && String(r[4]).toLowerCase() !== 'false' && r[4] !== 'لا'; });
  var hol = {}; cfg_('B5').split(',').forEach(function (h) { h = h.trim(); if (h) hol[h] = 1; });
  var ex = {}, ent = ss.getSheetByName('Entries').getDataRange().getDisplayValues().slice(1);
  ent.forEach(function (r) { if (r[0]) ex[r[1] + '|' + r[0]] = r; });
  var out = [];
  workers.forEach(function (w) {
    var resigned = false;
    for (var d = 1; d <= days; d++) {
      var ds = month + '-' + (d < 10 ? '0' + d : d), r = ex[w[0] + '|' + ds], type, cc = '', ot = '';
      if (r) {
        type = r[2]; if (type === WORK) { cc = r[3] || w[3]; ot = r[4] === '' ? 0 : Number(r[4]); }
      } else if (resigned) type = 'استقالة';
      else if (hol[ds]) type = 'عيد';
      else if (new Date(y, m - 1, d).getDay() === 5) type = FRIDAY;
      else { type = WORK; cc = w[3]; ot = 0; }
      if (type === 'استقالة') resigned = true;
      out.push([ds, w[0], type, cc, ot, w[2]]);
    }
  });
  // Log goes to a separate read-only export file (Config!B4) so the master sheet with the secrets is never shared.
  var exportId = cfg_('B4');
  var l = exportId ? SpreadsheetApp.openById(exportId).getSheetByName('Log') : ss.getSheetByName('Log');
  l.getRange(2, 1, Math.max(l.getLastRow() - 1, 1), 6).clearContent();
  if (out.length) l.getRange(2, 1, out.length, 6).setNumberFormat('@').setValues(out);
}
