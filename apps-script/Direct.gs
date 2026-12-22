// ADD this to the Apps Script project as a NEW file (Direct.gs). Do not replace Code.gs.
// Then in the central sheet Config tab put any private word in B6 (the sync password).
// Then: Deploy > Manage deployments > pencil > Version: New version > Deploy (URL stays the same).
function doPost(e) {
  var out;
  try {
    var d = JSON.parse(e.postData.contents);
    if (!cfg_('B6') || d.token !== cfg_('B6')) throw new Error('bad token');
    var l = LockService.getScriptLock(); l.waitLock(20000);
    try { out = applyDirect_(d); } finally { l.releaseLock(); }
  } catch (err) { out = { ok: false, error: String(err.message || err) }; }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}
function applyDirect_(d) {
  var ss = ss_(), url = cfg_('B3');
  [['sups', 'Sups', 4], ['workers', 'Workers', 5], ['projects', 'Projects', 3]].forEach(function (p) {
    var rows = (d[p[0]] || []).filter(function (r) { return String(r[0]).trim() !== ''; });
    var s = ss.getSheetByName(p[1]);
    if (p[1] === 'Sups') {
      var old = {}; s.getRange(2, 1, Math.max(s.getLastRow() - 1, 1), 4).getValues().forEach(function (r) { if (r[0]) old[r[0]] = r[3]; });
      rows = rows.map(function (r) { return [r[0], r[1], r[2], old[r[0]] || newSecret_()]; });
    }
    rows = rows.map(function (r) { var o = r.slice(0, p[2]); while (o.length < p[2]) o.push(''); return o; });
    s.getRange(2, 1, Math.max(s.getLastRow() - 1, 1), p[2]).clearContent();
    if (rows.length) s.getRange(2, 1, rows.length, p[2]).setNumberFormat('@').setValues(rows);
  });
  rebuildLog_();
  var links = ss.getSheetByName('Sups').getDataRange().getValues().slice(1)
    .filter(function (r) { return r[0]; }).map(function (r) { return [r[0], url + '?k=' + r[3]]; });
  return { ok: true, links: links };
}
