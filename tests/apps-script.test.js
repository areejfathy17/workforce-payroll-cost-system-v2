// Runs the Apps Script source in Node against an in-memory spreadsheet.  Usage: node --test
const test = require('node:test'), assert = require('node:assert'), fs = require('fs'), vm = require('vm'), path = require('path');

function sheet(rows) {
  const s = { rows: rows.map(r => r.slice()) };
  const last = () => { let n = s.rows.length; while (n && s.rows[n - 1].every(c => c === '' || c == null)) n--; return n; };
  s.getLastRow = last;
  s.deleteRow = r => s.rows.splice(r - 1, 1);
  s.getRange = (a, c = 1, h = 1, w = 1) => {
    if (typeof a === 'string') { c = a.charCodeAt(0) - 64; a = +a.slice(1); }
    const read = () => Array.from({ length: h }, (_, i) => Array.from({ length: w }, (_, j) => (s.rows[a - 1 + i] || [])[c - 1 + j] ?? ''));
    const write = f => { for (let i = 0; i < h; i++) { const r = s.rows[a - 1 + i] = s.rows[a - 1 + i] || []; for (let j = 0; j < w; j++) r[c - 1 + j] = f(i, j); } };
    return { getValues: read, getDisplayValues: () => read().map(r => r.map(String)), getDisplayValue: () => String(read()[0][0]),
      setNumberFormat() { return this; }, clearContent() { write(() => ''); return this; },
      setValues(v) { assert.equal(v.length, h); v.forEach(r => assert.equal(r.length, w)); write((i, j) => v[i][j]); return this; } };
  };
  s.getDataRange = () => s.getRange(1, 1, Math.max(last(), 1), Math.max(...s.rows.map(r => r.length)));
  return s;
}

function app(today = '2026-04-15') {
  const sheets = {
    Config: sheet([['month', '2026-03'], ['folder', ''], ['url', 'https://example.test/exec'], ['', ''], ['', ''], ['token', 'TEST-TOKEN']]),
    Sups: sheet([['code', 'name', 'dept', 'secret'], ['S01', 'Sup 1', 'D01', 'KEY1'], ['S02', 'Sup 2', 'D02', 'KEY2']]),
    Workers: sheet([['code', 'name', 'supCode', 'defaultProject', 'active'], ['W1', 'A', 'S01', 'P1', 'true'], ['W2', 'B', 'S02', 'P2', 'true'], ['W3', 'C', 'S01', 'P1', 'false']]),
    Projects: sheet([['code', 'name', 'status'], ['P1', 'One', 'نشط'], ['P2', 'Two', 'نشط'], ['P9', 'Done', 'منتهي']]),
    Entries: sheet([['date', 'workerCode', 'status', 'project', 'ot', 'supCode', 'enteredAt']]),
    Log: sheet([['Date', 'WorkerCode', 'DayType', 'CCCode', 'OTHours', 'SupCode']]) };
  const ctx = vm.createContext({
    SpreadsheetApp: { getActive: () => ({ getSheetByName: n => sheets[n] }) },
    LockService: { getScriptLock: () => ({ waitLock() {}, releaseLock() {} }) },
    Utilities: { formatDate: () => today },
    ContentService: { MimeType: { JSON: 'json' }, createTextOutput: t => ({ text: t, setMimeType() { return this; } }) } });
  for (const f of ['Code.gs', 'Direct.gs']) vm.runInContext(fs.readFileSync(path.join(__dirname, '../apps-script', f), 'utf8'), ctx);
  return { ctx, sheets, log: (w, d) => sheets.Log.rows.find(r => r[0] === d && r[1] === w),
    post: b => JSON.parse(ctx.doPost({ postData: { contents: typeof b === 'string' ? b : JSON.stringify(b) } }).text) };
}
const E = o => ({ date: '2026-03-10', code: 'W1', status: 'عمل', proj: '', ot: '', ...o });

test('a wrong key is refused everywhere', () => {
  const { ctx } = app();
  for (const f of ['getSetup', 'lastEntries']) assert.throws(() => ctx[f]('NOPE'), /unauthorized/);
  assert.throws(() => ctx.submitEntry('NOPE', E()), /unauthorized/);
  assert.throws(() => ctx.deleteEntry('', 2), /unauthorized/);
});
test('a supervisor sees only their active workers and open projects', () => {
  const s = app().ctx.getSetup('KEY1');
  assert.deepEqual([...s.workers].map(w => w.code), ['W1']);
  assert.deepEqual([...s.projects].map(p => p.code), ['P1', 'P2']);
});
for (const [name, e] of Object.entries({
  'date outside the open month': { date: '2026-02-10' }, 'malformed date': { date: '10/3/2026' },
  'worker of another supervisor': { code: 'W2' }, 'unknown status': { status: 'x' }, 'closed project': { proj: 'P9' },
  'overtime above 6': { ot: 7 }, 'negative overtime': { ot: -1 }, 'overtime on an absence day': { status: 'غياب', ot: 2 },
  'project on an absence day': { status: 'غياب', proj: 'P1' } }))
  test('rejected: ' + name, () => { const a = app(); assert.equal(a.ctx.submitEntry('KEY1', E(e)).ok, false); assert.equal(a.sheets.Entries.getLastRow(), 1); });
test('rejected: future date', () => assert.equal(app('2026-03-05').ctx.submitEntry('KEY1', E()).ok, false));
test('same worker and day is updated, not duplicated', () => {
  const a = app();
  assert.ok(a.ctx.submitEntry('KEY1', E({ ot: 2 })).ok); assert.ok(a.ctx.submitEntry('KEY1', E({ ot: 3, proj: 'P2' })).ok);
  assert.equal(a.sheets.Entries.getLastRow(), 2);
  assert.deepEqual(a.log('W1', '2026-03-10').slice(2, 5), ['عمل', 'P2', 3]);
});
test('log has every day per active worker, Fridays off, default project', () => {
  const a = app(); a.ctx.rebuildLog();
  assert.equal(a.sheets.Log.getLastRow() - 1, 31 * 2);
  assert.equal(a.log('W1', '2026-03-06')[2], 'جمعة');
  assert.equal(a.log('W1', '2026-03-09')[3], 'P1');
});
test('days after a resignation stay resigned', () => {
  const a = app(); a.ctx.submitEntry('KEY1', E({ date: '2026-03-20', status: 'استقالة' }));
  assert.equal(a.log('W1', '2026-03-31')[2], 'استقالة'); assert.equal(a.log('W1', '2026-03-19')[2], 'عمل');
});
test('a supervisor cannot delete another supervisor\'s entry', () => {
  const a = app(); a.ctx.submitEntry('KEY1', E());
  a.ctx.deleteEntry('KEY2', 2); assert.equal(a.sheets.Entries.getLastRow(), 2);
  a.ctx.deleteEntry('KEY1', 2); assert.equal(a.sheets.Entries.getLastRow(), 1);
});
test('direct sync checks the token, keeps old secrets and accepts an empty list', () => {
  const a = app(), data = { token: 'TEST-TOKEN', sups: [['S01', 'New name', 'D01'], ['S03', 'Third', 'D01']], workers: [['W1', 'A', 'S01', 'P2', 'true']], projects: [['P2', 'Two', 'نشط']] };
  assert.equal(a.post({ ...data, token: 'x' }).ok, false); assert.equal(a.post('not json').ok, false);
  const e = app(); assert.equal(e.post({ ...data, workers: [] }).ok, true); assert.ok(e.sheets.Workers.getLastRow() <= 1 || !e.sheets.Workers.getRange(2, 1, 1, 1).getValues()[0][0]);
  const r = a.post(data); assert.ok(r.ok);
  assert.deepEqual(r.links[0], ['S01', 'https://example.test/exec?k=KEY1']);
  assert.match(r.links[1][1], /k=[A-Z2-9]{8}$/); assert.equal(a.sheets.Workers.getLastRow(), 2);
});
