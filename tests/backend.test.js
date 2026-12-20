// Run: node tests/backend.test.js apps-script/Code.gs
// Harness: runs apps-script/Code.gs in a sandbox with fake Google services.
const fs = require('fs'), vm = require('vm'), assert = require('assert');
const code = fs.readFileSync(process.argv[2], 'utf8');

function makeEnv({ pass = null, fileName = '2027 Monthly Expenses', failRaw = false } = {}) {
  const errors = []; const cache = {};
  function fakeSheet(name) {
    const cells = {}; // key "r,c"
    let last = 40;
    const rng = (r, c, nr = 1, nc = 1) => ({
      getValues: () => Array.from({ length: nr }, (_, i) => Array.from({ length: nc }, (_, j) => cells[(r + i) + ',' + (c + j)] ?? '')),
      setValues: v => { v.forEach((row, i) => row.forEach((x, j) => { cells[(r + i) + ',' + (c + j)] = x; })); last = Math.max(last, r + nr - 1); },
      setNumberFormat: () => {},
      setValue: x => { if (failRaw) throw new Error('Drive down'); cells[r + ',' + c] = x; },
      setFormula: x => { if (failRaw) throw new Error('Drive down'); cells[r + ',' + c] = x; },
    });
    return { getName: () => name, getLastRow: () => last, getRange: rng, insertRowBefore: () => {}, cells };
  }
  const sheets = {};
  const ss = {
    getName: () => fileName, getId: () => 'id',
    getSheetByName: n => n === 'Errors' ? (sheets.Errors || null) : (sheets[n] = sheets[n] || fakeSheet(n)),
    insertSheet: n => (sheets[n] = { appendRow: r => errors.push(r) }),
    getSheets: () => Object.values(sheets),
  };
  const ctx = {
    console,
    SpreadsheetApp: { getActiveSpreadsheet: () => ss, flush: () => {} },
    PropertiesService: { getScriptProperties: () => ({ getProperty: k => (k === 'PASSPHRASE' ? pass : null) }) },
    CacheService: { getScriptCache: () => ({ get: k => cache[k] || null, put: (k, v) => { cache[k] = v; } }) },
    LockService: { getScriptLock: () => ({ waitLock: () => {}, releaseLock: () => {} }) },
    ContentService: { createTextOutput: t => ({ text: t, setMimeType() { return this; } }), MimeType: { JSON: 'json' } },
    Session: { getScriptTimeZone: () => 'UTC' },
    Utilities: { formatDate: (d) => d.toISOString().slice(0, 10) },
    Logger: { log: () => {} },
  };
  vm.createContext(ctx);
  vm.runInContext(code + '\nthis.doPost = doPost; this.doGet = doGet;', ctx);
  const post = obj => JSON.parse(ctx.doPost({ postData: { contents: typeof obj === 'string' ? obj : JSON.stringify(obj) } }).text);
  return { post, get: () => JSON.parse(ctx.doGet({}).text), errors, sheets, cache };
}

const entry = { date: '22/12/2026', amount: '1', description: 'test', category: 'zOther', payment_method: 'Cash', raw_type: 'text', raw_text: '"test" 1 cash', check_duplicates: true };
let n = 0; const t = (name, fn) => { fn(); n++; console.log('ok -', name); };

t('no passphrase set: accepted, with warning', () => {
  const e = makeEnv(); const r = e.post(entry);
  assert.strictEqual(r.status, 'ok'); assert.strictEqual(r.sheet, 'January'); assert.strictEqual(r.row, 41);
  assert.match(r.warning, /No passphrase is set on the 2027 workbook/);
  assert.strictEqual(e.get().passphrase, 'not set'); assert.strictEqual(e.get().version, 4);
});
t('no passphrase set, app sends one anyway: accepted', () => {
  const r = makeEnv().post({ ...entry, passphrase: 'x' }); assert.strictEqual(r.status, 'ok');
});
t('passphrase set, correct: accepted, no warning', () => {
  const e = makeEnv({ pass: 'Olive tree 7' }); const r = e.post({ ...entry, passphrase: 'Olive tree 7' });
  assert.strictEqual(r.status, 'ok'); assert.strictEqual(r.warning, undefined);
  assert.strictEqual(e.get().passphrase, 'required'); assert.ok(!JSON.stringify(e.get()).includes('Olive'));
});
t('passphrase set, surrounding spaces in either: accepted', () => {
  const r = makeEnv({ pass: ' Olive tree 7 ' }).post({ ...entry, passphrase: 'Olive tree 7  ' }); assert.strictEqual(r.status, 'ok');
});
t('passphrase set, wrong: rejected with code, nothing written', () => {
  const e = makeEnv({ pass: 'Olive tree 7' }); const r = e.post({ ...entry, passphrase: 'olive tree 7' });
  assert.strictEqual(r.status, 'error'); assert.strictEqual(r.code, 'passphrase');
  assert.ok(!e.sheets.January || Object.keys(e.sheets.January.cells).length === 0);
});
t('passphrase set, missing (old app): rejected', () => {
  const r = makeEnv({ pass: 'Olive tree 7' }).post(entry); assert.strictEqual(r.code, 'passphrase');
});
t('wrong passphrase logged at most once per hour, without the request', () => {
  const e = makeEnv({ pass: 'p' });
  for (let i = 0; i < 5; i++) e.post({ ...entry, passphrase: 'bad' + i });
  const rows = e.errors.filter(r => r[0] !== 'Timestamp');
  assert.strictEqual(rows.length, 1); assert.strictEqual(rows[0][2], '(not logged)'); assert.ok(!JSON.stringify(rows).includes('bad'));
});
t('garbage body with passphrase set: rate-limited, not logged in full', () => {
  const e = makeEnv({ pass: 'p' }); for (let i = 0; i < 3; i++) e.post('not json ' + i);
  const rows = e.errors.filter(r => r[0] !== 'Timestamp'); assert.strictEqual(rows.length, 1); assert.ok(!JSON.stringify(rows).includes('not json'));
});
t('rejection after a correct passphrase never stores it in Errors', () => {
  const e = makeEnv({ pass: 'Se"cret\\1' }); const r = e.post({ ...entry, date: '31/02/2027', passphrase: 'Se"cret\\1' });
  assert.strictEqual(r.status, 'error'); assert.ok(!r.code);
  const s = JSON.stringify(e.errors); assert.ok(!s.includes('Se\\\\\\"cret') && !s.includes('cret'), s); assert.ok(s.includes('(omitted)'));
});
t('raw input failure log never stores the passphrase', () => {
  const e = makeEnv({ pass: 'Olive tree 7', failRaw: true }); const r = e.post({ ...entry, passphrase: 'Olive tree 7' });
  assert.strictEqual(r.status, 'ok'); assert.match(r.warning, /could not be stored/);
  assert.ok(!JSON.stringify(e.errors).includes('Olive'));
});
t('wrong year still rejected after a correct passphrase', () => {
  const r = makeEnv({ pass: 'p' }).post({ ...entry, date: '21/12/2026', passphrase: 'p' });
  assert.strictEqual(r.status, 'error'); assert.match(r.message, /belongs to December 2026/);
});
console.log(n + ' backend tests passed');
