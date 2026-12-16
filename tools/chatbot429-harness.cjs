// Offline harness: executeChatbotQuery on IntelSphere HTTP 429.
// Run from MDKKUQUIZBACKEND/: node tools/chatbot429-harness.cjs
// Real getActiveIntelSphereKey runs against an in-memory IntelSphere_Keys sheet, so rotation,
// cooldown and daily-limit zeroing are exercised end-to-end (not stubbed).
const fs = require('fs');
const path = require('path');
const vm = require('vm');
const crypto = require('crypto');

const ROOT = path.join(__dirname, '..');
const FILES = ['config.gs', 'maintenance.gs', 'intelsphere.gs', 'ai-gemini.gs', 'verify-questions.gs'];

let pass = 0, fail = 0;
function ok(cond, label, extra) {
  if (cond) { pass++; return; }
  fail++;
  console.log('FAIL  ' + label + (extra !== undefined ? '  ' + JSON.stringify(extra) : ''));
}
function caught(fn) { try { return { value: fn() }; } catch (e) { return { error: e }; } }

function makeCache() {
  const store = new Map();
  return {
    store,
    get: k => (store.has(k) ? store.get(k) : null),
    getAll: ks => { const o = {}; ks.forEach(k => { if (store.has(k)) o[k] = store.get(k); }); return o; },
    put: (k, v) => { store.set(k, String(v)); },
    remove: k => { store.delete(k); },
  };
}

const TODAY = new Date().toISOString().slice(0, 10);
let warns = [];
const ctx = {
  console: { log() {}, warn: m => warns.push(String(m)), error() {}, info() {} },
  Date, JSON, Math, Object, Array, String, Number, RegExp, Error, isNaN, parseInt, parseFloat,
  Utilities: {
    DigestAlgorithm: { MD5: 'md5' }, Charset: { UTF_8: 'utf8' },
    computeDigest: (alg, s) => Array.from(crypto.createHash(alg).update(s, 'utf8').digest()).map(b => (b > 127 ? b - 256 : b)),
    formatDate: d => new Date(d).toISOString().slice(0, 10),
    getUuid: () => crypto.randomUUID(),
    sleep() {},
  },
  PropertiesService: { getScriptProperties: () => ({ getProperty: () => null, setProperty() {} }) },
  LockService: { getScriptLock: () => ({ tryLock: () => true, releaseLock() {} }) },
};
let scriptCache = makeCache();
ctx.CacheService = { getScriptCache: () => scriptCache };

// ---- in-memory IntelSphere_Keys sheet -------------------------------------
let grid;
function makeSheet() {
  return {
    getDataRange: () => ({ getValues: () => grid.map(r => r.slice()) }),
    getLastColumn: () => grid[0].length,
    getRange: (r, c, nr, nc) => ({
      getValues: () => grid.slice(r - 1, r - 1 + (nr || 1)).map(row => row.slice(c - 1, c - 1 + (nc || 1))),
      setValue: v => { grid[r - 1][c - 1] = v; },
    }),
  };
}
ctx.SpreadsheetApp = { flush() {}, openById: () => ({ getSheetByName: () => makeSheet() }) };

vm.createContext(ctx);
for (const f of FILES) vm.runInContext(fs.readFileSync(path.join(ROOT, f), 'utf8'), ctx, { filename: f });

ctx.execBudgetExhausted_ = () => false;
ctx.execRemainingMs_ = () => 300000;
ctx.Math = Object.create(Math); ctx.Math.random = () => 0; // deterministic weighted pick = first candidate

const PRI = ctx.INTELSPHERE_PROVIDER_PRIORITY;
// rows: [key, {provider: remaining}] — providers not listed get 0
function seed(rows) {
  const headers = ['API_Key', 'Donor_Name', 'Status', 'Last_Used', 'Last_Reset_Date'].concat(PRI.map(p => p + '_Remaining'));
  grid = [headers].concat(rows.map(([k, rem]) => [k, 'd', 'Active', '', TODAY].concat(PRI.map(p => (rem[p] !== undefined ? rem[p] : 0)))));
}
function rem(row, p) { return grid[row - 1][grid[0].indexOf(p + '_Remaining')]; }

let fetchLog, script, legacyCalls;
const OK = model => ({ code: 200, body: { model, choices: [{ message: { content: 'ans:' + model }, finish_reason: 'stop' }] } });
ctx.UrlFetchApp = {
  fetch: (url, opts) => {
    const p = JSON.parse(opts.payload);
    const key = opts.headers.Authorization.replace('Bearer ', '');
    fetchLog.push(key + ':' + p.model);
    const s = script(key, p.model, fetchLog.length);
    const r = s || OK(p.model);
    const text = typeof r.body === 'string' ? r.body : JSON.stringify(r.body);
    return { getResponseCode: () => r.code, getContentText: () => text, getAllHeaders: () => r.headers || {} };
  },
};
ctx.getAvailableAIKey = () => { legacyCalls++; return { key: 'legacy', model: 'gemini-3.8-flash' }; };
ctx.callGeminiAI = () => 'legacy-answer';

function reset(rows, sc) { seed(rows); fetchLog = []; legacyCalls = 0; warns = []; script = sc; scriptCache = makeCache(); }
const RPM429 = { code: 429, body: { error: { message: 'Rate limit exceeded: too many requests per minute' } } };
const DAILY429 = { code: 429, body: { error: 'API key reached daily limit for this model' } };
const DS = 'deepseek-v4.1-flash-maas';
const BIG = 5000000;

// 1. 429 on key A → same provider on key B
reset([['kA', { Deepseek: BIG }], ['kB', { Deepseek: BIG }]], key => (key === 'kA' ? RPM429 : null));
let r = caught(() => ctx.executeChatbotQuery('p', DS, 1));
ok(!r.error && r.value.servedModel === DS && r.value.switched === false, '429 rotates to another key of the same provider', r.error && r.error.message);
ok(fetchLog.join() === 'kA:' + DS + ',kB:' + DS, '429: kA then kB', fetchLog);
ok(warns.some(w => /429/.test(w) && /per minute/.test(w)), '429 body is logged', warns);
ok(rem(2, 'Deepseek') === BIG, '429 (not daily) does NOT zero _Remaining', rem(2, 'Deepseek'));

// 2. only one key → 429 rotates provider (flagship, switched)
reset([['kA', { Deepseek: BIG, Gemini: BIG }]], (key, model) => (model === DS ? RPM429 : null));
r = caught(() => ctx.executeChatbotQuery('p', DS, 1));
ok(!r.error && r.value.switched === true && r.value.servedModel === ctx.PROVIDER_MODEL_MAP.Gemini, '429 with no other key → another provider', r.error ? r.error.message : r.value);

// 3. cooldown persists across requests: next request skips (kA, Deepseek) without an HTTP call
fetchLog = [];
r = caught(() => ctx.executeChatbotQuery('p', DS, 1));
ok(!r.error && fetchLog.length === 1 && !fetchLog[0].endsWith(DS), 'cooldown: next request skips the 429ed (key,provider)', fetchLog);

// 4. everything 429s → legacy Gemini fallback, not a raw HTTP 429 error
reset([['kA', { Deepseek: BIG, Gemini: BIG }]], () => RPM429);
r = caught(() => ctx.executeChatbotQuery('p', DS, 1));
ok(!r.error && r.value.servedModel === 'gemini (legacy pool)', 'all 429 → legacy Gemini pool', r.error && r.error.message);

// 5. daily-limit 429 body → zero that column
reset([['kA', { Deepseek: BIG }], ['kB', { Deepseek: BIG }]], key => (key === 'kA' ? DAILY429 : null));
r = caught(() => ctx.executeChatbotQuery('p', DS, 1));
ok(!r.error && rem(2, 'Deepseek') === 0 && rem(3, 'Deepseek') === BIG, 'daily-limit 429 zeroes only that key/provider', [rem(2, 'Deepseek'), rem(3, 'Deepseek')]);

// 6. strict: another key of same provider OK
reset([['kA', { Deepseek: BIG }], ['kB', { Deepseek: BIG }]], key => (key === 'kA' ? RPM429 : null));
r = caught(() => ctx.executeChatbotQuery('p', DS, 1, null, null, { strict: true }));
ok(!r.error && r.value.servedModel === DS, 'strict: 429 → other key of same provider', r.error && r.error.message);

// 7. strict: no other key → throws (verify chain moves on), no provider swap, no legacy pool
reset([['kA', { Deepseek: BIG, Gemini: BIG }]], (key, model) => (model === DS ? RPM429 : null));
r = caught(() => ctx.executeChatbotQuery('p', DS, 1, null, null, { strict: true }));
ok(r.error && /strict/.test(r.error.message) && /429/.test(r.error.message), 'strict: 429 with no same-provider key throws', r.error ? r.error.message : r.value);
ok(fetchLog.every(f => f.endsWith(DS)) && legacyCalls === 0, 'strict: never another provider or legacy pool', fetchLog);

// 8. Retry-After header honoured (clamped) for cooldown TTL
reset([['kA', { Deepseek: BIG }], ['kB', { Deepseek: BIG }]], key => (key === 'kA' ? Object.assign({ headers: { 'Retry-After': '5' } }, RPM429) : null));
caught(() => ctx.executeChatbotQuery('p', DS, 1));
ok([...scriptCache.store.keys()].some(k => /^is429_/.test(k)), 'cooldown entry written', [...scriptCache.store.keys()]);
ok([...scriptCache.store.keys()].every(k => !k.includes('kA')), 'cooldown cache key does not contain the raw API key', [...scriptCache.store.keys()]);

console.log('\nchatbot429-harness: ' + pass + ' passed, ' + fail + ' failed');
process.exitCode = fail ? 1 : 0;
