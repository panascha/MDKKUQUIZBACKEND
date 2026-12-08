// Cross-device progress sync harness: real GAS router + real REAL client code in vm contexts,
// one shared virtual clock. Usage: node tools/progress-sync-harness.cjs [--only a,b] [--metrics]
'use strict';
const fs = require('fs');
const path = require('path');
const vm = require('vm');
const zlib = require('zlib');
const crypto = require('crypto');
const { execFileSync } = require('child_process');

const BACKEND = path.join(__dirname, '..');
const REAL = path.join(BACKEND, '..', 'MDKKUQUIZREAL');
const OLD_REF = 'f9b4737';
const SUBJECT = 'S1';
const KEY = 'session_state_' + SUBJECT;
const T0 = Date.UTC(2026, 11, 1, 1, 0, 0);
const MIN = 60000, HOUR = 60 * MIN, DAY = 24 * HOUR;
const RealDate = Date;

const args = process.argv.slice(2);
const onlyIdx = args.indexOf('--only');
const ONLY = onlyIdx >= 0 ? args[onlyIdx + 1].split(',') : null;
const METRICS = args.includes('--metrics');

let W;

function clone(v) { return v === undefined ? undefined : JSON.parse(JSON.stringify(v)); }
function ids(a, b) { const o = []; for (let i = a; i <= b; i++) o.push('Q' + i); return o; }
function makeBank(n) { return ids(1, n).map(id => ({ questionId: id, answer: 'A', question: 'stem ' + id, choices: 'A///B', category: ['C1'] })); }
function freshMetrics() { return { req: {}, sheet: {}, pg: 0, uploadBytes: 0, maxStateLen: 0, adminLog: [] }; }

function newWorld(bankSize) {
  W = { now: T0, timers: [], seq: 0, metrics: freshMetrics(), pg: new Map(), log: [], bank: makeBank(bankSize || 50) };
  W.server = makeServer();
}

function addTimer(owner, fn, ms, every) {
  const id = ++W.seq;
  const d = Math.max(0, Number(ms) || 0);
  W.timers.push({ id, owner, fn, at: W.now + d, every: every ? Math.max(1, d) : 0 });
  return id;
}
function clearTimer(id) { W.timers = W.timers.filter(t => t.id !== id); }
async function drain() { for (let i = 0; i < 30; i++) await new Promise(r => setImmediate(r)); }
async function advance(ms) {
  const end = W.now + ms;
  for (;;) {
    await drain();
    let next = null;
    for (const t of W.timers) {
      if (t.at <= end && (!next || t.at < next.at || (t.at === next.at && t.id < next.id))) next = t;
    }
    if (!next) break;
    W.now = Math.max(W.now, next.at);
    if (next.every) next.at += next.every; else clearTimer(next.id);
    try { next.fn(); } catch (e) { W.log.push('timer threw: ' + e.message); }
  }
  W.now = end;
  await drain();
}
function sleep(owner, ms) { return new Promise(r => addTimer(owner, r, ms, false)); }

function makeDate(skew) {
  return class VDate extends RealDate {
    constructor(...a) { if (a.length === 0) super(W.now + skew); else super(...a); }
    static now() { return W.now + skew; }
  };
}

function quietConsole() {
  const push = tag => (...a) => W.log.push(tag + ' ' + a.map(x => (x && x.message) || String(x)).join(' '));
  return { log() {}, info() {}, debug() {}, warn: push('warn'), error: push('error') };
}

// ── server ──────────────────────────────────────────────────────────────────
const HEADERS = {
  Admins: ['Username', 'Password', 'DisplayName', 'Avatar', 'Role', 'Email', 'Prefix', 'FullName', 'StudentID', 'Year', 'Contact'],
  Sessions: ['Token', 'Email', 'CreatedAt', 'ExpiresAt', 'LastUsed'],
  Progress: ['Email', 'Subject', 'Timestamp', 'Blob']
};

function lastCol(rows) {
  let m = 0;
  rows.forEach(r => { for (let i = r.length - 1; i >= 0; i--) if (r[i] !== '' && r[i] != null) { m = Math.max(m, i + 1); break; } });
  return m;
}

function makeSheet(name, rows) {
  const count = m => { const k = name + '.' + m; W.metrics.sheet[k] = (W.metrics.sheet[k] || 0) + 1; };
  const sh = {
    rows,
    getName: () => name,
    getLastRow() { count('getLastRow'); return rows.length; },
    getLastColumn() { count('getLastColumn'); return lastCol(rows); },
    getRange(r, c, nr, nc) { count('getRange'); return makeRange(name, rows, r, c, nr || 1, nc || 1); },
    getDataRange() { count('getDataRange'); return makeRange(name, rows, 1, 1, rows.length, lastCol(rows)); },
    appendRow(a) { count('appendRow'); rows.push(a.slice()); return sh; },
    deleteRow(i) { count('deleteRow'); rows.splice(i - 1, 1); },
    setFrozenRows() { return sh; }
  };
  return sh;
}

function makeRange(name, rows, r, c, nr, nc) {
  const count = m => { const k = name + '.range.' + m; W.metrics.sheet[k] = (W.metrics.sheet[k] || 0) + 1; };
  const put = (i, j, v) => {
    while (rows.length < r + i) rows.push([]);
    const row = rows[r - 1 + i];
    while (row.length < c - 1 + j) row.push('');
    row[c - 1 + j] = v;
  };
  const rg = {
    getValues() {
      count('getValues');
      const out = [];
      for (let i = 0; i < nr; i++) {
        const row = rows[r - 1 + i] || [];
        const o = [];
        for (let j = 0; j < nc; j++) { const v = row[c - 1 + j]; o.push(v === undefined || v === null ? '' : v); }
        out.push(o);
      }
      return out;
    },
    getValue() { return rg.getValues()[0][0]; },
    setValues(vals) { count('setValues'); vals.forEach((row, i) => row.forEach((v, j) => put(i, j, v))); return rg; },
    setValue(v) { count('setValue'); put(0, 0, v); return rg; },
    clearContent() { count('clearContent'); for (let i = 0; i < nr; i++) for (let j = 0; j < nc; j++) if (rows[r - 1 + i]) put(i, j, ''); return rg; },
    setFontWeight() { return rg; }, setBackground() { return rg; }, setNumberFormat() { return rg; }
  };
  return rg;
}

function blob(buf) { return { getBytes: () => buf, getDataAsString: () => buf.toString('utf8'), setContentType() { return this; } }; }

function pgSaveProgress(b) {
  const email = String(b.p_email || '').trim();
  const subj = String(b.p_subject || '').trim();
  const ts = Number(b.p_ts);
  if (!email || !subj || !ts || ts <= 0 || !b.p_state) return { result: 'error', message: 'missing subject/state/timestamp' };
  const k = email + '|' + subj;
  const cur = W.pg.get(k);
  if (cur && cur.ts >= ts) return { result: 'stale', cloudTimestamp: cur.ts };
  W.pg.set(k, { ts, state: clone(b.p_state) });
  return { result: 'success', timestamp: ts };
}

function fakeFetch(url, opts) {
  W.metrics.pg++;
  const fn = String(url).split('/rpc/')[1];
  const body = JSON.parse((opts && opts.payload) || '{}');
  const out = fn === 'save_progress' ? pgSaveProgress(body) : null;
  return { getResponseCode: () => 200, getContentText: () => JSON.stringify(out) };
}

function makeServer() {
  const sheets = {};
  Object.keys(HEADERS).forEach(n => { sheets[n] = makeSheet(n, [HEADERS[n].slice()]); });
  const doc = { getSheetByName: n => sheets[n] || null, insertSheet: n => (sheets[n] = makeSheet(n, [])) };
  const cache = new Map();
  const scriptCache = {
    get: k => { const e = cache.get(k); return e && e.exp > W.now ? e.v : null; },
    put: (k, v, ttl) => { cache.set(k, { v: String(v), exp: W.now + (ttl || 600) * 1000 }); },
    remove: k => { cache.delete(k); },
    removeAll: ks => { ks.forEach(k => cache.delete(k)); }
  };
  const props = { SUPABASE_URL: 'https://pg.test', SUPABASE_SERVICE_KEY: 'svc' };
  const ctx = {
    console: quietConsole(),
    Logger: { log() {} },
    Date: makeDate(0),
    SpreadsheetApp: { openById: () => doc, getActiveSpreadsheet: () => doc },
    LockService: { getScriptLock: () => ({ tryLock: () => true, waitLock() {}, releaseLock() {}, hasLock: () => true }) },
    ContentService: { MimeType: { JSON: 'json', TEXT: 'text' }, createTextOutput: s => ({ getContent: () => s, setMimeType() { return this; } }) },
    CacheService: { getScriptCache: () => scriptCache },
    PropertiesService: { getScriptProperties: () => ({ getProperty: k => props[k] || null, setProperty() {} }) },
    Utilities: {
      newBlob: d => blob(Buffer.isBuffer(d) ? d : Array.isArray(d) ? Buffer.from(d) : Buffer.from(String(d), 'utf8')),
      gzip: b => blob(zlib.gzipSync(b.getBytes())),
      ungzip: b => blob(zlib.gunzipSync(b.getBytes())),
      base64Encode: x => Buffer.from(x).toString('base64'),
      base64Decode: s => Buffer.from(String(s), 'base64'),
      base64EncodeWebSafe: x => Buffer.from(x).toString('base64url'),
      computeDigest: (alg, s) => crypto.createHash('md5').update(String(s)).digest(),
      DigestAlgorithm: { MD5: 'MD5', SHA_256: 'SHA_256' },
      getUuid: () => crypto.randomUUID(),
      sleep() {}
    },
    UrlFetchApp: { fetch: fakeFetch }
  };
  vm.createContext(ctx);
  for (const f of ['config.gs', 'admin.gs', 'sessions.gs', 'supabase-mirror.gs', 'router-doPost.gs']) {
    vm.runInContext(fs.readFileSync(path.join(BACKEND, f), 'utf8'), ctx, { filename: f });
  }
  ctx.verifyGoogleToken = t => { try { return JSON.parse(t); } catch (e) { return null; } };
  ctx.checkActionRateLimit = () => true;
  ctx.writeAdminLog = function () { W.metrics.adminLog.push(arguments[3]); };
  return { ctx, sheets };
}

function serverPost(payload) {
  const contents = JSON.stringify(payload);
  W.metrics.req[payload.action] = (W.metrics.req[payload.action] || 0) + 1;
  if (payload.action === 'saveProgress') {
    W.metrics.uploadBytes += contents.length;
    const n = ((payload.state && payload.state.currentQuestionsState) || []).length;
    W.metrics.maxStateLen = Math.max(W.metrics.maxStateLen, n);
  }
  const res = JSON.parse(W.server.ctx.doPost({ postData: { contents } }).getContent());
  if (res.result === 'error' && res.message !== 'session_expired') W.log.push(payload.action + ' error: ' + res.message);
  return res;
}

function idToken(email) { return JSON.stringify({ email, hd: email.split('@')[1], name: email.split('@')[0] }); }

function seedAdmin(email, role, studentId) {
  W.server.sheets.Admins.rows.push([email.split('@')[0], 'SSO_ONLY_x', email.split('@')[0], '', role || 'Admin', email, '', '', studentId === undefined ? '6400001' : studentId, '', '']);
}

function stateWith(answered, n) {
  const set = new Set(answered);
  return {
    questionIndex: 0, score: set.size, isRandomized: false, isReviewMode: false, isFastMode: false, filterMode: 'category', categoryLimits: {},
    currentQuestionsState: ids(1, n || W.bank.length).map(id => ({ questionId: id, state: set.has(id), select: set.has(id) ? 'A' : '', attemptCount: set.has(id) ? 1 : 0, failCount: 0 })),
    selectedCategories: [], selectedYears: [], selectedGroups: [], selectedSuffixes: [], selectedTopics: [], timestamp: W.now
  };
}

function seedProgressRow(email, state, ts) {
  const b64 = zlib.gzipSync(Buffer.from(JSON.stringify(state))).toString('base64');
  const chunks = [];
  for (let i = 0; i < b64.length; i += 45000) chunks.push(b64.slice(i, i + 45000));
  W.server.sheets.Progress.rows.push([email, SUBJECT, ts].concat(chunks));
  W.pg.set(email + '|' + SUBJECT, { ts, state: clone(state) });
}

function progressRows() {
  return W.server.sheets.Progress.rows.slice(1).filter(r => r[0] !== '' && r[0] != null).map(r => {
    const b64 = r.slice(3).filter(c => c !== '' && c != null).join('');
    return { email: r[0], subject: r[1], ts: Number(r[2]), state: JSON.parse(zlib.gunzipSync(Buffer.from(b64, 'base64')).toString('utf8')) };
  });
}

function answeredOf(state) {
  return new Set(((state && state.currentQuestionsState) || []).filter(s => s && s.state).map(s => s.questionId));
}

function cloud(email) {
  const rows = progressRows().filter(r => String(r.email).trim().toLowerCase() === email.toLowerCase() && r.subject === SUBJECT);
  const set = new Set();
  rows.forEach(r => answeredOf(r.state).forEach(q => set.add(q)));
  return { rows: rows.length, set };
}

function convergence() {
  const issues = [];
  for (const r of progressRows()) {
    const pg = W.pg.get(String(r.email).trim() + '|' + r.subject);
    if (!pg) { issues.push('PG row missing for ' + r.email); continue; }
    if (pg.ts !== r.ts) issues.push(`ts sheet ${r.ts} != pg ${pg.ts}`);
    const a = answeredOf(r.state), b = answeredOf(pg.state);
    if (a.size !== b.size || [...a].some(q => !b.has(q))) issues.push(`answered sheet ${a.size} != pg ${b.size}`);
  }
  return issues;
}

// ── client ──────────────────────────────────────────────────────────────────
const srcCache = {};
function realFile(ref, rel) {
  const k = (ref || 'worktree') + ':' + rel;
  if (!(k in srcCache)) {
    srcCache[k] = ref
      ? execFileSync('git', ['-C', REAL, 'show', ref + ':' + rel], { encoding: 'utf8', maxBuffer: 1 << 26 })
      : fs.readFileSync(path.join(REAL, rel), 'utf8');
  }
  return srcCache[k];
}
function fnSlice(src, marker) {
  const i = src.indexOf(marker);
  if (i < 0) throw new Error('marker not found: ' + marker);
  let d = 0;
  for (let j = src.indexOf('{', i); j < src.length; j++) {
    if (src[j] === '{') d++;
    else if (src[j] === '}' && --d === 0) return src.slice(i, j + 1) + ';';
  }
  throw new Error('unbalanced: ' + marker);
}
function clientScripts(ref) {
  return [
    ['sync.js', realFile(ref, 'js/sync.js')],
    ['db.js', realFile(ref, 'js/db.js')],
    ['auth-edit.js', realFile(ref, 'js/auth-edit.js')],
    ['app.js#restore', fnSlice(realFile(ref, 'js/app.js'), 'window.checkAndPromptRestoreProgress = ')],
    ['quiz-core.js#updateQuestionSet', fnSlice(realFile(ref, 'js/quiz-core.js'), 'window.updateQuestionSet = ')],
    ['study-sets.js#studyLoadQuestions', fnSlice(realFile(ref, 'js/study-sets.js'), 'window.studyLoadQuestions = ')],
    ['ui.js#clearAllCategories', fnSlice(realFile(ref, 'js/ui.js'), 'window.clearAllCategories = ')]
  ];
}

function makeJq() {
  const chain = new Proxy(function () {}, {
    get(t, k) {
      if (k === 'map') return () => ({ get: () => [] });
      if (k === 'get') return () => [];
      if (k === 'is') return () => false;
      if (k === 'val') return () => '';
      if (k === 'length') return 0;
      if (k === 'then') return undefined;
      return () => chain;
    },
    apply() { return chain; }
  });
  return new Proxy(function (sel) { if (typeof sel === 'function') sel(); return chain; }, {
    get(t, k) { return k in t ? t[k] : () => chain; }
  });
}

function makeStorage() {
  const m = new Map();
  return { getItem: k => (m.has(k) ? m.get(k) : null), setItem: (k, v) => { m.set(k, String(v)); }, removeItem: k => { m.delete(k); }, clear: () => m.clear() };
}

function makeDevice(name, o) {
  o = o || {};
  return {
    name, skew: o.skew || 0, code: o.code || null,
    ls: makeStorage(), ss: makeStorage(), idb: new Map(),
    latency: Object.assign({ default: 1500 }, o.latency || {}),
    swal: Object.assign({ compare: 'confirm', restore: 'confirm', sid: 'hold', reset: 'confirm' }, o.swal || {}),
    swalSeen: [], page: null
  };
}

const SWAL_ANSWERS = {
  confirm: { isConfirmed: true, isDenied: false, isDismissed: false, value: true },
  deny: { isConfirmed: false, isDenied: true, isDismissed: false },
  cancel: { isConfirmed: false, isDenied: false, isDismissed: true, dismiss: 'cancel' }
};
function swalKind(t) {
  if (/เทียบความคืบหน้า/.test(t)) return 'compare';
  if (/พบข้อมูลการทำค้างไว้/.test(t)) return 'restore';
  if (/ยืนยันตัวตน/.test(t)) return 'sid';
  if (/เริ่มใหม่ทั้งหมด/.test(t)) return 'reset';
  return null;
}
function makeSwal(page) {
  const close = res => { const c = page.swalCur; if (!c) return; page.swalCur = null; c.resolve(res); };
  return {
    DismissReason: { cancel: 'cancel', backdrop: 'backdrop', close: 'close', esc: 'esc', timer: 'timer' },
    fire(a, b, c) {
      const o = a && typeof a === 'object' ? a : { title: a, text: b, icon: c };
      close({ isConfirmed: false, isDenied: false, isDismissed: true });
      return new Promise(resolve => {
        const entry = { o, resolve };
        page.swalCur = entry;
        const kind = swalKind(String(o.title || ''));
        page.dev.swalSeen.push(kind || String(o.title || ''));
        const ans = kind && SWAL_ANSWERS[page.dev.swal[kind]];
        if (ans) addTimer(page, () => { if (page.swalCur === entry) close(ans); }, 500);
        else if (o.timer) addTimer(page, () => { if (page.swalCur === entry) close({ isConfirmed: false, isDenied: false, isDismissed: true, dismiss: 'timer' }); }, o.timer);
      });
    },
    close: () => close({ isConfirmed: false, isDenied: false, isDismissed: true }),
    showLoading() {}, hideLoading() {}, isLoading: () => false, isVisible: () => !!page.swalCur, getPopup: () => null,
    showValidationMessage() {}, resetValidationMessage() {},
    mixin: () => ({ fire: () => Promise.resolve({}) })
  };
}

function fakeIdb(dev) {
  return {
    transaction: () => ({
      objectStore: () => ({
        delete: k => { if (typeof k === 'string') dev.idb.delete(k); return {}; },
        put: (v, k) => { dev.idb.set(k, clone(v)); return {}; },
        get: () => ({})
      })
    })
  };
}

function openPage(dev) {
  if (dev.page) closePage(dev);
  const page = { dev, closed: false, listeners: {}, swalCur: null, reload: false };
  const noop = () => {};
  const ctx = {
    console: quietConsole(), URLSearchParams, Date: makeDate(dev.skew),
    setTimeout: (fn, ms) => addTimer(page, fn, ms, false),
    setInterval: (fn, ms) => addTimer(page, fn, ms, true),
    clearTimeout: clearTimer, clearInterval: clearTimer,
    localStorage: dev.ls, sessionStorage: dev.ss,
    location: { search: '?subject=' + SUBJECT, href: '', reload: () => { page.reload = true; } },
    document: { visibilityState: 'visible', getElementById: () => null, querySelector: () => null, addEventListener: noop },
    addEventListener: (ev, fn) => { (page.listeners[ev] = page.listeners[ev] || []).push(fn); },
    removeEventListener: noop,
    $: makeJq(), Swal: makeSwal(page),
    google: { accounts: { id: { initialize: noop, prompt: noop, renderButton: noop, disableAutoSelect: noop } } },
    IDBKeyRange: { bound: (a, b) => ({ a, b }) },
    showQuestion: noop, updateProgressHeader: noop, showSubmission: noop, preloadQuizImages: noop,
    updateSelectedCategoryStatus: noop, sortCurrentQuestions: noop, syncCategoryLimitUI: noop,
    renderAttributeFilterUI: noop, updateFastModeButtonUI: noop, closeEditModal: noop, finishLoading: noop,
    getCategoryNameById: id => id, bgToast: { fire: () => Promise.resolve({}) },
    APP: {
      questionIndex: 0, score: 0, isRandomized: false, isReviewMode: false, isFastMode: false, filterMode: 'category',
      categoryLimits: {}, currentQuestions: [], allQuestions: clone(W.bank), pendingVotesCache: {}, pendingReportsCache: {}
    }
  };
  ctx.window = ctx;
  ctx.self = ctx;
  ctx.setFilterMode = mode => { ctx.APP.filterMode = mode; };
  ctx.jQuery = ctx.$;
  vm.createContext(ctx);
  for (const [name, src] of clientScripts(dev.code)) vm.runInContext(src, ctx, { filename: name });
  ctx.openDB = async () => fakeIdb(dev);
  ctx.getCacheDB = async k => clone(dev.idb.get(k));
  ctx.setCacheDB = async (k, v) => { dev.idb.set(k, clone(v)); };
  ctx.sendWithRetry = async payload => {
    await sleep(page, dev.latency[payload.action] !== undefined ? dev.latency[payload.action] : dev.latency.default);
    return serverPost(payload);
  };
  page.ctx = ctx;
  dev.page = page;
  Promise.resolve(ctx.checkAndPromptRestoreProgress(KEY)).catch(e => W.log.push('init threw: ' + e.message));
  return page;
}

function closePage(dev) {
  const p = dev.page;
  if (!p) return;
  p.closed = true;
  W.timers = W.timers.filter(t => t.owner !== p);
  dev.page = null;
}

function login(dev, email) {
  Promise.resolve(dev.page.ctx.handleCredentialResponse({ credential: idToken(email) })).catch(e => W.log.push('login threw: ' + e.message));
}

function directToken(dev, email) {
  const r = serverPost({ action: 'checkGoogleAuth', idToken: idToken(email) });
  dev.ls.setItem('mdkku_session_token', r.sessionToken);
  dev.ls.setItem('mdkku_last_user_email', r.user.email);
  return r.sessionToken;
}

async function answer(dev, qids) {
  const ctx = dev.page.ctx;
  for (const id of qids) {
    const q = ctx.APP.currentQuestions.find(x => x.questionId === id && !x.state);
    if (!q) throw new Error(dev.name + ' cannot answer ' + id + ' (set size ' + ctx.APP.currentQuestions.length + ')');
    q.state = true;
    q.select = q.answer;
    q.attemptCount = (q.attemptCount || 0) + 1;
  }
  await ctx.saveProgressToCache();
  await drain();
}

function hide(dev) {
  const p = dev.page;
  p.ctx.document.visibilityState = 'hidden';
  (p.listeners.visibilitychange || []).forEach(f => f());
  p.ctx.document.visibilityState = 'visible';
}

function localAnswered(dev) { return answeredOf(dev.idb.get(KEY)); }

async function seedCloud(email, qids) {
  const A = makeDevice('A');
  openPage(A);
  await advance(3000);
  login(A, email);
  await advance(15000);
  await answer(A, qids);
  hide(A);
  await advance(10000);
  return A;
}

// ── cases ───────────────────────────────────────────────────────────────────
const eq = (actual, want, label) => [actual === want, `${label}: ${actual} (want ${want})`];
const hasAll = (set, want, label) => {
  const missing = want.filter(q => !set.has(q));
  return [missing.length === 0, `${label}: ${want.length - missing.length}/${want.length} present`];
};
const EA = 'user.a@kkumail.com';

const CASES = [
  ['a', 'admin logs in on a logged-out device: cloud progress survives', async () => {
    seedAdmin(EA);
    closePage(await seedCloud(EA, ids(1, 30)));
    await advance(DAY);
    const B = makeDevice('B');
    openPage(B);
    await advance(3000);
    login(B, EA);
    await advance(MIN);
    return [eq(cloud(EA).set.size, 30, 'cloud answered'), eq(localAnswered(B).size, 30, 'B local answered')];
  }],
  ['a2', 'student logs in on a logged-out device: cloud progress survives', async () => {
    const ES = 'stud.a@kkumail.com';
    seedAdmin(ES, 'Student');
    closePage(await seedCloud(ES, ids(1, 30)));
    await advance(DAY);
    const B = makeDevice('B');
    openPage(B);
    await advance(3000);
    login(B, ES);
    await advance(MIN);
    return [eq(cloud(ES).set.size, 30, 'cloud answered'), eq(localAnswered(B).size, 30, 'B local answered')];
  }],
  ['b', 'cold resume (verifySession 30s) on a device with no local state', async () => {
    seedAdmin(EA);
    const B = makeDevice('B', { latency: { verifySession: 30000 } });
    directToken(B, EA);
    closePage(await seedCloud(EA, ids(1, 30)));
    await advance(HOUR);
    openPage(B);
    await advance(2 * MIN);
    return [eq(cloud(EA).set.size, 30, 'cloud answered'), eq(localAnswered(B).size, 30, 'B local answered')];
  }],
  ['c', 'cancel the cloud prompt, continue stale local, answer + flush twice: cloud = A ∪ B', async () => {
    seedAdmin(EA);
    const B = makeDevice('B');
    directToken(B, EA);
    openPage(B);
    await advance(10000);
    await answer(B, ids(31, 40));
    closePage(B);
    await advance(HOUR);
    closePage(await seedCloud(EA, ids(1, 30)));
    await advance(HOUR);
    B.swal.compare = 'cancel';
    openPage(B);
    await advance(20000);
    await answer(B, ['Q41', 'Q42']);
    hide(B);
    await advance(10000);
    await answer(B, ['Q43']);
    hide(B);
    await advance(10000);
    return [eq(cloud(EA).set.size, 43, 'cloud answered (A 30 ∪ B 13)')];
  }],
  ['d', 'device clock 10 min behind restores, answers 5: cloud = 35', async () => {
    seedAdmin(EA);
    const B = makeDevice('B', { skew: -10 * MIN });
    directToken(B, EA);
    closePage(await seedCloud(EA, ids(1, 30)));
    await advance(MIN);
    openPage(B);
    await advance(20000);
    await answer(B, ids(31, 35));
    hide(B);
    await advance(10000);
    return [eq(cloud(EA).set.size, 35, 'cloud answered'), eq(localAnswered(B).size, 35, 'B local answered')];
  }],
  ['e', 'mixed-case Admins email still finds the lowercase progress row', async () => {
    const lc = 'mixed.case@kkumail.com';
    seedAdmin('Mixed.Case@kkumail.com');
    seedProgressRow(lc, stateWith(ids(1, 30)), W.now - DAY);
    const B = makeDevice('B');
    openPage(B);
    await advance(3000);
    login(B, lc);
    await advance(MIN);
    await advance(6 * MIN);
    openPage(B);
    await advance(MIN);
    const c = cloud(lc);
    return [eq(c.rows, 1, 'progress rows for the user'), eq(c.set.size, 30, 'cloud answered'), eq(localAnswered(B).size, 30, 'B local answered')];
  }],
  ['f', '11 logins keep at most 10 sessions and the recently used old one survives', async () => {
    const EF = 'many.logins@kkumail.com';
    seedAdmin(EF);
    const tokens = [serverPost({ action: 'checkGoogleAuth', idToken: idToken(EF) }).sessionToken];
    for (let i = 1; i < 11; i++) {
      await advance(2 * HOUR);
      serverPost({ action: 'verifySession', sessionToken: tokens[0] });
      await advance(MIN);
      tokens.push(serverPost({ action: 'checkGoogleAuth', idToken: idToken(EF) }).sessionToken);
    }
    const rows = W.server.sheets.Sessions.rows.slice(1).filter(r => r[1] === EF).length;
    await advance(10 * MIN);
    const first = serverPost({ action: 'verifySession', sessionToken: tokens[0] }).result;
    const newest = serverPost({ action: 'verifySession', sessionToken: tokens[10] }).result;
    return [[rows <= 10, `sessions after 11 logins: ${rows} (want <= 10)`], eq(first, 'success', 'recently used first token'), eq(newest, 'success', 'newest token')];
  }],
  ['g', 'explicit reset (clearAllCategories) wipes the cloud', async () => {
    seedAdmin(EA);
    const A = await seedCloud(EA, ids(1, 30));
    A.swal.compare = 'deny';
    A.page.ctx.clearAllCategories();
    await advance(5000);
    const reloaded = A.page.reload;
    openPage(A);
    await advance(MIN);
    hide(A);
    await advance(10000);
    return [eq(reloaded, true, 'reset reloads the page'), eq(cloud(EA).set.size, 0, 'cloud answered'), eq(localAnswered(A).size, 0, 'A local answered')];
  }],
  ['h', `old client (${OLD_REF}) logging in on a logged-out device: no wipe`, async () => {
    seedAdmin(EA);
    closePage(await seedCloud(EA, ids(1, 30)));
    await advance(DAY);
    const B = makeDevice('B', { code: OLD_REF });
    openPage(B);
    await advance(3000);
    login(B, EA);
    await advance(MIN);
    hide(B);
    await advance(10000);
    return [eq(cloud(EA).set.size, 30, 'cloud answered')];
  }],
  ['j', 'wrong-practice set on a device that is behind: no cloud answers merged in, cloud keeps them', async () => {
    seedAdmin(EA);
    const B = makeDevice('B');
    directToken(B, EA);
    const A = await seedCloud(EA, ids(1, 10));
    await advance(MIN);
    openPage(B);
    await advance(20000);
    const restored = localAnswered(B).size;
    B.swal.compare = 'cancel';
    await answer(A, ids(11, 30));
    hide(A);
    await advance(10000);
    const ctx = B.page.ctx;
    ctx.APP.filterMode = 'wrong-practice';
    ctx.setFilterMode('wrong-practice', true);
    ctx.studyLoadQuestions(ctx.APP.allQuestions.filter(q => ['Q41', 'Q42', 'Q43', 'Q44', 'Q45'].includes(q.questionId)));
    await drain();
    await answer(B, ['Q41', 'Q42', 'Q43']);
    hide(B);
    await advance(30000);
    const local = localAnswered(B);
    return [
      eq(restored, 10, 'B restored from cloud at setup'),
      hasAll(cloud(EA).set, ids(1, 30), 'cloud keeps main-quiz answers'),
      [local.size === 3 && ['Q41', 'Q42', 'Q43'].every(q => local.has(q)), `B wrong-practice local answered: [${[...local].join(',')}] (want Q41,Q42,Q43)`]
    ];
  }],
  ['k', 'restore prompt preempted by another Swal keeps local progress', async () => {
    seedAdmin(EA, 'Admin', '');
    const K = makeDevice('K');
    directToken(K, EA);
    openPage(K);
    await advance(10000);
    await answer(K, ids(1, 10));
    hide(K);
    await advance(10000);
    closePage(K);
    await advance(HOUR);
    K.latency.verifySession = 8000;
    K.swal.restore = 'hold';
    openPage(K);
    await advance(2 * MIN);
    return [eq(localAnswered(K).size, 10, 'K local answered'), eq(cloud(EA).set.size, 10, 'cloud answered')];
  }]
];

async function metricsRun(bankSize) {
  newWorld(bankSize);
  const EM = 'metrics@kkumail.com';
  seedAdmin(EM);
  const M = makeDevice('M');
  directToken(M, EM);
  W.metrics = freshMetrics();
  openPage(M);
  await advance(20000);
  for (let i = 1; i <= 30; i++) {
    await answer(M, ['Q' + i]);
    await advance(20000);
  }
  hide(M);
  await advance(5 * MIN);
  const m = W.metrics;
  const sheetTotal = Object.values(m.sheet).reduce((a, b) => a + b, 0);
  const progressCalls = Object.entries(m.sheet).filter(([k]) => k.startsWith('Progress.')).map(([k, v]) => `${k}=${v}`).join(' ');
  console.log(`METRICS bank=${bankSize}: saveProgress=${m.req.saveProgress || 0} getProgress=${m.req.getProgress || 0} verifySession=${m.req.verifySession || 0} ` +
    `sheetCalls=${sheetTotal} pgFetches=${m.pg} uploadBytes=${m.uploadBytes} maxStateLen=${m.maxStateLen}`);
  console.log('   Progress sheet calls: ' + progressCalls);
}

(async () => {
  const results = [];
  for (const [id, title, fn] of CASES) {
    if (ONLY && !ONLY.includes(id)) continue;
    newWorld();
    let checks;
    try { checks = await fn(); } catch (e) { checks = [[false, 'threw: ' + ((e && e.stack) || e)]]; }
    const conv = convergence();
    checks.push([conv.length === 0, 'sheet row == PG row' + (conv.length ? ' (' + conv.join('; ') + ')' : '')]);
    const pass = checks.every(c => c[0]);
    results.push(pass);
    console.log(`${pass ? 'PASS' : 'FAIL'} (${id}) ${title}`);
    for (const [ok, msg] of checks) console.log(`   ${ok ? 'ok' : 'XX'}  ${msg}`);
    if (!pass && W.log.length) console.log('   log: ' + W.log.slice(-5).join(' | '));
  }
  if (METRICS) {
    await metricsRun(50);
    await metricsRun(5000);
  }
  const failed = results.filter(p => !p).length;
  console.log(`\n${results.length - failed}/${results.length} cases pass`);
  process.exitCode = failed ? 1 : 0;
})();
