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
const LEGACY_REF = '90919bc';
const DEVICE_KEY = 'mdkku_device_id';
const SLOT_BLOB_IDX = 9;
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
  W = { now: T0, timers: [], seq: 0, metrics: freshMetrics(), pg: new Map(), log: [], hooks: {}, bank: makeBank(bankSize || 50) };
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
  const beforeRead = () => { if (W.hooks[name]) W.hooks[name](sh); };
  const sh = {
    rows,
    getName: () => name,
    getLastRow() { count('getLastRow'); return rows.length; },
    getLastColumn() { count('getLastColumn'); return lastCol(rows); },
    getRange(r, c, nr, nc) {
      count('getRange');
      beforeRead();
      return makeRange(name, rows, r, c, nr || 1, nc || 1);
    },
    getDataRange() { count('getDataRange'); beforeRead(); return makeRange(name, rows, 1, 1, rows.length, lastCol(rows)); },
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
  const k = email + '|' + subj + '|' + (b.p_device_id || 'legacy');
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
  W.pg.set(email + '|' + SUBJECT + '|legacy', { ts, state: clone(state) });
}

function decodeCells(cells) {
  const b64 = cells.filter(c => c !== '' && c != null).join('');
  if (!b64) return null;
  try { return JSON.parse(zlib.gunzipSync(Buffer.from(b64, 'base64')).toString('utf8')); } catch (e) { return { corrupt: true }; }
}

function progressRows() {
  return W.server.sheets.Progress.rows.slice(1).filter(r => r[0] !== '' && r[0] != null).map(r =>
    ({ email: r[0], subject: r[1], device: 'legacy', ts: Number(r[2]), state: decodeCells(r.slice(3)) }));
}

function slotRows() {
  const sh = W.server.sheets.ProgressSlots;
  if (!sh) return [];
  return sh.rows.map((r, i) => ({ r, row: i + 1 })).slice(1).filter(x => x.r[0] !== '' && x.r[0] != null && x.r[2] !== '' && x.r[2] != null)
    .map(({ r, row }) => ({ row, email: r[0], subject: r[1], device: r[2], ts: Number(r[3]), label: r[4], answered: Number(r[5]), mode: r[8], state: decodeCells(r.slice(SLOT_BLOB_IDX)) }));
}

const sameEmail = (a, b) => String(a).trim().toLowerCase() === String(b).trim().toLowerCase();
function deviceIdOf(dev) { return dev.ls.getItem(DEVICE_KEY); }
const DEVICE_ID_RE = /^[A-Za-z0-9_-]{8,64}$/;
const did = id => (id === 'legacy' || DEVICE_ID_RE.test(id) ? id : ('dv_' + String(id).replace(/[^A-Za-z0-9_-]/g, '_')).padEnd(8, '_'));
function slotOf(email, devOrId) {
  const id = typeof devOrId === 'string' ? did(devOrId) : deviceIdOf(devOrId);
  return slotRows().find(r => sameEmail(r.email, email) && r.subject === SUBJECT && r.device === id) || null;
}
function userSlots(email) { return slotRows().filter(r => sameEmail(r.email, email) && r.subject === SUBJECT); }
function legacyRow(email) { return progressRows().find(r => sameEmail(r.email, email) && r.subject === SUBJECT) || null; }
function legacyRowCount() { return progressRows().length; }

function answeredOf(state) {
  return new Set(((state && state.currentQuestionsState) || []).filter(s => s && s.state).map(s => s.questionId));
}

function convergence() {
  const issues = [];
  for (const r of progressRows().concat(slotRows())) {
    const pg = W.pg.get(String(r.email).trim() + '|' + r.subject + '|' + r.device);
    if (!pg) { issues.push(`PG row missing for ${r.email}/${r.device}`); continue; }
    if (pg.ts !== r.ts) issues.push(`${r.device} ts sheet ${r.ts} != pg ${pg.ts}`);
    const a = answeredOf(r.state), b = answeredOf(pg.state);
    if (a.size !== b.size || [...a].some(q => !b.has(q))) issues.push(`${r.device} answered sheet ${a.size} != pg ${b.size}`);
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
    swal: Object.assign({ compare: 'confirm', restore: 'confirm', sid: 'hold', reset: 'confirm', picker: 'dismiss' }, o.swal || {}),
    swalSeen: [], pickers: [], page: null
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
  if (/เลือกความคืบหน้า/.test(t)) return 'picker';
  return null;
}
// spec: 'dismiss' | 'hold' | { action: 'load'|'merge'|'delete', device: <device> } | { action, slotId }
function pickerAnswer(spec) {
  if (!spec || spec === 'hold') return null;
  if (spec === 'dismiss') return SWAL_ANSWERS.cancel;
  const slotId = spec.slotId ? did(spec.slotId) : deviceIdOf(spec.device);
  return { isConfirmed: true, isDenied: false, isDismissed: false, value: { action: spec.action, slotId } };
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
        if (kind === 'picker') page.dev.pickers.push(clone(page.ctx._slotPicker) || null);
        const ans = kind === 'picker' ? pickerAnswer(page.dev.swal.picker) : kind && SWAL_ANSWERS[page.dev.swal[kind]];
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
const EO = 'other.o@kkumail.com';
const sameSet = (set, want, label) => {
  const got = set ? [...set] : [];
  const ok = !!set && set.size === want.length && want.every(q => set.has(q));
  return [ok, `${label}: ${got.length} answered${ok ? '' : ' [' + got.slice(0, 6).join(',') + (got.length > 6 ? ',…' : '') + ']'} (want ${want.length}: ${want[0]}..${want[want.length - 1]})`];
};
const pickerCount = dev => dev.swalSeen.filter(k => k === 'picker').length;
const slotSet = (email, devOrId) => { const s = slotOf(email, devOrId); return s ? answeredOf(s.state) : null; };
const slotSheetLen = () => (W.server.sheets.ProgressSlots ? W.server.sheets.ProgressSlots.rows.length : 0);

function tok(email) { return serverPost({ action: 'checkGoogleAuth', idToken: idToken(email) }).sessionToken; }
function summaryOf(state) {
  const qs = state.currentQuestionsState || [];
  return { answered: qs.filter(e => e.state).length, total: qs.length, correct: qs.filter(e => e.state && e.select === 'A').length };
}
function srvSave(token, deviceId, state, extra) {
  return serverPost(Object.assign({ action: 'saveProgress', sessionToken: token, subject: SUBJECT, deviceId: did(deviceId), label: 'dev ' + deviceId, summary: summaryOf(state), state }, extra || {}));
}
function srvGet(token, deviceId, slotId) {
  const p = { action: 'getProgress', sessionToken: token, subject: SUBJECT, deviceId: did(deviceId) };
  if (slotId) p.slotId = did(slotId);
  return serverPost(p);
}
function deleteRowBeforeNthRead(sheetName, n, rowToDelete) {
  let calls = 0;
  W.hooks[sheetName] = sh => { if (++calls === n) { delete W.hooks[sheetName]; sh.deleteRow(rowToDelete); } };
}
async function loggedOutAnswers(dev, qids) {
  openPage(dev);
  await advance(3000);
  await answer(dev, qids);
}

const CASES = [
  ['a', 'admin logs in on a logged-out device: cloud progress survives', async () => {
    seedAdmin(EA);
    const A = await seedCloud(EA, ids(1, 30));
    closePage(A);
    await advance(DAY);
    const B = makeDevice('B');
    openPage(B);
    await advance(3000);
    login(B, EA);
    await advance(MIN);
    return [sameSet(slotSet(EA, A), ids(1, 30), 'A slot'), eq(localAnswered(B).size, 30, 'B local answered')];
  }],
  ['a2', 'student logs in on a logged-out device: cloud progress survives', async () => {
    const ES = 'stud.a@kkumail.com';
    seedAdmin(ES, 'Student');
    const A = await seedCloud(ES, ids(1, 30));
    closePage(A);
    await advance(DAY);
    const B = makeDevice('B');
    openPage(B);
    await advance(3000);
    login(B, ES);
    await advance(MIN);
    return [sameSet(slotSet(ES, A), ids(1, 30), 'A slot'), eq(localAnswered(B).size, 30, 'B local answered')];
  }],
  ['b', 'cold resume (verifySession 30s) on a device with no local state', async () => {
    seedAdmin(EA);
    const B = makeDevice('B', { latency: { verifySession: 30000 } });
    directToken(B, EA);
    const A = await seedCloud(EA, ids(1, 30));
    closePage(A);
    await advance(HOUR);
    openPage(B);
    await advance(2 * MIN);
    return [sameSet(slotSet(EA, A), ids(1, 30), 'A slot'), eq(localAnswered(B).size, 30, 'B local answered')];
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
    const A = await seedCloud(EA, ids(1, 30));
    closePage(A);
    await advance(HOUR);
    openPage(B);
    await advance(20000);
    await answer(B, ['Q41', 'Q42']);
    hide(B);
    await advance(10000);
    await answer(B, ['Q43']);
    hide(B);
    await advance(10000);
    return [sameSet(slotSet(EA, B), ids(31, 43), 'B slot'), hasAll(slotSet(EA, A) || new Set(), ids(1, 30), 'A slot')];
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
    return [sameSet(slotSet(EA, B), ids(1, 35), 'B slot'), eq(localAnswered(B).size, 35, 'B local answered')];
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
    return [
      eq(legacyRowCount() === 1 && userSlots(lc).length === 0, true, 'one legacy row, no slot rows'),
      eq(localAnswered(B).size, 30, 'B local answered')
    ];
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
    const before = slotSet(EA, A);
    A.page.ctx.clearAllCategories();
    await advance(5000);
    const reloaded = A.page.reload;
    openPage(A);
    await advance(MIN);
    hide(A);
    await advance(10000);
    const a = slotOf(EA, A);
    return [sameSet(before, ids(1, 30), 'A slot before reset'), eq(reloaded, true, 'reset reloads the page'), eq(!a || a.answered === 0, true, 'A slot absent or empty'), eq(localAnswered(A).size, 0, 'A local answered')];
  }],
  ['h', `old client (${OLD_REF}) logging in on a logged-out device: no wipe`, async () => {
    seedAdmin(EA);
    const A = await seedCloud(EA, ids(1, 30));
    closePage(A);
    await advance(DAY);
    const B = makeDevice('B', { code: OLD_REF });
    openPage(B);
    await advance(3000);
    login(B, EA);
    await advance(MIN);
    hide(B);
    await advance(10000);
    return [sameSet(slotSet(EA, A), ids(1, 30), 'A slot')];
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
    const wp = ['Q41', 'Q42', 'Q43'];
    const leaked = slotRows().concat(progressRows()).filter(r => sameEmail(r.email, EA) && wp.some(q => answeredOf(r.state).has(q)));
    return [
      eq(restored, 10, 'B restored from cloud at setup'),
      sameSet(slotSet(EA, A), ids(1, 30), 'A slot keeps main-quiz answers'),
      eq(leaked.length, 0, 'slot or legacy rows holding wrong-practice Q41-43'),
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
    return [eq(localAnswered(K).size, 10, 'K local answered'), sameSet(slotSet(EA, K), ids(1, 10), 'K slot')];
  }],
  ['s1', 'two devices keep separate slots: neither overwrites nor merges the other', async () => {
    seedAdmin(EA);
    const B = makeDevice('B');
    await loggedOutAnswers(B, ids(31, 40));
    const A = await seedCloud(EA, ids(1, 30));
    closePage(A);
    login(B, EA);
    await advance(MIN);
    hide(B);
    await advance(10000);
    const a = slotOf(EA, A), b = slotOf(EA, B);
    return [
      eq(userSlots(EA).length, 2, 'slot rows for the user'),
      sameSet(a && answeredOf(a.state), ids(1, 30), 'A slot'),
      sameSet(b && answeredOf(b.state), ids(31, 40), 'B slot'),
      sameSet(localAnswered(B), ids(31, 40), 'B local after dismissing the picker'),
      eq(legacyRowCount(), 0, 'legacy Progress rows written by new clients')
    ];
  }],
  ['s2', 'a row deleted between getProgress reads never returns another user\'s blob', async () => {
    const [E1, EV, E2, E3, EW, E4] = ['o1', 'v', 'o2', 'o3', 'w', 'o4'].map(n => n + '@kkumail.com');
    [E1, EV, E2, E3, EW, E4].forEach(e => seedAdmin(e, 'Student'));
    const T = {};
    [E1, EV, E2, E3, EW, E4].forEach(e => { T[e] = tok(e); });
    const sets = { [E1]: ids(1, 3), [EV]: ids(10, 14), [E2]: ids(20, 27), [E3]: ids(30, 31), [EW]: ids(40, 45), [E4]: ids(46, 50) };

    seedProgressRow(E1, stateWith(sets[E1]), W.now - 3 * MIN);
    seedProgressRow(EV, stateWith(sets[EV]), W.now - 2 * MIN);
    seedProgressRow(E2, stateWith(sets[E2]), W.now - MIN);
    deleteRowBeforeNthRead('Progress', 2, 2);
    const legacyRes = serverPost({ action: 'getProgress', sessionToken: T[EV], subject: SUBJECT });
    const firedLegacy = !W.hooks.Progress;
    W.hooks = {};
    W.server.sheets.Progress.rows.splice(1);
    W.pg.clear();

    for (const e of [E1, EV, E2, E3, EW, E4]) {
      const st = stateWith(sets[e]);
      st.rev = 0;
      srvSave(T[e], 'd-' + e, st);
      await advance(MIN);
    }
    const slotLegacyRows = legacyRowCount();
    deleteRowBeforeNthRead('ProgressSlots', 2, 2);
    const ownRes = srvGet(T[EV], 'd-' + EV);
    const firedOwn = !W.hooks.ProgressSlots;
    deleteRowBeforeNthRead('ProgressSlots', 2, 2);
    const pickRes = srvGet(T[EW], 'd-other', 'd-' + EW);
    const firedPick = !W.hooks.ProgressSlots;
    W.hooks = {};
    const own = ownRes.own && ownRes.own.state;
    return [
      eq(firedLegacy, true, 'row deleted during legacy getProgress'),
      sameSet(legacyRes.state && answeredOf(legacyRes.state), sets[EV], 'legacy getProgress after a row above moved'),
      eq(slotLegacyRows, 0, 'slot saves never touch legacy Progress'),
      eq(firedOwn, true, 'row deleted during own-slot getProgress'),
      sameSet(own && answeredOf(own), sets[EV], 'own-slot listing read after a row above moved'),
      eq(firedPick, true, 'row deleted during slotId getProgress'),
      sameSet(pickRes.state && answeredOf(pickRes.state), sets[EW], 'slotId read after a row above moved')
    ];
  }],
  ['s3', 'cap 5 per subject: a 6th device overwrites the least-recently-saved slot in place', async () => {
    seedAdmin(EA);
    seedAdmin(EO, 'Student');
    const t = tok(EA), to = tok(EO);
    const revs = {};
    const save = async (token, dev, qids) => {
      const st = stateWith(qids);
      st.rev = revs[dev] || 0;
      const r = srvSave(token, dev, st);
      revs[dev] = r.rev;
      await advance(MIN);
      return r;
    };
    await save(t, 'd1', ['Q1']);
    await save(to, 'o1', ['Q9']);
    for (const d of ['d2', 'd3', 'd4', 'd5']) await save(t, d, ['Q' + d.slice(1)]);
    await save(t, 'd1', ['Q1', 'Q11']);
    const d2Row = (slotOf(EA, 'd2') || {}).row;
    const oBefore = slotOf(EO, 'o1');
    const sheetLen = W.server.sheets.ProgressSlots ? W.server.sheets.ProgressSlots.rows.length : 0;
    await save(t, 'd6', ['Q6']);
    const devs = userSlots(EA).map(r => r.device).sort();
    const oAfter = slotOf(EO, 'o1');
    return [
      eq(devs.join(','), ['d1', 'd3', 'd4', 'd5', 'd6'].map(did).join(','), 'slots after the 6th device'),
      eq(d2Row !== undefined && (slotOf(EA, 'd6') || {}).row === d2Row, true, 'd6 reuses the evicted d2 row'),
      eq(W.server.sheets.ProgressSlots ? W.server.sheets.ProgressSlots.rows.length : 0, sheetLen, 'sheet length unchanged by eviction'),
      eq(!!oBefore && !!oAfter && oBefore.row === oAfter.row && oAfter.answered === 1, true, 'other user\'s slot untouched'),
      eq(W.metrics.sheet['ProgressSlots.deleteRow'] || 0, 0, 'deleteRow calls on ProgressSlots')
    ];
  }],
  ['s4', 'reset clears only this device\'s slot and nothing resurrects it silently', async () => {
    seedAdmin(EA);
    const A = await seedCloud(EA, ids(1, 30));
    closePage(A);
    await advance(HOUR);
    const B = makeDevice('B');
    directToken(B, EA);
    openPage(B);
    await advance(MIN);
    const restored = localAnswered(B).size;
    B.page.ctx.clearAllCategories();
    await advance(5000);
    openPage(B);
    await advance(MIN);
    hide(B);
    await advance(10000);
    const bSlot = slotOf(EA, B), aSlot = slotOf(EA, A);
    const localReset = localAnswered(B).size, pickReset = pickerCount(B);
    openPage(B);
    await advance(MIN);
    const localAgain = localAnswered(B).size, pickAgain = pickerCount(B);
    openPage(A);
    await advance(MIN);
    await answer(A, ids(31, 35));
    hide(A);
    await advance(10000);
    closePage(A);
    openPage(B);
    await advance(MIN);
    return [
      eq(restored, 30, 'fresh B silently restored the only slot'),
      eq(localReset, 0, 'B local after reset + reload'),
      eq(!bSlot || bSlot.answered === 0, true, 'B slot after reset is absent or empty'),
      sameSet(aSlot && answeredOf(aSlot.state), ids(1, 30), 'A slot after B reset'),
      eq(pickReset + pickAgain, 0, 'pickers after reset with no newer foreign save'),
      eq(localAgain, 0, 'B local on the next open (no silent resurrection)'),
      eq(localAnswered(B).size, 0, 'B local after A saves again (picker, not silent)'),
      eq(pickerCount(B), 1, 'pickers once A saves a newer rev')
    ];
  }],
  ['s5', 'dismissing the picker does not re-prompt until a foreign slot moves on', async () => {
    seedAdmin(EA);
    const B = makeDevice('B');
    await loggedOutAnswers(B, ids(31, 35));
    closePage(B);
    const A = await seedCloud(EA, ids(1, 30));
    closePage(A);
    directToken(B, EA);
    openPage(B);
    await advance(MIN);
    hide(B);
    await advance(10000);
    const p1 = pickerCount(B);
    openPage(B);
    await advance(MIN);
    openPage(B);
    await advance(MIN);
    const p2 = pickerCount(B);
    openPage(A);
    await advance(MIN);
    await answer(A, ['Q36']);
    hide(A);
    await advance(10000);
    closePage(A);
    openPage(B);
    await advance(MIN);
    return [
      eq(p1, 1, 'pickers on first open'),
      eq(p2, 1, 'pickers after two more opens'),
      eq(pickerCount(B), 2, 'pickers after A saves again'),
      sameSet(localAnswered(B), ids(31, 35), 'B local kept through dismissals')
    ];
  }],
  ['s6', 'picker Merge keeps unsaved local answers; Merge is off across modes', async () => {
    seedAdmin(EA);
    const B = makeDevice('B');
    await loggedOutAnswers(B, ids(31, 40));
    const A = await seedCloud(EA, ids(1, 30));
    closePage(A);
    B.swal.picker = { action: 'merge', device: A };
    login(B, EA);
    await advance(MIN);
    hide(B);
    await advance(10000);
    const seen = B.pickers[0];
    const offered = seen && seen.slots && seen.slots.find(s => s.slotId === deviceIdOf(A));
    const bSlot = slotOf(EA, B), aSlot = slotOf(EA, A);

    const t = tok(EA);
    const st = stateWith(ids(41, 45));
    st.filterMode = 'attribute';
    st.rev = 0;
    srvSave(t, 'd-attr', st);
    await advance(MIN);
    const C = makeDevice('C');
    await loggedOutAnswers(C, ids(46, 48));
    C.swal.picker = { action: 'merge', slotId: 'd-attr' };
    login(C, EA);
    await advance(MIN);
    hide(C);
    await advance(10000);
    const cSeen = C.pickers[0];
    const attr = cSeen && cSeen.slots && cSeen.slots.find(s => s.slotId === did('d-attr'));
    const attrSlot = slotOf(EA, 'd-attr');
    return [
      eq(!!offered && offered.canMerge, true, 'A slot offered with Merge enabled'),
      sameSet(localAnswered(B), ids(1, 40), 'B local after Merge'),
      sameSet(bSlot && answeredOf(bSlot.state), ids(1, 40), 'B slot after Merge'),
      sameSet(aSlot && answeredOf(aSlot.state), ids(1, 30), 'A slot untouched by Merge'),
      eq(!!attr && attr.canMerge === false, true, 'attribute slot offered with Merge disabled for a category device'),
      sameSet(localAnswered(C), ids(46, 48), 'C local after a refused cross-mode Merge'),
      eq(!!attrSlot && attrSlot.mode === 'attribute' && attrSlot.answered === 5, true, 'attribute slot untouched')
    ];
  }],
  ['s7', 'no new slot row at 0 answers; the first answer creates one', async () => {
    seedAdmin(EA);
    const Z = makeDevice('Z');
    directToken(Z, EA);
    openPage(Z);
    await advance(MIN);
    hide(Z);
    await advance(10000);
    const st = stateWith([]);
    st.rev = 0;
    const zero = srvSave(tok(EA), 'd-zero', st);
    const rows0 = userSlots(EA).length;
    await answer(Z, ['Q1']);
    hide(Z);
    await advance(10000);
    const z = slotOf(EA, Z);
    return [
      eq(zero.result, 'success', 'server answer to a 0-answer save'),
      eq(rows0, 0, 'slot rows after 0-answer saves'),
      eq(userSlots(EA).length, 1, 'slot rows after the first answer'),
      eq(z && z.answered, 1, 'Z slot answered column')
    ];
  }],
  ['s8', `legacy client (${LEGACY_REF}) and a slot client share one account without wiping each other`, async () => {
    seedAdmin(EA);
    const O = makeDevice('O', { code: LEGACY_REF });
    openPage(O);
    await advance(3000);
    login(O, EA);
    await advance(15000);
    await answer(O, ids(1, 30));
    hide(O);
    await advance(10000);
    closePage(O);
    const legacy0 = legacyRow(EA);
    await advance(HOUR);
    const N = makeDevice('N');
    directToken(N, EA);
    openPage(N);
    await advance(MIN);
    const restored = localAnswered(N).size;
    await answer(N, ids(31, 35));
    hide(N);
    await advance(10000);
    closePage(N);
    const legacy1 = legacyRow(EA);
    await advance(HOUR);
    openPage(O);
    await advance(MIN);
    const oReopen = localAnswered(O);
    await answer(O, ids(36, 40));
    hide(O);
    await advance(10000);
    const legacy2 = legacyRow(EA), n = slotOf(EA, N);
    return [
      eq(restored, 30, 'N silently restored the legacy slot'),
      eq(!!legacy0 && !!legacy1 && legacy1.ts === legacy0.ts, true, 'legacy row untouched by the slot client'),
      sameSet(n && answeredOf(n.state), ids(1, 35), 'N slot'),
      hasAll(oReopen, ids(1, 30), 'legacy client local on reopen'),
      sameSet(legacy2 && answeredOf(legacy2.state), ids(1, 30).concat(ids(36, 40)), 'legacy row after the legacy client saves again'),
      sameSet(slotOf(EA, N) && answeredOf(slotOf(EA, N).state), ids(1, 35), 'N slot after the legacy client saves')
    ];
  }],
  ['s9', 'deletes clear rows in place, Load over the own slot replaces it, a corrupt legacy blob is listed not fatal', async () => {
    seedAdmin(EA);
    seedAdmin(EO, 'Student');
    const EL = 'load.l@kkumail.com', EC = 'corrupt.c@kkumail.com';
    seedAdmin(EL, 'Student');
    seedAdmin(EC, 'Student');
    const ownSlotDevice = async (email, qids) => {
      const D = makeDevice('D-' + email);
      directToken(D, email);
      openPage(D);
      await advance(10000);
      await answer(D, qids);
      hide(D);
      await advance(10000);
      closePage(D);
      await advance(MIN);
      return D;
    };
    const foreign = (email, slotId, qids) => {
      const st = stateWith(qids);
      st.rev = 0;
      return srvSave(tok(email), slotId, st);
    };
    const del = (email, slotId) => serverPost({ action: 'deleteProgressSlot', sessionToken: tok(email), subject: SUBJECT, slotId: did(slotId) });

    const B = await ownSlotDevice(EA, ids(31, 40));
    foreign(EA, 'd-del', ids(1, 30));
    await advance(MIN);
    const delRow = (slotOf(EA, 'd-del') || {}).row;
    const lenBefore = slotSheetLen();
    B.swal.picker = { action: 'delete', slotId: 'd-del' };
    openPage(B);
    await advance(MIN);
    const raw = delRow ? W.server.sheets.ProgressSlots.rows[delRow - 1] : null;
    const pickerDeleted = !!delRow && !slotOf(EA, 'd-del') && !!raw && sameEmail(raw[0], EA) && raw[1] === SUBJECT;
    const lenAfter = slotSheetLen();
    hide(B);
    await advance(10000);
    closePage(B);

    foreign(EO, 'd-eo', ids(1, 4));
    await advance(MIN);
    const crossRes = del(EA, 'd-eo');
    const eoAfter = slotOf(EO, 'd-eo');

    seedProgressRow(EA, stateWith(ids(1, 5)), W.now - DAY);
    const progLen = W.server.sheets.Progress.rows.length;
    const hadLegacy = legacyRow(EA) !== null;
    const legacyDel = del(EA, 'legacy');
    const progLenAfter = W.server.sheets.Progress.rows.length;
    const legacyGone = legacyRow(EA) === null;

    const L = await ownSlotDevice(EL, ids(31, 40));
    foreign(EL, 'd-src', ids(1, 30));
    await advance(MIN);
    L.swal.picker = { action: 'load', slotId: 'd-src' };
    openPage(L);
    await advance(MIN);
    const lLocal = localAnswered(L);
    hide(L);
    await advance(10000);
    closePage(L);

    W.server.sheets.Progress.rows.push([EC, SUBJECT, W.now - DAY, 'not a gzip blob ###']);
    foreign(EC, 'd-ec', ids(1, 3));
    await advance(MIN);
    const tc = tok(EC);
    const slotGet = srvGet(tc, 'd-other');
    const legacyGet = serverPost({ action: 'getProgress', sessionToken: tc, subject: SUBJECT });
    const corruptDel = del(EC, 'legacy');
    const slotGet2 = srvGet(tc, 'd-other');
    return [
      eq(pickerDeleted, true, 'picker Delete blanks the slot in place, Email/Subject kept'),
      eq(lenBefore > 1 && lenAfter === lenBefore, true, `ProgressSlots length unchanged by Delete (${lenBefore} -> ${lenAfter})`),
      sameSet(slotSet(EA, B), ids(31, 40), 'B slot after deleting another slot'),
      eq(!!eoAfter && eoAfter.answered === 4, true, 'EA deleting EO\'s slotId leaves EO untouched (' + crossRes.result + ')'),
      eq(hadLegacy && legacyDel.result === 'success' && legacyGone, true, 'delete legacy blanks the Progress row'),
      eq(progLenAfter, progLen, 'Progress length unchanged by legacy delete'),
      sameSet(lLocal, ids(1, 30), 'L local after Load'),
      sameSet(slotSet(EL, L), ids(1, 30), 'L own slot after Load + flush'),
      sameSet(slotSet(EL, 'd-src'), ids(1, 30), 'Load source slot untouched'),
      eq(slotGet.result, 'success', 'deviceId getProgress with a corrupt legacy blob'),
      eq(!!(slotGet.slots || []).find(s => s.slotId === 'legacy' && s.corrupt), true, 'corrupt legacy listed as corrupt'),
      eq(!!(slotGet.slots || []).find(s => s.slotId === did('d-ec') && s.answered === 3), true, 'other slots still listed'),
      eq(legacyGet.message, 'corrupt progress blob', 'legacy getProgress still reports the corrupt blob'),
      eq(corruptDel.result === 'success' && !(slotGet2.slots || []).some(s => s.slotId === 'legacy'), true, 'Delete clears the corrupt legacy row')
    ];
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
