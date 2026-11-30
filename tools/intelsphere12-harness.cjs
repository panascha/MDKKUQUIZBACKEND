// Offline harness for the IntelSphere 12-model registry, strict exec, and Multi-AI verify chains.
// Run from MDKKUQUIZBACKEND/: node tools/intelsphere12-harness.cjs
const fs = require('fs');
const path = require('path');
const vm = require('vm');
const crypto = require('crypto');

const ROOT = path.join(__dirname, '..');
const FILES = ['config.gs', 'maintenance.gs', 'intelsphere.gs', 'ai-gemini.gs', 'verify-questions.gs', 'verify-student.gs'];

const LIVE_12 = ['deepseek-v4.1-flash-maas', 'gemini-4-argon', 'gemini-4-hydrogen', 'gemini-4-carbon', 'gemini-3.8-flash',
  'gemma4-e4b', 'gemma4-12b', 'gemma4-26b', 'qwen3.8-27b', 'medgemma1.5-4b', 'grok-4.7', 'glm-5.2-maas'];
const RETIRED = ['deepseek-v4-pro', 'claude-sonnet-4.5', 'claude-sonnet-5.5', 'grok-4.5', 'gemini-3.5-flash-lite'];

let pass = 0, fail = 0;
function ok(cond, label, extra) {
  if (cond) { pass++; return; }
  fail++;
  console.log('FAIL  ' + label + (extra !== undefined ? '  ' + JSON.stringify(extra) : ''));
}
function throws(fn, re, label) {
  try { fn(); ok(false, label, 'did not throw'); }
  catch (e) { ok(re.test(e.message), label, e.message); }
}

function makeCache() {
  const store = new Map(), ttls = new Map();
  return {
    store, ttls,
    get: k => (store.has(k) ? store.get(k) : null),
    put: (k, v, t) => { store.set(k, v); ttls.set(k, t); },
    remove: k => { store.delete(k); ttls.delete(k); },
  };
}

const ctx = {
  console: { log() {}, warn() {}, error() {}, info() {} },
  Date, JSON, Math, Object, Array, String, Number, RegExp, Error, isNaN, parseInt, parseFloat,
  Utilities: {
    DigestAlgorithm: { MD5: 'md5' }, Charset: { UTF_8: 'utf8' },
    computeDigest: (alg, s) => Array.from(crypto.createHash(alg).update(s, 'utf8').digest()).map(b => (b > 127 ? b - 256 : b)),
    formatDate: d => new Date(d).toISOString().slice(0, 10),
    getUuid: () => crypto.randomUUID(),
    base64Encode: b => Buffer.from(b).toString('base64'),
    sleep() {},
  },
  PropertiesService: { getScriptProperties: () => ({ getProperty: () => null, setProperty() {} }) },
  LockService: { getScriptLock: () => ({ tryLock: () => true, releaseLock() {} }) },
  SpreadsheetApp: {
    flush() {},
    openById: () => ({
      getSheetByName: () => ({
        getLastColumn: () => 3,
        getRange: () => ({ getValues: () => [['API_Key', 'Last_Used', 'Status']], setValue() {} }),
      }),
    }),
  },
};
const scriptCache = makeCache();
ctx.CacheService = { getScriptCache: () => scriptCache };
vm.createContext(ctx);
for (const f of FILES) vm.runInContext(fs.readFileSync(path.join(ROOT, f), 'utf8'), ctx, { filename: f });

// ---- stubs layered over the loaded globals -------------------------------
ctx.execBudgetExhausted_ = () => false;
ctx.execRemainingMs_ = () => 300000;
ctx.isModelDown_ = () => false;
ctx.isModelCoolingDown_ = () => false;
ctx.markModelUnavailable_ = () => {};
ctx.clearModelUnavailable_ = () => {};
ctx.updateAIUsage = () => {};
ctx.handleGemini429_ = () => {};

const CATALOG = {};
for (const id of LIVE_12) (CATALOG[ctx.inferProviderFromModel(id)] ||= []).push(id);
ctx.getIntelSphereModelCatalog = () => CATALOG;

// IntelSphere transport: keys per provider + scripted HTTP per model
let keyQueue;          // requestedProvider -> array of keyObjs handed out in order
let httpScript;        // model -> function(callIndex) -> {code, body}
let fetchLog, keyLog, aiStudioKeyCalls;
let getLog, contentLog, imgGetCode;   // image GETs, request content per chat call, status of image GETs
function resetIntel() {
  keyQueue = {}; httpScript = {}; fetchLog = []; keyLog = []; aiStudioKeyCalls = [];
  getLog = []; contentLog = []; imgGetCode = 200;
}
ctx.getActiveIntelSphereKey = (prov) => {
  keyLog.push(prov);
  const q = keyQueue[prov];
  if (q && q.length) return q.length > 1 ? q.shift() : q[0];
  return { provider: prov, key: 'k-' + prov, rowIndex: 2, remainingCol: 3 };
};
ctx.UrlFetchApp = {
  fetch: (url, opts) => {
    if (!opts.payload) { // image GET (verifyImageData_)
      getLog.push(url);
      return {
        getResponseCode: () => imgGetCode,
        getBlob: () => ({ getContentType: () => 'image/png', getBytes: () => [1, 2, 3] }),
      };
    }
    const p = JSON.parse(opts.payload);
    fetchLog.push(p.model);
    contentLog.push(p.messages[0].content);
    const s = httpScript[p.model];
    const r = s ? s(fetchLog.filter(m => m === p.model).length) : { code: 200, body: { choices: [{ message: { content: '{"choice":1,"rationale":"x"}' } }] } };
    const text = typeof r.body === 'string' ? r.body : JSON.stringify(r.body);
    return { getResponseCode: () => r.code, getContentText: () => text };
  },
};
const answer = c => () => ({ code: 200, body: { choices: [{ message: { content: JSON.stringify({ choice: c, rationale: 'r' }) } }] } });
const http = code => () => ({ code, body: code === 401 ? { error: 'boom' } : 'upstream down' });

// AI Studio transport
let geminiFetches, geminiScript;
ctx.getAvailableAIKey = (prov, preferred) => {
  aiStudioKeyCalls.push(preferred);
  return { key: 'g', model: preferred, fallbackModels: ['gemini-3.8-flash', 'gemini-3.6-flash', 'gemini-3.5-flash', 'gemini-3.1-flash-lite'] };
};
ctx.geminiFetchOnce_ = (model) => {
  geminiFetches.push(model);
  const s = geminiScript[model];
  return s ? s() : { ok: true, text: '{"choice":1,"verifiedAnswer":1,"rationale":"g"}' };
};
function resetGemini() { geminiFetches = []; geminiScript = {}; }

// ==== 1. registry + classification ========================================
const expectProv = {
  'deepseek-v4.1-flash-maas': 'Deepseek', 'gemini-4-argon': 'Gemini', 'gemini-4-hydrogen': 'Gemini', 'gemini-4-carbon': 'Gemini',
  'gemini-3.8-flash': 'Gemini', 'gemma4-e4b': 'KKULocal', 'gemma4-12b': 'KKULocal', 'gemma4-26b': 'KKULocal', 'qwen3.8-27b': 'KKULocal',
  'medgemma1.5-4b': 'KKULocal', 'grok-4.7': 'xAI', 'glm-5.2-maas': 'ZAI',
};
for (const id of LIVE_12) ok(ctx.inferProviderFromModel(id) === expectProv[id], 'provider ' + id, ctx.inferProviderFromModel(id));
ok(ctx.verifyLiveModels_(CATALOG).length === 12, 'all 12 live models belong to an active provider', ctx.verifyLiveModels_(CATALOG));
for (const p of ctx.INTELSPHERE_PROVIDER_PRIORITY) {
  ok(LIVE_12.includes(ctx.PROVIDER_MODEL_MAP[p]), 'MODEL_MAP[' + p + '] is live', ctx.PROVIDER_MODEL_MAP[p]);
  ok(typeof ctx.INTELSPHERE_LIMITS[p] === 'number', 'LIMITS has ' + p);
}
ok(ctx.INTELSPHERE_LIMITS.ZAI === 100000, 'ZAI limit 100000');
ok(ctx.INTELSPHERE_LIMITS.Claude !== undefined, 'dormant Claude limit kept');
ok(ctx.INTELSPHERE_MAX_ATTEMPTS >= 12, 'key-rotation attempts not tied to PRIORITY length');
ok(LIVE_12.includes(ctx.GLOSSARY_MODEL) && LIVE_12.includes(ctx.HIGHYIELD_MODEL), 'glossary/high-yield models live',
  [ctx.GLOSSARY_MODEL, ctx.HIGHYIELD_MODEL]);

// ==== 2. key-validator probe chain ========================================
const probes = ctx.intelSphereProbeModels_(CATALOG).slice(0, ctx.INTELSPHERE_VALIDATE_MAX_PROBES);
ok(probes.length === 3 && probes.every(m => LIVE_12.includes(m)), 'probe chain = 3 live models', probes);
ok(!probes.some(m => RETIRED.includes(m)), 'probe chain has no retired id', probes);
const cls = ctx.classifyIntelSphereProbe_;
ok(cls(200, '{}') === 'valid', 'probe 200 -> valid');
ok(cls(401, '{"error":"API key reached daily limit for Deepseek"}') === 'valid', 'probe daily-limit -> valid');
ok(cls(401, '{"error":"Invalid API key"}') === 'invalid', 'probe Invalid API key -> invalid');
ok(cls(401, '{"error":"Invalid model: deepseek-v4-pro"}') === 'next', 'probe Invalid model -> next');
ok(cls(401, '{"error":{"message":"Invalid API key"}}') === 'invalid', 'probe nested error object -> invalid');
ok(cls(503, 'Vertex AI is unavailable') === 'next', 'probe 503 -> next');

// ==== 3. vision whitelist (2026-11-29 live probe) =========================
for (const id of LIVE_12) ok(ctx.isVisionModel(id) === (id !== 'glm-5.2-maas'), 'isVisionModel ' + id, ctx.isVisionModel(id));
ok(ctx.verifyCandidateVision_('glm-5.2-maas') === false, 'verifyCandidateVision_ glm false');
ok(ctx.verifyCandidateVision_('grok-4.7') === true, 'verifyCandidateVision_ intel vision true');
ok(ctx.verifyCandidateVision_('aistudio:gemini-3.5-flash-lite') === true, 'verifyCandidateVision_ aistudio true');
ctx.VERIFY_IMAGE_TRANSPORT = 'none';
ok(ctx.verifyCandidateVision_('grok-4.7') === false && ctx.verifyCandidateVision_('aistudio:gemini-3.5-flash') === true,
  'transport none: intel non-vision, aistudio still vision');
ctx.VERIFY_IMAGE_TRANSPORT = 'https';

// ==== 4. strict executeChatbotQuery =======================================
resetIntel();
keyQueue.Deepseek = [{ provider: 'xAI', key: 'kx', rowIndex: 2, remainingCol: 3 }];
throws(() => ctx.executeChatbotQuery('p', 'deepseek-v4.1-flash-maas', 1, null, null, { strict: true }), /strict/, 'strict: provider mismatch throws');
ok(fetchLog.length === 0, 'strict: provider mismatch makes no HTTP call', fetchLog);

resetIntel();
keyQueue.Deepseek = [{ provider: 'xAI', key: 'kx', rowIndex: 2, remainingCol: 3 }];
const loose = ctx.executeChatbotQuery('p', 'deepseek-v4.1-flash-maas', 1, null, null);
ok(loose.servedModel === 'grok-4.7' && loose.switched === true, 'non-strict still rotates provider and reports it', loose.servedModel);

resetIntel();
ctx.getActiveIntelSphereKey = (prov) => { keyLog.push(prov); return null; };
throws(() => ctx.executeChatbotQuery('p', 'grok-4.7', 1, null, null, { strict: true }), /strict/, 'strict: no key throws');
ok(aiStudioKeyCalls.length === 0, 'strict: never touches the legacy Gemini pool', aiStudioKeyCalls);
ctx.getActiveIntelSphereKey = (prov) => {
  keyLog.push(prov);
  const q = keyQueue[prov];
  if (q && q.length) return q.length > 1 ? q.shift() : q[0];
  return { provider: prov, key: 'k-' + prov, rowIndex: 2, remainingCol: 3 };
};

resetIntel();
httpScript['gemini-4-carbon'] = () => ({ code: 401, body: { error: 'Invalid model: gemini-4-carbon' } });
throws(() => ctx.executeChatbotQuery('p', 'gemini-4-carbon', 1, null, null, { strict: true }), /invalid model/, 'strict: Invalid model throws');
ok(fetchLog.join() === 'gemini-4-carbon', 'strict: no flagship retry after Invalid model', fetchLog);

resetIntel();
keyQueue.ZAI = [{ provider: 'ZAI', key: 'z1', rowIndex: 2, remainingCol: 3 }, { provider: 'Gemini', key: 'g1', rowIndex: 3, remainingCol: 3 }];
httpScript['glm-5.2-maas'] = () => ({ code: 401, body: { error: 'API key reached daily limit' } });
throws(() => ctx.executeChatbotQuery('p', 'glm-5.2-maas', 1, null, null, { strict: true }), /strict/, 'strict: opts survive daily-limit recursion');
ok(fetchLog.join() === 'glm-5.2-maas', 'strict: recursion did not call another provider', fetchLog);

resetIntel();
keyQueue.ZAI = [{ provider: 'ZAI', key: 'z1', rowIndex: 2, remainingCol: 3 }, { provider: 'ZAI', key: 'z2', rowIndex: 3, remainingCol: 3 }];
httpScript['glm-5.2-maas'] = n => (n === 1 ? { code: 401, body: { error: 'API key reached daily limit' } } : answer(2)());
const sameProvRetry = ctx.executeChatbotQuery('p', 'glm-5.2-maas', 1, null, null, { strict: true });
ok(sameProvRetry.servedModel === 'glm-5.2-maas' && fetchLog.length === 2, 'strict: still rotates to another key of the same provider', fetchLog);

resetIntel();
httpScript['grok-4.7'] = http(503);
throws(() => ctx.executeChatbotQuery('p', 'grok-4.7', 1, null, null, { strict: true }), /HTTP 503/, 'strict: 503 throws so the verify chain moves on');

// ==== 5. aistudio:* pinning (callVerifyModel_ -> callGeminiAI) ============
resetIntel(); resetGemini();
geminiScript['gemini-3.5-flash'] = () => ({ ok: false, error: 'HTTP 503', overloaded: true });
throws(() => ctx.callVerifyModel_('p', 'aistudio:gemini-3.5-flash'), /AI Assistant Error/, 'aistudio flash: failure throws instead of falling back');
ok(geminiFetches.every(m => m === 'gemini-3.5-flash'), 'aistudio flash: only the pinned model was fetched', geminiFetches);

resetIntel(); resetGemini();
geminiScript['gemini-3.5-flash-lite'] = () => ({ ok: false, error: 'HTTP 503', overloaded: true });
throws(() => ctx.callVerifyModel_('p', 'aistudio:gemini-3.5-flash-lite'), /AI Assistant Error/, 'aistudio lite: failure throws');
ok(geminiFetches.every(m => m === 'gemini-3.5-flash-lite'), 'aistudio lite: emergency tier did not fire', geminiFetches);

resetIntel(); resetGemini();
ok(ctx.callVerifyModel_('p', 'aistudio:gemini-3.5-flash').indexOf('choice') >= 0 && geminiFetches.join() === 'gemini-3.5-flash',
  'aistudio flash: success uses the pinned model', geminiFetches);

resetIntel(); resetGemini();
const realKey = ctx.getAvailableAIKey;
ctx.getAvailableAIKey = () => ({ key: 'g', model: 'gemini-3.8-flash', fallbackModels: [] });
throws(() => ctx.callVerifyModel_('p', 'aistudio:gemini-3.5-flash'), /no AI Studio quota/, 'aistudio: quota-substituted model is refused');
ok(geminiFetches.length === 0, 'aistudio: no fetch when the pool offers another model', geminiFetches);
ctx.getAvailableAIKey = realKey;

// ==== 6. resolveVerifyModels_ =============================================
const R = (req, st) => ctx.resolveVerifyModels_(req, st, CATALOG);
let r = R({}, true);
ok(r.solverA === 'deepseek-v4.1-flash-maas' && r.solverB === 'gemini-4-argon' && r.judge === 'aistudio:gemini-3.5-flash', 'defaults', r);
ok(R({ solverA: 'gemma4-e4b' }, true).solverA === 'deepseek-v4.1-flash-maas', 'student: non-whitelisted pick -> default');
ok(R({ solverA: 'gemma4-e4b' }, false).solverA === 'gemma4-e4b', 'admin: any live model allowed');
ok(R({ solverA: 'grok-4.7', solverB: 'glm-5.2-maas' }, true).solverB === 'glm-5.2-maas', 'student: whitelisted pair kept');
ok(R({ solverA: 'deepseek-v4-pro' }, false).solverA === 'deepseek-v4.1-flash-maas', 'retired id -> default');
r = R({ solverA: 'gemini-4-argon' }, true);
ok(r.solverA !== r.solverB, 'A==B pick deduplicated', r);
ok(R({ judge: 'aistudio:gemini-3.5-flash-lite' }, true).judge === 'aistudio:gemini-3.5-flash-lite', 'AI Studio lite judge allowed');
ok(R({ judge: 'aistudio:gemini-9-ultra' }, true).judge === 'aistudio:gemini-3.5-flash', 'unknown aistudio judge -> default');
const opt = ctx.verifyModelOptions_(CATALOG, true);
ok(opt.solvers.every(m => ctx.VERIFY_STUDENT_MODEL_WHITELIST.includes(m) && LIVE_12.includes(m)), 'student options = whitelist ∩ live', opt.solvers);
const partial = { Deepseek: ['deepseek-v4.1-flash-maas'], xAI: ['grok-4.7'] };
ok(ctx.verifyModelOptions_(partial, true).solvers.join() === 'deepseek-v4.1-flash-maas,grok-4.7', 'student options shrink with catalog');
// hints + vision list (contract for REAL #196)
const allIds = Array.from(new Set(opt.solvers.concat(opt.judges)));
ok(allIds.every(id => typeof opt.hints[id] === 'string' && opt.hints[id].length > 0), 'student hints cover every solver/judge id', opt.hints);
ok(opt.hints['glm-5.2-maas'] === 'ไม่อ่านรูป', 'hint glm = ไม่อ่านรูป', opt.hints['glm-5.2-maas']);
ok(opt.hints['deepseek-v4.1-flash-maas'] === 'A เริ่มต้น · อ่านรูปได้', 'hint deepseek = A default + vision', opt.hints['deepseek-v4.1-flash-maas']);
ok(opt.hints['gemini-4-argon'] === 'B เริ่มต้น · อ่านรูปได้', 'hint argon = B default + vision', opt.hints['gemini-4-argon']);
ok(opt.hints['aistudio:gemini-3.5-flash'] === 'ผู้ตัดสินเริ่มต้น · อ่านรูปได้', 'hint default judge', opt.hints['aistudio:gemini-3.5-flash']);
ok(!opt.vision.includes('glm-5.2-maas'), 'student vision excludes glm', opt.vision);
for (const id of ['deepseek-v4.1-flash-maas', 'gemini-4-argon', 'gemini-3.8-flash', 'grok-4.7', 'qwen3.8-27b', 'aistudio:gemini-3.5-flash', 'aistudio:gemini-3.5-flash-lite'])
  ok(opt.vision.includes(id), 'student vision includes ' + id, opt.vision);
ok(opt.vision.every(id => allIds.includes(id)), 'vision is a subset of solvers ∪ judges');
const optAdmin = ctx.verifyModelOptions_(CATALOG, false);
ok(optAdmin.vision.includes('gemma4-e4b') && !optAdmin.vision.includes('glm-5.2-maas'), 'admin vision includes gemma4-e4b, not glm', optAdmin.vision);
ok(optAdmin.solvers.concat(optAdmin.judges).every(id => optAdmin.hints[id]), 'admin hints cover every id');
ok(R({ solverA: 'glm-5.2-maas' }, true).solverA === 'glm-5.2-maas', 'resolveVerifyModels_ keeps a non-vision pick (swap happens only in chains)');

// ==== 7. solver distinctness (exhaustive over chains) =====================
let distinctBad = 0, chainLenBad = 0;
for (const a of LIVE_12) for (const b of LIVE_12) {
  const chainA = ctx.buildSolverChain_(a, ctx.VERIFY_FALLBACKS.solverA, null);
  if (chainA.length > 3) chainLenBad++;
  for (const servedA of chainA) {
    const chainB = ctx.buildSolverChain_(b, ctx.VERIFY_FALLBACKS.solverB, servedA);
    if (chainB.includes(servedA)) distinctBad++;
    if (chainB.length > 3 || chainB.length === 0) chainLenBad++;
  }
}
ok(distinctBad === 0, 'B chain never contains A served model (all 144 pairs x A outcomes)', distinctBad);
ok(chainLenBad === 0, 'every solver chain has 1..3 candidates', chainLenBad);
const bAfterDeepseek = ctx.buildSolverChain_('deepseek-v4.1-flash-maas', ctx.VERIFY_FALLBACKS.solverB, 'deepseek-v4.1-flash-maas');
ok(ctx.verifyCandidateProvider_(bAfterDeepseek[0]) !== 'Deepseek', 'B falls back to a different provider first', bAfterDeepseek);

let judgeBad = 0;
const allCands = LIVE_12.concat(ctx.VERIFY_CROSS_POOL);
for (const j of ctx.verifyModelOptions_(CATALOG, false).judges) for (const x of allCands) for (const y of allCands) {
  if (ctx.buildJudgeChain_(j, [x, y]).some(m => m === x || m === y)) judgeBad++;
}
ok(judgeBad === 0, 'judge chain never contains a served solver', judgeBad);

// ==== 8. verifyQuestionBatch end to end ===================================
const Q = { qid: 'Q1', questionText: 'q', choices: ['a', 'b', 'c', 'd'], correctAnswer: 1 };
const M = (a, b, j) => ({ solverA: a, solverB: b, judge: j || 'aistudio:gemini-3.5-flash' });

resetIntel(); resetGemini();
let v = ctx.verifyQuestionBatch([Q], {}, M('deepseek-v4.1-flash-maas', 'gemini-4-argon')).verified[0];
ok(v.confidence === 'consensus-verified' && v.fallbackUsed === false, 'happy path: consensus, no fallback', v);
ok(v.models.join() === 'deepseek-v4.1-flash-maas,gemini-4-argon', 'happy path: served = requested', v.models);

// False-consensus regression: A's requested model fails and A lands on B's requested model.
resetIntel(); resetGemini();
httpScript['deepseek-v4.1-flash-maas'] = http(503);
v = ctx.verifyQuestionBatch([Q], {}, M('deepseek-v4.1-flash-maas', 'glm-5.2-maas')).verified[0];
ok(v.models[0] === 'glm-5.2-maas', 'A fell back to glm (its first fallback)', v.models);
ok(v.models[0] !== v.models[1], 'A and B served models are distinct', v.models);
ok(v.solvers[0].fallbackUsed && v.solvers[0].requested === 'deepseek-v4.1-flash-maas', 'A reports requested + fallbackUsed', v.solvers[0]);
ok(v.requested.solverB === 'glm-5.2-maas' && v.solvers[1].fallbackUsed, 'B reports it could not run its requested model', v.solvers[1]);
ok(v.fallbackUsed === true, 'entry fallbackUsed true', v);
ok(v.solverErrors.some(e => e.model === 'deepseek-v4.1-flash-maas'), 'A failure recorded in solverErrors', v.solverErrors);

// Both solvers exhaust IntelSphere and cross into AI Studio: still two different models.
resetIntel(); resetGemini();
for (const m of LIVE_12) httpScript[m] = http(503);
v = ctx.verifyQuestionBatch([Q], {}, M('deepseek-v4.1-flash-maas', 'gemini-4-argon')).verified[0];
ok(v.models.length === 2 && v.models[0] !== v.models[1] && v.models.every(m => m.startsWith('aistudio:')),
  'cross-pool solvers are two distinct AI Studio models', v.models);

// Disagreement -> judge must not be a served solver.
resetIntel(); resetGemini();
httpScript['grok-4.7'] = answer(2);
geminiScript['gemini-3.5-flash'] = () => ({ ok: true, text: '{"verifiedAnswer":2,"correctRationale":"j","confidence":"high"}' });
v = ctx.verifyQuestionBatch([Q], {}, M('deepseek-v4.1-flash-maas', 'grok-4.7')).verified[0];
ok(v.confidence === 'debate-resolved' && v.judgeModel === 'aistudio:gemini-3.5-flash' && !v.fallbackUsed, 'judge = requested AI Studio judge', v);

resetIntel(); resetGemini();
httpScript['gemini-3.8-flash'] = answer(2);
for (const m of ['deepseek-v4.1-flash-maas', 'glm-5.2-maas', 'qwen3.8-27b', 'grok-4.7', 'gemini-4-argon']) httpScript[m] = http(503);
geminiScript['gemini-3.5-flash-lite'] = () => ({ ok: true, text: '{"verifiedAnswer":2,"correctRationale":"j"}' });
v = ctx.verifyQuestionBatch([Q], {}, M('deepseek-v4.1-flash-maas', 'gemini-4-argon', 'aistudio:gemini-3.5-flash')).verified[0];
ok(!v.models.includes(v.judgeModel), 'judge excluded both served solvers', { models: v.models, judge: v.judgeModel });
ok(v.fallbackUsed === true, 'judge substitution marks fallbackUsed', v.judgeModel);

// ==== 9. student cache key + TTLs =========================================
const ROW = ['S1', 'stem', '', 'a///b///c///d', 'b'];
ctx.verifyAnySession = () => ({ email: 's@kkumail.com' });
ctx.getAllQuestionsCached = () => [ROW];
ctx.checkActionRateLimit = () => true;
const md5 = trio => ctx.verifyStudentMd5_([ctx.VERIFY_PROMPT_VER, trio.solverA, trio.solverB, trio.judge, ROW[1], ROW[3], ROW[4], ROW[2]].join('\u0001'));
const keyOf = trio => 'vfy_' + md5(trio);
const dflt = R({}, true);
const alt = R({ solverA: 'grok-4.7', solverB: 'glm-5.2-maas' }, true);
ok(md5(dflt) === crypto.createHash('md5').update([ctx.VERIFY_PROMPT_VER, dflt.solverA, dflt.solverB, dflt.judge, 'stem', 'a///b///c///d', 'b', ''].join('\u0001'), 'utf8').digest('hex'),
  'verifyStudentMd5_ = hex MD5 over UTF-8');
ok(keyOf(dflt) !== keyOf(alt), 'different model pair -> different cache key');
ok(ctx.VERIFY_PROMPT_VER === 'v3', 'prompt version bumped for the new key scheme', ctx.VERIFY_PROMPT_VER);

resetIntel(); resetGemini(); scriptCache.store.clear();
let sres = ctx.verifyQuestionStudent({ qid: 'S1', sessionToken: 't' });
ok(sres.result === 'success' && sres.verdictTag === 'matches_db', 'student happy path', sres);
ok(scriptCache.ttls.get(keyOf(dflt)) === ctx.VERIFY_CACHE_TTL, 'clean verdict cached 6h under the requested-pair key', scriptCache.ttls.get(keyOf(dflt)));
ok(ctx.verifyQuestionStudent({ qid: 'S1', sessionToken: 't' }).cached === true, 'second call is a cache hit');
ok(ctx.verifyQuestionStudent({ qid: 'S1', sessionToken: 't', models: { solverA: 'grok-4.7', solverB: 'glm-5.2-maas' } }).cached === false,
  'different pick is not served from the default pair cache');

resetIntel(); resetGemini(); scriptCache.store.clear();
httpScript['deepseek-v4.1-flash-maas'] = http(503);
sres = ctx.verifyQuestionStudent({ qid: 'S1', sessionToken: 't' });
ok(sres.verified.fallbackUsed === true && sres.verdictTag === 'matches_db', 'fallback verdict still returned', sres.verified);
ok(scriptCache.ttls.get(keyOf(dflt)) === ctx.VERIFY_NEG_TTL, 'fallback verdict cached with NEG_TTL only', scriptCache.ttls.get(keyOf(dflt)));
ok(ctx.VERIFY_NEG_TTL === 600 && ctx.VERIFY_NEG_TTL < ctx.VERIFY_CACHE_TTL, 'NEG_TTL 10 min');
ok([...scriptCache.store.keys()].every(k => !k.startsWith('vfyfl_')), 'in-flight marker cleared after run');
const worstCalls = 3 + 3 + ctx.VERIFY_JUDGE_MAX;
ok(ctx.VERIFY_INFLIGHT_TTL >= worstCalls * 40, 'INFLIGHT_TTL covers worst-case chain at 40s/call', { ttl: ctx.VERIFY_INFLIGHT_TTL, worstCalls });

// ---- 9b. student image questions -------------------------------------------
const IMG1 = 'https://drive.google.com/file/d/ABC123/view';
const CAN1 = 'https://lh3.googleusercontent.com/d/ABC123=w1000';
const ROW_IMG = ['S2', 'stem', IMG1, 'a///b///c///d', 'b'];
const ROW_REQ = ['S3', 'stem', 'require_img', 'a///b///c///d', 'b'];
const ROW_SVG = ['S4', 'stem', '', '<svg width="1"/>///b///c///d', 'b'];
ctx.getAllQuestionsCached = () => [ROW, ROW_IMG, ROW_REQ, ROW_SVG];
resetIntel(); resetGemini(); scriptCache.store.clear();
sres = ctx.verifyQuestionStudent({ qid: 'S2', sessionToken: 't' });
ok(sres.result === 'success' && sres.verified.imageCount === 1, 'student image question verifies with imageCount 1', sres);
ok(contentLog.length === 2 && contentLog.every(c => Array.isArray(c) && c[1].image_url.url === CAN1), 'student image: both solvers got the canonical lh3 url', contentLog);
ok(getLog.length === 0, 'student image: https transport fetches no image bytes', getLog);
ok(ctx.verifyQuestionStudent({ qid: 'S2', sessionToken: 't' }).verified.imageCount === 1, 'cached image verdict carries imageCount');
sres = ctx.verifyQuestionStudent({ qid: 'S3', sessionToken: 't' });
ok(sres.message === 'not_verifiable' && sres.reason === 'require_img', 'require_img -> not_verifiable/require_img', sres);
sres = ctx.verifyQuestionStudent({ qid: 'S4', sessionToken: 't' });
ok(sres.message === 'not_verifiable' && sres.reason === 'media_choice', 'svg choice -> not_verifiable/media_choice', sres);
sres = ctx.verifyQuestionStudent({ qid: 'S1', sessionToken: 't' });
ok(sres.verified && sres.verified.imageCount === 0, 'image-free question reports imageCount 0', sres);
const mdA = ctx.verifyStudentMd5_([ctx.VERIFY_PROMPT_VER, 'x', 'y', 'z', 's', 'c', 'a', IMG1].join('\u0001'));
const mdB = ctx.verifyStudentMd5_([ctx.VERIFY_PROMPT_VER, 'x', 'y', 'z', 's', 'c', 'a', IMG1 + '///' + IMG1].join('\u0001'));
ok(mdA !== mdB, 'row[2] participates in the cache key');
const noImgQ = ctx.buildStudentVerifyQuestion_(ROW).q;
ok(!('imageUrls' in noImgQ), 'image-free question shape unchanged (no imageUrls key)', noImgQ);

// ==== 10. image path =======================================================
const P = ctx.verifyParseImages_;
let pr = P('');
ok(Array.isArray(pr.urls) && pr.urls.length === 0 && !pr.reason, 'parse: empty field -> no urls', pr);
ok(P('https://drive.google.com/file/d/AbC_-1/view').urls[0] === 'https://lh3.googleusercontent.com/d/AbC_-1=w1000', 'parse: drive /file/d/ID/view');
ok(P('https://lh3.googleusercontent.com/d/XYZ9=w1000').urls[0] === 'https://lh3.googleusercontent.com/d/XYZ9=w1000', 'parse: lh3 url not double-suffixed');
ok(P('https://drive.google.com/uc?export=view&id=QQ1').urls[0] === 'https://lh3.googleusercontent.com/d/QQ1=w1000', 'parse: ?id= form');
ok(P(IMG1 + '///https://lh3.googleusercontent.com/d/B2=w1000').urls.length === 2, 'parse: /// splits multiple images');
ok(P('REQUIRE_IMG').reason === 'require_img', 'parse: require_img (case-insensitive)');
ok(P(IMG1 + '///require_img').reason === 'require_img', 'parse: require_img wins over a valid image');
ok(P('https://drive.google.com/file/d/Z/x.pdf').reason === 'pdf', 'parse: .pdf');
ok(P('https://drive.google.com/file/d/Z/preview').reason === 'pdf', 'parse: /preview');
ok(P('https://example.com/x.png').reason === 'unsupported_image', 'parse: non-Drive url');
ok(P([1, 2, 3, 4, 5].map(n => 'https://drive.google.com/file/d/I' + n + '/view').join('///')).reason === 'too_many_images', 'parse: 5 images');
ok(P([1, 2, 3, 4].map(n => 'https://drive.google.com/file/d/I' + n + '/view').join('///')).urls.length === 4, 'parse: 4 images ok');

const U1 = 'https://lh3.googleusercontent.com/d/A1=w1000', U2 = 'https://lh3.googleusercontent.com/d/A2=w1000';
const QI = () => Object.assign({}, Q, { imageUrls: [U1, U2] });
const imgParts = c => c.filter(p => p.type === 'image_url').map(p => p.image_url.url);

// requested glm on an image question: swapped inside the chain, requested unchanged
resetIntel(); resetGemini();
v = ctx.verifyQuestionBatch([QI()], {}, M('glm-5.2-maas', 'grok-4.7')).verified[0];
ok(!fetchLog.includes('glm-5.2-maas'), 'image: no HTTP call to non-vision glm', fetchLog);
ok(v.requested.solverA === 'glm-5.2-maas' && v.fallbackUsed === true && v.imageCount === 2, 'image: requested kept, fallbackUsed, imageCount 2', v);
ok(v.models[0] !== 'glm-5.2-maas' && ctx.isVisionModel(v.models[0]) && ctx.isVisionModel(v.models[1]), 'image: served models are vision', v.models);
ok(v.models[0] !== v.models[1], 'image: A and B served distinct', v.models);
ok(v.solverErrors.some(e => e.model === 'glm-5.2-maas' && /รูป/.test(e.error)), 'image: non-vision pick recorded in solverErrors', v.solverErrors);
ok(contentLog.length === 2 && contentLog.every(c => Array.isArray(c) && imgParts(c).join() === [U1, U2].join()), 'image: https transport sends canonical image_url parts', contentLog);
ok(getLog.length === 0, 'image: https transport fetches no bytes', getLog);

// no-image question is untouched
resetIntel(); resetGemini();
ctx.verifyQuestionBatch([Q], {}, M('glm-5.2-maas', 'grok-4.7'));
ok(fetchLog.includes('glm-5.2-maas') && contentLog.every(c => typeof c === 'string'), 'text question: glm still used, string content', { fetchLog });

// data transport
ctx.VERIFY_IMAGE_TRANSPORT = 'data';
resetIntel(); resetGemini();
v = ctx.verifyQuestionBatch([QI()], {}, M('deepseek-v4.1-flash-maas', 'gemini-4-argon')).verified[0];
ok(contentLog.length === 2 && contentLog.every(c => imgParts(c).join() === 'data:image/png;base64,AQID,data:image/png;base64,AQID'), 'data transport: data: URI parts', contentLog);
ok(getLog.length === 2, 'data transport: bytes fetched once per image (memoized across solvers)', getLog);
ctx.VERIFY_IMAGE_TRANSPORT = 'https';

// strict image delivery: HTTP 400 / 200-without-choices -> throw, no text-only retry
resetIntel();
httpScript['grok-4.7'] = http(400);
throws(() => ctx.executeChatbotQuery('p', 'grok-4.7', 1, null, [U1], { strict: true, requireImages: true }), /gateway rejected image/, 'requireImages: 400 throws');
ok(fetchLog.length === 1, 'requireImages: 400 makes exactly one call (no text-only retry)', fetchLog);
resetIntel();
httpScript['grok-4.7'] = () => ({ code: 200, body: {} });
throws(() => ctx.executeChatbotQuery('p', 'grok-4.7', 1, null, [U1], { strict: true, requireImages: true }), /no choices for image/, 'requireImages: 200 without choices throws');
ok(fetchLog.length === 1, 'requireImages: 200-no-choices makes exactly one call', fetchLog);
resetIntel();
throws(() => ctx.executeChatbotQuery('p', 'glm-5.2-maas', 1, null, [U1], { strict: true, requireImages: true }), /cannot read images/, 'requireImages: non-vision model throws');
ok(fetchLog.length === 0, 'requireImages: non-vision model makes no call', fetchLog);
resetIntel();
httpScript['grok-4.7'] = n => (n === 1 ? { code: 400, body: 'bad' } : answer(1)());
const legacy400 = (() => { try { return ctx.executeChatbotQuery('p', 'grok-4.7', 1, null, [U1], { strict: true }); } catch (e) { return e; } })();
ok(legacy400.imagesSent === false && fetchLog.length === 2, 'without requireImages the text-only retry is unchanged', { legacy400, fetchLog });

// batch-level: 400 on A's requested vision model -> one call, error recorded, chain moves on
resetIntel(); resetGemini();
httpScript['deepseek-v4.1-flash-maas'] = http(400);
v = ctx.verifyQuestionBatch([QI()], {}, M('deepseek-v4.1-flash-maas', 'gemini-4-argon')).verified[0];
ok(fetchLog.filter(m => m === 'deepseek-v4.1-flash-maas').length === 1, 'image batch: rejected model called exactly once', fetchLog);
ok(v.solverErrors.some(e => e.model === 'deepseek-v4.1-flash-maas' && /rejected/.test(e.error)), 'image batch: rejection recorded in solverErrors', v.solverErrors);
ok(v.solvers[0].fallbackUsed === true, 'image batch: A fell back', v.solvers[0]);

// imagesSent !== true is refused by callVerifyModel_
const realExec = ctx.executeChatbotQuery;
ctx.executeChatbotQuery = (p, m) => ({ content: '{}', servedModel: m, imagesSent: false });
throws(() => ctx.callVerifyModel_('p', 'grok-4.7', QI()), /images not delivered/, 'imagesSent false -> throws');
ctx.executeChatbotQuery = realExec;

// judge chain filters non-vision on image questions
ok(!ctx.buildJudgeChain_('glm-5.2-maas', [], true).includes('glm-5.2-maas'), 'judge chain (needVision) drops glm');
ok(ctx.buildJudgeChain_('glm-5.2-maas', [], false)[0] === 'glm-5.2-maas', 'judge chain without needVision unchanged');
ok(ctx.buildSolverChain_('glm-5.2-maas', ctx.VERIFY_FALLBACKS.solverA, null, true).every(ctx.verifyCandidateVision_), 'solver chain (needVision) is vision-only');
ok(ctx.buildSolverChain_('glm-5.2-maas', ctx.VERIFY_FALLBACKS.solverA, null)[0] === 'glm-5.2-maas', 'solver chain without needVision unchanged');

// transport none: only aistudio candidates answer, with data URIs
ctx.VERIFY_IMAGE_TRANSPORT = 'none';
resetIntel(); resetGemini();
const geminiCalls = [];
const realGemini = ctx.callGeminiAI;
ctx.callGeminiAI = (prompt, keyInfo, images) => { geminiCalls.push({ model: keyInfo.model, images }); return '{"choice":1,"rationale":"g"}'; };
v = ctx.verifyQuestionBatch([QI()], {}, M('deepseek-v4.1-flash-maas', 'gemini-4-argon')).verified[0];
ok(fetchLog.length === 0, 'none: no IntelSphere call', fetchLog);
ok(v.models.length === 2 && v.models.every(m => m.startsWith('aistudio:')) && v.models[0] !== v.models[1], 'none: both solvers are distinct aistudio models', v.models);
ok(geminiCalls.length === 2 && geminiCalls.every(c => Array.isArray(c.images) && c.images.join() === 'data:image/png;base64,AQID,data:image/png;base64,AQID'),
  'none: aistudio receives data-URI array', geminiCalls);
ok(!ctx.buildJudgeChain_('grok-4.7', [], true).includes('grok-4.7'), 'none: judge chain drops IntelSphere models');
ok(ctx.verifyModelOptions_(CATALOG, true).vision.every(m => m.startsWith('aistudio:')), 'none: vision list only has aistudio ids');
// text question under none still reaches IntelSphere
resetIntel(); resetGemini(); geminiCalls.length = 0;
ctx.verifyQuestionBatch([Q], {}, M('deepseek-v4.1-flash-maas', 'gemini-4-argon'));
ok(fetchLog.length === 2 && geminiCalls.length === 0, 'none: text question unaffected', { fetchLog });
ctx.VERIFY_IMAGE_TRANSPORT = 'https';

// image bytes unavailable -> aistudio candidate throws, never a blind answer
resetIntel(); resetGemini(); imgGetCode = 404; geminiCalls.length = 0;
throws(() => ctx.callVerifyModel_('p', 'aistudio:gemini-3.5-flash', QI()), /image fetch failed/, 'GET 404 -> image fetch failed');
ok(geminiCalls.length === 0, 'GET 404: callGeminiAI never reached', geminiCalls);
ctx.callGeminiAI = realGemini;

// admin attach: server-side images only
const AROWS = [['A1', 's', IMG1, 'a///b', 'a'], ['A2', 's', '', 'a///b', 'a'], ['A3', 's', 'require_img', 'a///b', 'a']];
ctx.getAllQuestionsCached = () => AROWS;
const aq = [{ qid: 'A1', imageUrls: ['https://evil.example/x'] }, { qid: 'A2', imageSkipped: 'forged', imageUrls: ['u'] },
  { qid: 'A3' }, { qid: 'ZZ', imageUrls: ['u'] }, { questionText: 'no qid', imageUrls: ['u'] }];
ctx.verifyAttachImagesAdmin_(aq);
ok(aq[0].imageUrls.join() === CAN1, 'admin attach: client imageUrls replaced by sheet-derived url', aq[0]);
ok(!('imageUrls' in aq[1]) && !('imageSkipped' in aq[1]), 'admin attach: text-only row clears forged fields', aq[1]);
ok(aq[2].imageSkipped === 'require_img' && !('imageUrls' in aq[2]), 'admin attach: require_img -> imageSkipped, text-only', aq[2]);
ok(!('imageUrls' in aq[3]) && !('imageUrls' in aq[4]), 'admin attach: unknown qid / no qid never keep client imageUrls');
ok(aq[3].imageSkipped === 'not_found' && aq[4].imageSkipped === 'not_found', 'admin attach: unknown qid / no qid -> imageSkipped not_found', [aq[3], aq[4]]);
ctx.verifyAttachImagesAdmin_('not an array'); // must not throw
ctx.getAllQuestionsCached = () => { throw new Error('sheet down'); };
const aq2 = [{ qid: 'A1', imageUrls: ['u'] }];
ctx.verifyAttachImagesAdmin_(aq2);
ok(!('imageUrls' in aq2[0]) && aq2[0].imageSkipped === 'not_found', 'admin attach: sheet error -> text-only flagged not_found, no throw', aq2[0]);
resetIntel(); resetGemini();
v = ctx.verifyQuestionBatch([Object.assign({}, Q, { imageSkipped: 'require_img' })], {}, M('deepseek-v4.1-flash-maas', 'gemini-4-argon')).verified[0];
ok(v.imageSkipped === 'require_img' && v.imageCount === 0 && contentLog.every(c => typeof c === 'string'), 'admin batch: skipped image reported, runs text-only', v);
ok(v.textOnly === true && v.confidence === 'needs-review', 'admin batch: text-only A===B===DB capped to needs-review (never consensus-verified)', v);
resetIntel(); resetGemini();
v = ctx.verifyQuestionBatch([Object.assign({}, Q)], {}, M('deepseek-v4.1-flash-maas', 'gemini-4-argon')).verified[0];
ok(v.confidence === 'consensus-verified' && !('textOnly' in v), 'admin batch: no imageSkipped -> consensus-verified, no textOnly flag', v);

// ==== report ==============================================================
console.log('VERIFY_DEFAULTS = ' + JSON.stringify(ctx.VERIFY_DEFAULTS));
console.log('VERIFY_FALLBACKS = ' + JSON.stringify(ctx.VERIFY_FALLBACKS));
console.log('VERIFY_CROSS_POOL = ' + JSON.stringify(ctx.VERIFY_CROSS_POOL));
console.log('VERIFY_STUDENT_MODEL_WHITELIST = ' + JSON.stringify(ctx.VERIFY_STUDENT_MODEL_WHITELIST));
console.log('probe chain = ' + JSON.stringify(probes));
console.log(`\nintelsphere12-harness: ${pass} passed, ${fail} failed`);
process.exit(fail === 0 ? 0 : 1);
