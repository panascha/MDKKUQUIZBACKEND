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
function resetIntel() {
  keyQueue = {}; httpScript = {}; fetchLog = []; keyLog = []; aiStudioKeyCalls = [];
}
ctx.getActiveIntelSphereKey = (prov) => {
  keyLog.push(prov);
  const q = keyQueue[prov];
  if (q && q.length) return q.length > 1 ? q.shift() : q[0];
  return { provider: prov, key: 'k-' + prov, rowIndex: 2, remainingCol: 3 };
};
ctx.UrlFetchApp = {
  fetch: (url, opts) => {
    const p = JSON.parse(opts.payload);
    fetchLog.push(p.model);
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
const md5 = trio => ctx.verifyStudentMd5_([ctx.VERIFY_PROMPT_VER, trio.solverA, trio.solverB, trio.judge, ROW[1], ROW[3], ROW[4]].join('\u0001'));
const keyOf = trio => 'vfy_' + md5(trio);
const dflt = R({}, true);
const alt = R({ solverA: 'grok-4.7', solverB: 'glm-5.2-maas' }, true);
ok(md5(dflt) === crypto.createHash('md5').update([ctx.VERIFY_PROMPT_VER, dflt.solverA, dflt.solverB, dflt.judge, 'stem', 'a///b///c///d', 'b'].join('\u0001'), 'utf8').digest('hex'),
  'verifyStudentMd5_ = hex MD5 over UTF-8');
ok(keyOf(dflt) !== keyOf(alt), 'different model pair -> different cache key');
ok(ctx.VERIFY_PROMPT_VER === 'v2', 'prompt version bumped for the new key scheme', ctx.VERIFY_PROMPT_VER);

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

// ==== report ==============================================================
console.log('VERIFY_DEFAULTS = ' + JSON.stringify(ctx.VERIFY_DEFAULTS));
console.log('VERIFY_FALLBACKS = ' + JSON.stringify(ctx.VERIFY_FALLBACKS));
console.log('VERIFY_CROSS_POOL = ' + JSON.stringify(ctx.VERIFY_CROSS_POOL));
console.log('VERIFY_STUDENT_MODEL_WHITELIST = ' + JSON.stringify(ctx.VERIFY_STUDENT_MODEL_WHITELIST));
console.log('probe chain = ' + JSON.stringify(probes));
console.log(`\nintelsphere12-harness: ${pass} passed, ${fail} failed`);
process.exit(fail === 0 ? 0 : 1);
