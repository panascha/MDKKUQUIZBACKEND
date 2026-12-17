// Offline harness for glossaryAskLlm_ (askGlossaryTerm LLM path). Run: node tools/glossary-llm-harness.cjs (from MDKKUQUIZBACKEND)
const fs = require('fs'), vm = require('vm'), path = require('path'), assert = require('assert');
const root = path.join(__dirname, '..');
const files = ['ai-gemini.gs', 'study-backend.gs'];
const srcs = files.map(f => { const s = fs.readFileSync(path.join(root, f), 'utf8'); new vm.Script(s, { filename: f }); return s; });

const LITE = 'gemini-3.5-flash-lite';
const GOOD = JSON.stringify({ en: 'hepatomegaly', th: 'ตับโต', root: 'hepato- + -megaly', parts: ['hepato-', '', '-megaly'], def_th: 'ตับโต' });

// lite: 'ok' | 'overload' | 'quota' | 'fatal' | 'garbage'; pick: key object or null
function makeCtx(opts) {
  const o = Object.assign({ lite: 'ok', pick: { key: 'K1', index: 2, model: LITE, fallbackModels: [LITE] } }, opts);
  const cache = Object.assign({}, o.preCache || {});
  const log = { fetched: [], payloads: [], picks: 0, usage: [], is: 0, lines: [] };
  const ctx = {
    console: { log: (...a) => log.lines.push(a.join(' ')), warn() {}, error() {} },
    EXEC_START_MS: Date.now(),
    GLOSSARY_MODEL: 'gemini-3.8-flash',
    execBudgetExhausted_: () => false,
    CacheService: { getScriptCache: () => ({ get: k => (k in cache ? cache[k] : null), put: (k, v) => { cache[k] = String(v); }, remove: k => { delete cache[k]; } }) },
    SpreadsheetApp: { openById: () => { throw new Error('no sheet in harness'); } },
    PropertiesService: { getScriptProperties: () => ({ getProperty: k => (('p:' + k) in cache ? cache['p:' + k] : null), setProperty: (k, v) => { cache['p:' + k] = String(v); }, deleteProperty: k => { delete cache['p:' + k]; } }) },
    Utilities: { formatDate: () => '2026-12-16' },
    UrlFetchApp: {
      fetch: (url, opts) => {
        const model = url.match(/models\/([^:]+):/)[1];
        log.fetched.push(model);
        log.payloads.push(JSON.parse(opts.payload));
        if (o.lite === 'overload') return { getResponseCode: () => 503, getContentText: () => JSON.stringify({ error: { message: 'This model is currently experiencing high demand.' } }), getAllHeaders: () => ({}) };
        if (o.lite === 'fatal') return { getResponseCode: () => 403, getContentText: () => JSON.stringify({ error: { message: 'API key not valid' } }), getAllHeaders: () => ({}) };
        if (o.lite === 'quota') return { getResponseCode: () => 429, getContentText: () => JSON.stringify({ error: { message: 'quota' } }), getAllHeaders: () => ({}) };
        const text = o.lite === 'garbage' ? 'sorry, here is the meaning' : GOOD;
        return { getResponseCode: () => 200, getContentText: () => JSON.stringify({ candidates: [{ content: { parts: [{ text }] }, finishReason: 'STOP' }] }), getAllHeaders: () => ({}) };
      }
    },
  };
  vm.createContext(ctx);
  srcs.forEach(s => vm.runInContext(s, ctx));
  ctx.getAvailableAIKey = () => { log.picks++; return o.pick ? Object.assign({}, o.pick) : null; };
  ctx.updateAIUsage = (info, model, n) => { log.usage.push({ index: info.index, model, n: n || 1 }); };
  ctx.handleGemini429_ = () => ({ action: 'cooldown' });
  ctx.executeChatbotQuery = (prompt, model, attempt) => { log.is++; assert.strictEqual(model, 'gemini-3.8-flash'); assert.strictEqual(attempt, 1); return { content: GOOD, servedModel: model }; };
  return { ctx, log, cache };
}
const lastLog = log => JSON.parse(log.lines.filter(l => l.indexOf('[glossaryLlm]') === 0).pop().slice('[glossaryLlm]'.length));

let pass = 0, fail = 0;
function check(name, fn) { try { fn(); pass++; console.log('PASS ' + name); } catch (e) { fail++; console.log('FAIL ' + name + ' — ' + e.message); } }

check('1 lite ok -> pool answer, no IntelSphere, log line', () => {
  const { ctx, log } = makeCtx();
  const r = ctx.glossaryAskLlm_('p');
  assert.strictEqual(r.path, 'pool'); assert.strictEqual(log.is, 0);
  assert.strictEqual(ctx.parseGlossaryJson(r.content).en, 'hepatomegaly');
  const l = lastLog(log);
  assert.strictEqual(l.path, 'pool'); assert.strictEqual(l.model, LITE); assert.strictEqual(l.fallback, null);
  assert.ok(typeof l.ms.total === 'number' && typeof l.ms.pick === 'number', JSON.stringify(l));
});
['overload', 'quota'].forEach(kind => check('2 lite ' + kind + ' -> IntelSphere fallback, one lite fetch', () => {
  const { ctx, log } = makeCtx({ lite: kind });
  const r = ctx.glossaryAskLlm_('p');
  assert.strictEqual(r.path, 'is'); assert.strictEqual(log.is, 1);
  assert.deepStrictEqual(log.fetched, [LITE]);
  assert.ok(lastLog(log).fallback, 'fallback reason missing');
}));
check('2 no pool key -> IntelSphere fallback', () => {
  const { ctx, log } = makeCtx({ pick: null });
  const r = ctx.glossaryAskLlm_('p');
  assert.strictEqual(r.path, 'is'); assert.strictEqual(log.fetched.length, 0);
  assert.strictEqual(lastLog(log).fallback, 'no-pool-key');
});
check('3 lite unparseable -> fallback, not an error', () => {
  const { ctx, log } = makeCtx({ lite: 'garbage' });
  const r = ctx.glossaryAskLlm_('p');
  assert.strictEqual(r.path, 'is'); assert.strictEqual(lastLog(log).fallback, 'lite-parse');
});
check('4 lite circuit-open -> no lite fetch', () => {
  const { ctx, log } = makeCtx({ preCache: { ['model_down:' + LITE]: '1' } });
  const r = ctx.glossaryAskLlm_('p');
  assert.strictEqual(r.path, 'is'); assert.strictEqual(log.fetched.length, 0);
  assert.strictEqual(log.picks, 0, 'read AI_Config during outage');
});
check('4 no pool key twice -> one sheet read', () => {
  const { ctx, log } = makeCtx({ pick: null });
  ctx.glossaryAskLlm_('p'); ctx.glossaryAskLlm_('p');
  assert.strictEqual(log.picks, 1); assert.strictEqual(log.is, 2);
});
check('5 cached key on RPM cooldown -> skip lite, pick dropped', () => {
  const { ctx, log, cache } = makeCtx();
  ctx.glossaryAskLlm_('p');
  ctx.setModelCooldown_('K1', LITE, 60);
  const r = ctx.glossaryAskLlm_('p');
  assert.strictEqual(r.path, 'is'); assert.strictEqual(log.fetched.length, 1);
  assert.ok(!Object.keys(cache).some(k => k.indexOf('gl_pool_pick') === 0), 'pick still cached');
});
const pickCached = cache => Object.keys(cache).some(k => k.indexOf('gl_pool_pick') === 0);
check('5 fatal key error drops cached pick', () => {
  const { ctx, log, cache } = makeCtx({ lite: 'fatal' });
  const r = ctx.glossaryAskLlm_('p');
  assert.strictEqual(r.path, 'is'); assert.deepStrictEqual(log.fetched, [LITE]);
  assert.ok(!pickCached(cache), 'pick still cached');
});
check('5 lite overload keeps pick (model circuit handles it)', () => {
  const { ctx, cache } = makeCtx({ lite: 'overload' });
  ctx.glossaryAskLlm_('p');
  assert.ok(pickCached(cache), 'pick dropped on 503');
});
check('5 lite-parse failure keeps pick, next call skips getAvailableAIKey', () => {
  const { ctx, log, cache } = makeCtx({ lite: 'garbage' });
  ctx.glossaryAskLlm_('p');
  assert.strictEqual(lastLog(log).fallback, 'lite-parse');
  assert.ok(pickCached(cache), 'pick dropped on parse failure');
  ctx.glossaryAskLlm_('p');
  assert.strictEqual(log.picks, 1);
  assert.deepStrictEqual(log.fetched, [LITE, LITE]);
});
check('6 second call reuses cached pick (no getAvailableAIKey, no per-call sheet write)', () => {
  const { ctx, log } = makeCtx();
  ctx.glossaryAskLlm_('p'); ctx.glossaryAskLlm_('p');
  assert.strictEqual(log.picks, 1);
  assert.strictEqual(log.usage.length, 0, 'per-call updateAIUsage: ' + JSON.stringify(log.usage));
});
check('6 usage flushed in one batched write', () => {
  const { ctx, log } = makeCtx();
  for (let i = 0; i < ctx.GLOSSARY_POOL_USAGE_FLUSH; i++) ctx.glossaryAskLlm_('p');
  assert.deepStrictEqual(log.usage, [{ index: 2, model: LITE, n: ctx.GLOSSARY_POOL_USAGE_FLUSH }]);
});
check('8 lite request carries the JSON schema parseGlossaryJson needs', () => {
  const { ctx, log } = makeCtx();
  ctx.glossaryAskLlm_('p');
  const g = log.payloads[0].generationConfig;
  assert.strictEqual(g.responseMimeType, 'application/json');
  assert.strictEqual(g.responseSchema.properties.parts.type, 'ARRAY');
  assert.deepStrictEqual(g.responseSchema.required.slice().sort(), ['def_th', 'en', 'parts', 'root', 'th']);
});
check('7 other engine callers still write usage per call', () => {
  const { ctx, log } = makeCtx();
  const r = ctx.executeGeminiWithAutoFallback_({ apiKeyInfo: { key: 'K1', index: 2 }, modelChain: [LITE], buildPayload: () => ({}), maxAttempts: 1 });
  assert.ok(r.ok); assert.deepStrictEqual(log.usage, [{ index: 2, model: LITE, n: 1 }]);
});

console.log(`\n${pass} passed, ${fail} failed`);
process.exitCode = fail ? 1 : 0;
