// Offline harness for exam-tracker.gs detector + col-G counter + getMissingExams GET wiring.
// Run: node tools/exam-tracker-harness.cjs (from repo root)
const fs = require('fs'), vm = require('vm'), path = require('path'), assert = require('assert');
const root = path.join(__dirname, '..');
const read = f => fs.readFileSync(path.join(root, f), 'utf8');
new vm.Script(read('exam-tracker.gs'), { filename: 'exam-tracker.gs' });

const ctx = { console, Date, JSON, Object, Array, String, Math, parseInt };
vm.createContext(ctx);
// parseCatJson_ is the real one from config.gs
const cfg = read('config.gs');
vm.runInContext(cfg.slice(cfg.indexOf('function parseCatJson_'), cfg.indexOf('// ───', cfg.indexOf('function parseCatJson_'))), ctx);
vm.runInContext(read('exam-tracker.gs'), ctx, { filename: 'exam-tracker.gs' });
const detect = (...a) => JSON.parse(JSON.stringify(ctx.detectMissingExams_(...a)));

const H = ['CategoryID', 'SubjectRef', 'AccordionGroup', 'CategoryName', 'Source_Exam_Drive_ID', 'Source_Key_Drive_ID'];
const cat = (id, sub, drive, acc, name) => [id, sub, acc || '', name || '', drive || '', ''];
const S = [['Year', 'SubjectID', 'Name'], [1, 'CVS', 'Cardio'], [2, 'RESP', 'Respi'], [4, 'MED4', 'Medicine 4']];
const DRIVE = 'A'.repeat(33);
let n = 0;
const t = (name, fn) => { fn(); n++; };

// pre-clinic Y1, batch 52 groups, anchor 54 -> expected 54, prior 53
t('Y1 prior groups -> 3 MISSING_CATEGORY', () => {
  const C = [H, cat('CVS_53MCQ1', 'CVS'), cat('CVS_53_MCQ2', 'CVS'), cat('CVS_53FMT', 'CVS')];
  const r = detect(C, S, {}, [], { anchor: 54 });
  assert.strictEqual(r.status, 'success');
  assert.deepStrictEqual(r.items.map(i => [i.group, i.state, i.categoryId, i.expectedBatch]),
    [['FMT', 'MISSING_CATEGORY', 'CVS_54FMT', 54], ['MCQ1', 'MISSING_CATEGORY', 'CVS_54MCQ1', 54], ['MCQ2', 'MISSING_CATEGORY', 'CVS_54_MCQ2', 54]]);
  assert.strictEqual(r.summary.missingCategory, 3);
});
t('Y2 curriculum offset -> expected = anchor-1', () => {
  const C = [H, cat('RESP_52MCQ1', 'RESP')];
  const r = detect(C, S, {}, [], { anchor: 54 });
  assert.deepStrictEqual(r.items.map(i => [i.categoryId, i.expectedBatch, i.curriculumYear, i.scope]), [['RESP_53MCQ1', 53, 2, 'preclinic']]);
});
t('current exists 0 questions: with/without PDF', () => {
  const C = [H, cat('CVS_53MCQ1', 'CVS'), cat('CVS_53MCQ2', 'CVS'), cat('CVS_54MCQ1', 'CVS', DRIVE), cat('CVS_54MCQ2', 'CVS')];
  const r = detect(C, S, {}, [], { anchor: 54 });
  assert.deepStrictEqual(r.items.map(i => [i.group, i.state, i.sourceExamDriveId]), [['MCQ1', 'EMPTY_WITH_PDF', DRIVE], ['MCQ2', 'EMPTY_NO_PDF', '']]);
});
t('current exists with questions -> not listed', () => {
  const C = [H, cat('CVS_53MCQ1', 'CVS'), cat('CVS_54MCQ1', 'CVS')];
  assert.strictEqual(detect(C, S, { CVS_54MCQ1: 3 }, [], { anchor: 54 }).items.length, 0);
});
t('clinic rotation kept (ROTB missing)', () => {
  // Y4 anchor 55 -> expected 52, prior 51
  const C = [H, cat('MED4_51MCQFIN_ROTA', 'MED4'), cat('MED4_51MCQFIN_ROTB', 'MED4'), cat('MED4_52MCQFIN_ROTA', 'MED4')];
  const r = detect(C, S, { MED4_52MCQFIN_ROTA: 9 }, [], { anchor: 55 });
  assert.deepStrictEqual(r.items.map(i => [i.group, i.state, i.categoryId, i.scope]), [['MCQFIN_ROTB', 'MISSING_CATEGORY', 'MED4_52MCQFIN_ROTB', 'clinic']]);
});
t('scope filter', () => {
  const C = [H, cat('CVS_53MCQ1', 'CVS'), cat('MED4_51MCQFIN_ROTA', 'MED4')];
  assert.deepStrictEqual(detect(C, S, {}, [], { anchor: 54, scope: ['preclinic'] }).items.map(i => i.subjectId), ['CVS']);
  assert.deepStrictEqual(detect(C, S, {}, [], { anchor: 55, scope: ['clinic'] }).items.map(i => i.subjectId), ['MED4']);
});
t('NL never produces items (owner: NL later), even with scope nl', () => {
  const S2 = S.concat([[5, 'NL1', 'NL1']]);
  const C = [H, cat('NL1_2024R1', 'NL1')];
  assert.strictEqual(detect(C, S2, {}, [], { anchor: 54, scope: ['nl'] }).items.length, 0);
  assert.strictEqual(detect(C, S2, {}, [], { anchor: 54, scope: ['preclinic', 'clinic', 'nl'] }).items.length, 0);
});
t('junk categories never produce expectations', () => {
  const C = [H, cat('CVS_53MCQ1_Extracted', 'CVS'), cat('CVS_53MCQ2 by AI', 'CVS'), cat('CVS_53MCQ3_Modified', 'CVS'),
    cat('CVS_53MCQ4', 'CVS', '', 'BY AI'), cat('CVS_53MODULE1', 'CVS'), cat('CVS_xxMCQ1', 'CVS'), cat('CVS_PHYSIO_Topic', 'CVS'), cat('CVS_53MCQ5', 'CVS'), cat('CVS_53MCQ6', 'CVS', '', '', 'Module exam')];
  const r = detect(C, S, {}, [], { anchor: 54 });
  assert.deepStrictEqual(r.items.map(i => i.group), ['MCQ5']);
});
t('subject without prior batch -> no expectations', () => {
  const C = [H, cat('CVS_52MCQ1', 'CVS')]; // anchor 54: prior 53 absent
  assert.strictEqual(detect(C, S, {}, [], { anchor: 54 }).items.length, 0);
});
t('claim attached; mine only for caller email; email never leaked', () => {
  const C = [H, cat('CVS_53MCQ1', 'CVS'), cat('CVS_53FMT', 'CVS')];
  const claims = [{ categoryId: 'CVS_54MCQ1', email: 'Me@kku.ac.th', status: 'CLAIMED' }, { categoryId: 'CVS_54FMT', email: 'x@kku.ac.th', status: 'EXPIRED' }];
  const mine = detect(C, S, {}, claims, { anchor: 54, email: 'me@kku.ac.th' });
  const other = detect(C, S, {}, claims, { anchor: 54, email: 'z@kku.ac.th' });
  const by = r => Object.fromEntries(r.items.map(i => [i.group, i.claim]));
  assert.deepStrictEqual(by(mine), { FMT: null, MCQ1: { status: 'CLAIMED', mine: true } });
  assert.deepStrictEqual(by(other), { FMT: null, MCQ1: { status: 'CLAIMED', mine: false } });
  assert.ok(!JSON.stringify(mine).includes('kku.ac.th'));
});
t('anchor warnings + invalid anchor', () => {
  const C = [H, cat('CVS_53MCQ1', 'CVS'), cat('CVS_54MCQ1', 'CVS')]; // inferred = 54
  assert.strictEqual(detect(C, S, {}, [], { anchor: 54 }).anchor.warning, null);
  assert.strictEqual(detect(C, S, {}, [], { anchor: 55 }).anchor.warning, null);
  assert.strictEqual(detect(C, S, {}, [], { anchor: 53 }).anchor.warning, 'anchor_behind');
  assert.strictEqual(detect(C, S, {}, [], { anchor: 57 }).anchor.warning, 'anchor_far_ahead');
  assert.strictEqual(detect(C, S, {}, [], { anchor: 54 }).anchor.inferred, 54);
  assert.strictEqual(detect(C, S, {}, [], { anchor: 'x' }).message, 'invalid_anchor');
});

// col-G counter
t('countQuestionsByCategory_ shapes', () => {
  const rows = [['["A","B"]'], ["['A','C']"], ['A'], [''], ['[bad'], ['["A","A"]'], ['[1,"D"]'], [null], ['{"x":[1]}']];
  const c = JSON.parse(JSON.stringify(ctx.countQuestionsByCategory_(rows)));
  assert.deepStrictEqual(c, { A: 4, B: 1, C: 1, D: 1 });
});
t('readQuestionCategoryCounts_ reads col G only; empty sheet', () => {
  let args;
  const sh = n => ({ getLastRow: () => n, getRange: (...a) => (args = a, { getValues: () => [['["Q"]'], ['Q']] }) });
  assert.deepStrictEqual(JSON.parse(JSON.stringify(ctx.readQuestionCategoryCounts_({ getSheetByName: () => sh(3) }))), { Q: 2 });
  assert.deepStrictEqual(args, [2, 7, 2, 1]);
  assert.deepStrictEqual(JSON.parse(JSON.stringify(ctx.readQuestionCategoryCounts_({ getSheetByName: () => sh(1) }))), {});
  assert.deepStrictEqual(JSON.parse(JSON.stringify(ctx.readQuestionCategoryCounts_({ getSheetByName: () => null }))), {});
});
t('readExamClaims_ missing sheet -> []', () => {
  assert.deepStrictEqual(JSON.parse(JSON.stringify(ctx.readExamClaims_({ getSheetByName: () => null }))), []);
});

// router wiring
t('router-doGet dispatches getMissingExams', () => {
  assert.ok(/action == 'getMissingExams'\) return getMissingExamsDataCached\(e\.parameter\.scope, __startTime\)/.test(read('router-doGet.gs')));
});

// ── claims (T4 #202): real exam-tracker.gs claim fns + real config.gs constants + real requireRole_/checkActionRateLimit, stubbed sheet/cache ──
vm.runInContext(cfg.slice(cfg.indexOf('var CURRENT_BATCH_ANCHOR'), cfg.indexOf('// ชื่อผู้รับโอนจริง')), ctx);
const grab = (file, name) => { const s = read(file).replace(/\r/g, ''), i = s.indexOf('function ' + name + '('); return s.slice(i, s.indexOf('\n}\n', i) + 2); };
vm.runInContext(grab('admin.gs', 'requireRole_') + grab('intelsphere.gs', 'checkActionRateLimit'), ctx);
const T0 = Date.UTC(2026, 10, 30, 5, 0, 0); // 12:00 Bangkok
const MIN = 60000, ISO0 = new Date(T0).toISOString();
const CC = [H, cat('CVS_53MCQ1', 'CVS'), cat('CVS_53MCQ2', 'CVS'), cat('CVS_53FMT', 'CVS')]; // missing: CVS_54MCQ1, CVS_54MCQ2, CVS_54FMT
const mkSheet = rows => ({ rows, getLastRow: () => rows.length, getDataRange: () => ({ getValues: () => rows.map(r => r.slice()) }),
  appendRow: a => { rows.push(a); },
  getRange: (r, c, nr, nc) => { nr = nr || 1; nc = nc || 1; const o = {
    setValue: v => { rows[r - 1][c - 1] = v; },
    setValues: vs => { vs.forEach((row, i) => row.forEach((v, j) => { rows[r - 1 + i][c - 1 + j] = v; })); },
    getValues: () => rows.slice(r - 1, r - 1 + nr).map(x => x.slice(c - 1, c - 1 + nc)),
    setFontWeight: () => o, setBackground: () => o }; return o; } });
let env, uid;
const mkEnv = (qCats) => {
  const m = {}; uid = 0;
  const cache = { get: k => (k in m ? m[k] : null), put: (k, v) => { m[k] = v; }, m };
  ctx.CacheService = { getScriptCache: () => cache };
  ctx.Utilities = { getUuid: () => 'claim-' + String(++uid).padStart(8, '0') };
  const sheets = { Questions: mkSheet([['hdr']].concat((qCats || []).map(c => [0, 0, 0, 0, 0, 0, '["' + c + '"]']))) };
  env = { cache, sheets, ss: { getSheetByName: x => sheets[x] || null, insertSheet: x => (sheets[x] = mkSheet([])) } };
  return env;
};
const claim = (email, role, categoryId, driveFileId, pageCount, nowMs) => JSON.parse(JSON.stringify(ctx.claimMissingExamCore_(env.ss,
  { email, role, categoryId, driveFileId, pageCount, catRows: CC, structRows: S, nowMs: nowMs === undefined ? T0 : nowMs })));
const seed = (...rows) => { if (!env.sheets.Exam_Claims) env.ss.insertSheet('Exam_Claims').rows.push(ctx.EXAM_CLAIMS_HEADER_.slice()); rows.forEach(r => env.sheets.Exam_Claims.rows.push(r)); };

t('claim core: first claim row layout A-L, email lowercased, header lazily created', () => {
  mkEnv();
  const r = claim('A@KKU.ac.th', 'Student', 'CVS_54MCQ1', '', 90);
  assert.deepStrictEqual(r, { result: 'success', claimId: 'claim-00000001', batchBudget: 26, resumed: false });
  const rows = env.sheets.Exam_Claims.rows;
  assert.strictEqual(rows.length, 2);
  assert.deepStrictEqual(Array.from(rows[0]), ['ClaimID', 'CategoryID', 'SubjectID', 'Batch', 'DriveFileId', 'Email', 'Status', 'CreatedAt', 'UpdatedAt', 'BatchesUsed', 'BatchBudget', 'PendingRef']);
  assert.deepStrictEqual(Array.from(rows[1]), ['claim-00000001', 'CVS_54MCQ1', 'CVS', 54, '', 'a@kku.ac.th', 'CLAIMED', ISO0, ISO0, 0, 26, '']);
});
t('claim core: other email same category / same DriveFileId other category -> already_claimed, no email leak', () => {
  mkEnv();
  assert.strictEqual(claim('a@kku.ac.th', 'Student', 'CVS_54MCQ1', DRIVE, 8).result, 'success');
  const c1 = claim('b@kku.ac.th', 'Student', 'CVS_54MCQ1', '', 8);
  assert.deepStrictEqual(c1, { result: 'error', message: 'already_claimed' });
  const c2 = claim('b@kku.ac.th', 'Student', 'CVS_54FMT', DRIVE, 8);
  assert.deepStrictEqual(c2, { result: 'error', message: 'already_claimed', categoryId: 'CVS_54MCQ1' });
  assert.ok(!JSON.stringify([c1, c2]).includes('kku.ac.th'));
  assert.strictEqual(env.sheets.Exam_Claims.rows.length, 2);
});
t('claim core: same email re-claim same category resumes, no new row, not counted to daily cap', () => {
  mkEnv();
  const a = claim('a@kku.ac.th', 'Student', 'CVS_54MCQ1', '', 8);
  claim('a@kku.ac.th', 'Student', 'CVS_54FMT', '', 8); // 2 claims today = cap
  const again = claim('a@kku.ac.th', 'Student', 'CVS_54MCQ1', '', 50, T0 + 5 * MIN);
  assert.deepStrictEqual(again, { result: 'success', claimId: a.claimId, batchBudget: a.batchBudget, resumed: true });
  assert.strictEqual(env.sheets.Exam_Claims.rows.length, 3);
  assert.strictEqual(env.sheets.Exam_Claims.rows[1][8], new Date(T0 + 5 * MIN).toISOString());
});
t('claim core: stale claim reclaimable by other email; row EXPIRED + BatchesUsed synced from cache counter', () => {
  mkEnv();
  const a = claim('a@kku.ac.th', 'Student', 'CVS_54MCQ1', '', 8);
  env.cache.put('claim_batches_' + a.claimId, '3');
  const b = claim('b@kku.ac.th', 'Student', 'CVS_54MCQ1', '', 8, T0 + (ctx.EXAM_CLAIM_TTL_MIN + 1) * MIN);
  assert.strictEqual(b.result, 'success'); assert.notStrictEqual(b.claimId, a.claimId);
  const rows = env.sheets.Exam_Claims.rows;
  assert.strictEqual(rows[1][6], 'EXPIRED'); assert.strictEqual(rows[1][9], 3);
  assert.strictEqual(rows[2][6], 'CLAIMED');
});
t('claim core: cache heartbeat keeps claim live past TTL', () => {
  mkEnv();
  const a = claim('a@kku.ac.th', 'Student', 'CVS_54MCQ1', '', 8);
  env.cache.put('claim_hb_' + a.claimId, String(T0 + 100 * MIN));
  assert.deepStrictEqual(claim('b@kku.ac.th', 'Student', 'CVS_54MCQ1', '', 8, T0 + 121 * MIN), { result: 'error', message: 'already_claimed' });
  assert.strictEqual(env.sheets.Exam_Claims.rows[1][6], 'CLAIMED');
});
t('claim core: daily cap 2 per email/Bangkok day; DEVELOPER exempt; next day ok; CANCELLED not counted', () => {
  mkEnv();
  assert.strictEqual(claim('a@kku.ac.th', 'Student', 'CVS_54MCQ1', '', 8).result, 'success');
  assert.strictEqual(claim('a@kku.ac.th', 'Student', 'CVS_54FMT', '', 8).result, 'success');
  assert.deepStrictEqual(claim('a@kku.ac.th', 'Student', 'CVS_54MCQ2', '', 8), { result: 'error', message: 'daily_cap' });
  assert.strictEqual(claim('dev@kku.ac.th', 'DEVELOPER', 'CVS_54MCQ2', '', 8).result, 'success');
  assert.strictEqual(claim('a@kku.ac.th', 'Student', 'CVS_54MCQ1', '', 8, T0 + 13 * 3600000).result, 'success'); // 01:00 next Bangkok day
  mkEnv();
  const row = (id, cat, st) => [id, cat, 'CVS', 54, '', 'a@kku.ac.th', st, ISO0, ISO0, 0, 5, ''];
  seed(row('x-00000001', 'CVS_54MCQ1', 'CANCELLED'), row('x-00000002', 'CVS_54FMT', 'CANCELLED'));
  assert.strictEqual(claim('a@kku.ac.th', 'Student', 'CVS_54MCQ2', '', 8).result, 'success');
});
t('readExamClaims_: stale CLAIMED reads as EXPIRED without a claim/sweep; sheet untouched; tracker shows open', () => {
  mkEnv();
  const row = (id, cat, st, iso) => [id, cat, 'CVS', 54, '', 'a@kku.ac.th', st, iso, iso, 0, 5, ''];
  seed(row('stale-0000001', 'CVS_54MCQ1', 'CLAIMED', ISO0), row('live-00000001', 'CVS_54FMT', 'CLAIMED', ISO0),
    row('sub-00000001', 'CVS_54MCQ2', 'SUBMITTED', ISO0));
  const now = T0 + (ctx.EXAM_CLAIM_TTL_MIN + 1) * MIN;
  env.cache.put('claim_hb_live-00000001', String(T0 + 60 * MIN)); // heartbeat keeps FMT live
  const before = JSON.stringify(env.sheets.Exam_Claims.rows);
  const claims = JSON.parse(JSON.stringify(ctx.readExamClaims_(env.ss, now)));
  assert.deepStrictEqual(claims.map(c => [c.categoryId, c.status]), [['CVS_54MCQ1', 'EXPIRED'], ['CVS_54FMT', 'CLAIMED'], ['CVS_54MCQ2', 'SUBMITTED']]);
  assert.strictEqual(JSON.stringify(env.sheets.Exam_Claims.rows), before); // read-only
  const r = detect(CC, S, {}, claims, { anchor: 54 });
  const byId = {}; r.items.forEach(i => { byId[i.categoryId] = i; });
  assert.ok(!byId.CVS_54MCQ1.claim, 'expired claim must read as open');
  assert.ok(byId.CVS_54FMT.claim && byId.CVS_54MCQ2.claim);
  // within TTL -> still CLAIMED
  assert.strictEqual(ctx.readExamClaims_(env.ss, T0 + 10 * MIN)[0].status, 'CLAIMED');
  // default nowMs = Date.now(): row older than TTL reads EXPIRED
  mkEnv(); seed(row('old-00000001', 'CVS_54MCQ1', 'CLAIMED', new Date(Date.now() - (ctx.EXAM_CLAIM_TTL_MIN + 5) * MIN).toISOString()));
  assert.strictEqual(ctx.readExamClaims_(env.ss)[0].status, 'EXPIRED');
});
t('claim core: validation + unknown/has-questions + budget formula', () => {
  mkEnv(['CVS_54MCQX']);
  assert.strictEqual(claim('a@kku.ac.th', 'Student', 'CVS_54MCQX', '', 8).message, 'already_has_questions');
  assert.strictEqual(claim('a@kku.ac.th', 'Student', 'CVS_99MCQ1', '', 8).message, 'unknown_category');
  [['', 8], ['a b', 8], [123, 8], ['CVS_54MCQ1', 0], ['CVS_54MCQ1', 1.5], ['CVS_54MCQ1', 401], ['CVS_54MCQ1', 'abc'], ['CVS_54MCQ1', undefined]]
    .forEach(([c, p]) => assert.strictEqual(claim('a@kku.ac.th', 'Student', c, '', p).message, 'bad_request', JSON.stringify([c, p])));
  assert.strictEqual(claim('a@kku.ac.th', 'Student', 'CVS_54MCQ1', 'short', 8).message, 'bad_request');
  assert.strictEqual(env.sheets.Exam_Claims, undefined); // nothing created on rejected requests
  [[1, 4], [4, 4], [5, 5], [90, 26]].forEach(([pages, want]) => {
    mkEnv();
    assert.strictEqual(ctx.examClaimBudget_(pages), want);
    assert.strictEqual(claim('a@kku.ac.th', 'Student', 'CVS_54MCQ1', '', pages).batchBudget, want);
  });
  mkEnv(); assert.strictEqual(claim('a@kku.ac.th', 'Student', 'CVS_54MCQ1', '', '90').batchBudget, 26);
});

// convertPdfBatch claim gate: real inserted router text run against real exam-tracker.gs fns
const router = read('router-doPost.gs').replace(/\r/g, '');
const gateStart = router.indexOf('if (data.claimId) {');
const gateText = router.slice(gateStart, router.indexOf('      try {\n        var pcRes', gateStart));
ctx.SHEET_ID = 'S'; ctx.SpreadsheetApp = { openById: () => env.ss };
ctx.ContentService = { createTextOutput: s => ({ setMimeType: () => s }), MimeType: { JSON: 'json' } };
const runGate = vm.runInContext('(function (data, pcUser) {' + gateText + '\nreturn null;})', ctx);
const gate = (data, user) => { const o = runGate(data, user); return o === null ? null : JSON.parse(o).message; };
const seedLive = (id, email, status, budget) => seed([id, 'CVS_54MCQ1', 'CVS', 54, '', email, status || 'CLAIMED', new Date().toISOString(), new Date().toISOString(), 0, budget === undefined ? 4 : budget, '']);
t('gate: foreign/unknown/EXPIRED/SUBMITTED claimId -> claim_invalid; missing pcUser.email -> claim_invalid', () => {
  mkEnv();
  seedLive('own-00000001', 'a@kku.ac.th'); seedLive('exp-00000001', 'a@kku.ac.th', 'EXPIRED'); seedLive('sub-00000001', 'a@kku.ac.th', 'SUBMITTED');
  const a = { email: 'A@kku.ac.th', role: 'Student' };
  assert.strictEqual(gate({ claimId: 'own-00000001' }, { email: 'b@kku.ac.th', role: 'Student' }), 'claim_invalid');
  assert.strictEqual(gate({ claimId: 'nope-0000001' }, a), 'claim_invalid');
  assert.strictEqual(gate({ claimId: 'exp-00000001' }, a), 'claim_invalid');
  assert.strictEqual(gate({ claimId: 'sub-00000001' }, a), 'claim_invalid');
  assert.strictEqual(gate({ claimId: 'own-00000001' }, { role: 'Admin' }), 'claim_invalid');
  assert.strictEqual(gate({ claimId: 'bad id!' }, a), 'claim_invalid');
  assert.strictEqual(gate({ claimId: 'own-00000001' }, a), null);
});
t('gate: budget N allows exactly N calls, counter +1 per allowed call', () => {
  mkEnv(); seedLive('own-00000001', 'a@kku.ac.th', 'CLAIMED', 2);
  const a = { email: 'a@kku.ac.th', role: 'Student' };
  assert.strictEqual(gate({ claimId: 'own-00000001' }, a), null);
  assert.strictEqual(gate({ claimId: 'own-00000001' }, a), null);
  assert.strictEqual(gate({ claimId: 'own-00000001' }, a), 'claim_budget_exhausted');
  assert.strictEqual(env.cache.m['claim_batches_own-00000001'], '2');
  assert.ok(Number(env.cache.m['claim_hb_own-00000001']) > 0);
});
t('gate: email-keyed hourly limit shared across tokens; DEVELOPER skips it', () => {
  mkEnv(); const a = { email: 'a@kku.ac.th', role: 'Student' };
  for (let i = 0; i < ctx.EXAM_CONVERT_CLAIM_BATCHES_PER_HOUR; i++) assert.strictEqual(gate({ claimId: 'nope-0000001', sessionToken: 'tok' + (i % 3) }, a), 'claim_invalid');
  assert.strictEqual(gate({ claimId: 'nope-0000001', sessionToken: 'tok9' }, a), 'daily_cap');
  assert.strictEqual(gate({ claimId: 'nope-0000001', sessionToken: 'tok1' }, { email: 'c@kku.ac.th', role: 'Student' }), 'claim_invalid');
  for (let i = 0; i < ctx.EXAM_CONVERT_CLAIM_BATCHES_PER_HOUR + 20; i++) assert.strictEqual(gate({ claimId: 'nope-0000001' }, { email: 'd@kku.ac.th', role: 'DEVELOPER' }), 'claim_invalid');
});
t('router text: localizedActions has claimMissingExam; gate placement + purity; rate-limit region untouched', () => {
  assert.ok(/var localizedActions = \[[^\]]*'claimMissingExam'[^\]]*\]/.test(router));
  const iUser = router.indexOf('var pcUser = null;'), iGate = router.indexOf('if (data.claimId) {'), iCall = router.indexOf('callGeminiConverter(pcPrompt');
  assert.ok(iUser > -1 && iUser < iGate && iGate < iCall);
  assert.strictEqual(router.split('var pcUser = null;').length, 2);
  assert.ok(!/LockService|tryLock|setValue|appendRow/.test(gateText));
  const slice = s => s.slice(s.indexOf("if (action === 'convertPdfBatch') {"), s.indexOf('var pcUser = null;'));
  const region = slice(router);
  assert.ok(region.includes('rl_pdfconv_') && region.includes('rl_pdfconv_dev_'));
  let head = null; try { head = require('child_process').execSync('git show HEAD:router-doPost.gs', { cwd: root, encoding: 'utf8', maxBuffer: 1 << 26 }).replace(/\r/g, ''); } catch (e) { /* not a git checkout */ }
  if (head !== null) assert.strictEqual(region, slice(head));
  const b0 = router.indexOf("if (action === 'claimMissingExam') {"), branch = router.slice(b0, router.indexOf("if (action === 'submitVote') {", b0));
  assert.ok(branch.includes('verifyAnySession(data.sessionToken)') && !/data\.(email|userEmail)/.test(branch));
});

console.log('exam-tracker-harness: ' + n + ' cases, all assertions passed');
