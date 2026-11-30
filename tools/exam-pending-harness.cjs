// Offline harness for exam-pending.gs (T6a: submitConvertedExam sanitizer / mint / stage / publish / duplicate) + router wiring.
// Real source: exam-tracker.gs, exam-pending.gs, bulk-questions.gs importQuestionRows_, maintenance.gs setCategorySourcePdfData,
// images.gs getOrCreateFolder, admin.gs requireRole_, intelsphere.gs checkActionRateLimit. Stubs: sheets, Drive, cache, version/log/mirror counters.
// Run: node tools/exam-pending-harness.cjs (from repo root)
const fs = require('fs'), vm = require('vm'), path = require('path'), assert = require('assert');
const root = path.join(__dirname, '..');
const read = f => fs.readFileSync(path.join(root, f), 'utf8').replace(/\r/g, '');
const grab = (file, name) => { const s = read(file), i = s.indexOf('function ' + name + '('); assert.ok(i > -1, name); return s.slice(i, s.indexOf('\n}\n', i) + 2); };
new vm.Script(read('exam-pending.gs'), { filename: 'exam-pending.gs' });

const ctx = { console, Date, JSON, Object, Array, String, Math, parseInt };
vm.createContext(ctx);
const cfg = read('config.gs');
vm.runInContext(cfg.slice(cfg.indexOf('function parseCatJson_'), cfg.indexOf('// ───', cfg.indexOf('function parseCatJson_'))), ctx);
vm.runInContext(cfg.slice(cfg.indexOf('var CURRENT_BATCH_ANCHOR'), cfg.indexOf('// ชื่อผู้รับโอนจริง')), ctx);
vm.runInContext(read('exam-tracker.gs') + '\n' + read('exam-pending.gs'), ctx);
vm.runInContext(grab('admin.gs', 'requireRole_') + grab('intelsphere.gs', 'checkActionRateLimit') + grab('bulk-questions.gs', 'importQuestionRows_') +
  grab('maintenance.gs', 'setCategorySourcePdfData') + grab('images.gs', 'getOrCreateFolder'), ctx);
ctx.DRIVE_FOLDER_ID = 'ROOT-FOLDER';
ctx.MimeType = { PLAIN_TEXT: 'text/plain' };
const J = x => JSON.parse(JSON.stringify(x));
let n = 0;
const t = (name, fn) => { try { fn(); } catch (e) { e.message = '[' + name + '] ' + e.message; throw e; } n++; };

// ── fixtures ──
const H = ['CategoryID', 'SubjectRef', 'AccordionGroup', 'CategoryName', 'Source_Exam_Drive_ID', 'Source_Key_Drive_ID'];
const cat = (id, sub, drive, acc) => [id, sub, acc || 'ACC_' + id.replace(/^.*?_\d+_?/, ''), id + ' name', drive || '', ''];
const S = [['Year', 'SubjectID', 'Name'], [1, 'CVS', 'Cardio']];
const DRIVE = 'A'.repeat(33), DRIVE2 = 'B'.repeat(33);
const T0 = Date.UTC(2026, 10, 30, 5, 0, 0), MIN = 60000, ISO0 = new Date(T0).toISOString();
const mkSheet = rows => ({ rows, getLastRow: () => rows.length, getLastColumn: () => rows.reduce((m, r) => Math.max(m, r.length), 0),
  getDataRange: () => ({ getValues: () => rows.map(r => r.slice()) }),
  appendRow: a => { rows.push(a); },
  getRange: (r, c, nr, nc) => { nr = nr || 1; nc = nc || 1; const o = {
    setValue: v => { rows[r - 1][c - 1] = v; },
    getValue: () => (rows[r - 1] || [])[c - 1],
    setValues: vs => { vs.forEach((row, i) => { rows[r - 1 + i] = rows[r - 1 + i] || []; row.forEach((v, j) => { rows[r - 1 + i][c - 1 + j] = v; }); }); },
    getValues: () => rows.slice(r - 1, r - 1 + nr).map(x => x.slice(c - 1, c - 1 + nc)),
    setFontWeight: () => o, setBackground: () => o }; return o; } });
let env, uid, calls;
// opts: {qCats:[col G cells], qIds:[col A ids], cats:[Category rows], claims:[claim rows]}
const mkEnv = (opts) => {
  opts = opts || {}; uid = 0;
  const m = {}, cache = { get: k => (k in m ? m[k] : null), put: (k, v) => { m[k] = v; }, remove: k => { delete m[k]; }, m };
  ctx.CacheService = { getScriptCache: () => cache };
  ctx.Utilities = { getUuid: () => 'pend-' + String(++uid).padStart(8, '0') };
  const folders = {}, files = [];
  const mkFolder = (id, name) => (folders[id] = { id, name, children: {}, getId: () => id, isTrashed: () => false,
    getFoldersByName: nm => { const f = folders[id].children[nm]; return { hasNext: () => !!f, next: () => f }; },
    createFolder: nm => (folders[id].children[nm] = mkFolder(id + '/' + nm, nm)),
    createFile: (name, content, mime) => { const f = { id: 'file-' + (files.length + 1), name, content, mime, trashed: false, getId() { return this.id; }, setTrashed(v) { this.trashed = v; }, isTrashed() { return this.trashed; }, getBlob() { const c = this.content; return { getDataAsString: () => c }; } }; files.push(f); folders[id].files = (folders[id].files || []).concat(f); return f; } });
  mkFolder('ROOT-FOLDER', 'root');
  ctx.DriveApp = { getFolderById: id => { if (!folders[id]) throw new Error('no folder ' + id); return folders[id]; },
    getFileById: id => { const f = files.find(x => x.id === id); if (!f) throw new Error('no file ' + id); return f; } };
  const qRows = [['hdr']].concat((opts.qCats || []).map(c => ['x_1', 'p', '', 'a///b', 'A', '', '["' + c + '"]']), (opts.qIds || []).map(id => [id, 'p', '', 'a///b', 'A', '', '']));
  const sheets = { Questions: mkSheet(qRows), Category: mkSheet([H].concat(opts.cats || [cat('CVS_53MCQ1', 'CVS', '', 'ACC_MCQ1'), cat('CVS_53MCQ2', 'CVS', '', 'ACC_MCQ2'), cat('CVS_54MCQ2', 'CVS', DRIVE2, 'ACC_MCQ2')])),
    Structure: mkSheet(S.map(r => r.slice())), Exam_Claims: mkSheet([ctx.EXAM_CLAIMS_HEADER_.slice()].concat(opts.claims || [])) };
  calls = { ver: 0, catVer: 0, sort: 0, mark: [], logs: [], mirror: [] };
  ctx.updateVersion = () => { calls.ver++; };
  ctx.updateCategoryVersion = () => { calls.catVer++; };
  ctx.sortCategorySheet = () => { calls.sort++; };
  ctx.sbMarkSheet_ = s => { calls.mark.push(s); };
  ctx.sbMirrorQuestionSheetRows_ = rows => { calls.mirror.push(rows); };
  ctx.logImportOverwrites_ = () => {};
  ctx.writeAdminLog = (...a) => { calls.logs.push(a); };
  env = { cache, sheets, folders, files, ss: { getSheetByName: x => sheets[x] || null, insertSheet: x => (sheets[x] = mkSheet([])) } };
  return env;
};
const claimRow = (id, catId, email, status, drive, ref) => [id, catId, 'CVS', 54, drive || '', email, status || 'CLAIMED', ISO0, ISO0, 0, 26, ref || ''];
const Q = o => Object.assign({ problem: 'P', img: '', choices: 'a///b', answer: 'A', explain: 'E', category: ['X'] }, o);
const submit = (over) => J(ctx.submitConvertedExamCore_(env.ss, Object.assign({ email: 'a@kku.ac.th', role: 'Student', displayName: 'Aa', claimId: 'claim-00000001', questions: [Q()], metadata: 'md', nowMs: T0 }, over)));
const snap = names => JSON.stringify(names.map(x => env.sheets[x] && env.sheets[x].rows));
const CID = 'CVS_54MCQ1';

// ── sanitizer ──
const san = (raw) => J(ctx.examSanitizeQuestions_(raw, CID));
t('sanitizer: formula prefix on problem/choices/answer/explain, idempotent', () => {
  const r = san([Q({ problem: '=1+1', choices: '+a///b', answer: '-x', explain: '@y' })]);
  assert.strictEqual(r.ok, true);
  assert.deepStrictEqual(r.questions[0], { problem: ' =1+1', img: '', choices: ' +a///b', answer: ' -x', explain: ' @y', category: [CID] });
  assert.strictEqual(J(ctx.examSafeCell_(' =1')), ' =1'); assert.strictEqual(ctx.examSafeCell_('ok'), 'ok');
});
t('sanitizer: img coercion + requireImgCount', () => {
  const r = san([Q({ img: 'require_img' }), Q({ img: 'https://drive.google.com/x' }), Q({ img: undefined }), Q({ img: 'require_img///x' }), Q({ img: 'require_img' })]);
  assert.deepStrictEqual(r.questions.map(q => q.img), ['require_img', '', '', '', 'require_img']);
  assert.strictEqual(r.requireImgCount, 2);
});
t('sanitizer: choices 2..8 non-empty parts', () => {
  const mk = k => Array.from({ length: k }, (_, i) => 'c' + i).join('///');
  assert.strictEqual(san([Q({ choices: mk(2) })]).ok, true);
  assert.strictEqual(san([Q({ choices: mk(8) })]).ok, true);
  ['c', mk(9), 'a///', 'a/// ///b', '///', '', 5, null, ['a', 'b']].forEach(c => assert.deepStrictEqual(san([Q({ choices: c })]), { ok: false, message: 'bad_request' }, JSON.stringify(c)));
});
t('sanitizer: caps + type checks', () => {
  assert.strictEqual(san([Q({ problem: 'x'.repeat(20000) })]).ok, true);
  assert.strictEqual(san([Q({ problem: 'x'.repeat(20001) })]).message, 'bad_request');
  assert.strictEqual(san([Q({ answer: 'x'.repeat(2000) })]).ok, true);
  assert.strictEqual(san([Q({ answer: 'x'.repeat(2001) })]).message, 'bad_request');
  assert.strictEqual(san([Q({ explain: '' })]).ok, true);
  assert.strictEqual(san([Q({ explain: 'x'.repeat(20001) })]).message, 'bad_request');
  [{ problem: '' }, { problem: '  ' }, { problem: 1 }, { answer: '' }, { answer: 3 }, { explain: 1 }, { explain: undefined }].forEach(o => assert.strictEqual(san([Q(o)]).message, 'bad_request', JSON.stringify(o)));
  [null, 'x', 5, [1]].forEach(q => assert.strictEqual(san([q]).message, 'bad_request'));
});
t('sanitizer: count limits and non-array', () => {
  assert.strictEqual(san([]).message, 'no_questions');
  assert.strictEqual(san(undefined).message, 'bad_request'); assert.strictEqual(san({ length: 1 }).message, 'bad_request'); assert.strictEqual(san('x').message, 'bad_request');
  assert.strictEqual(san(Array.from({ length: 200 }, () => Q())).ok, true);
  assert.strictEqual(san(Array.from({ length: 201 }, () => Q())).message, 'too_many_questions');
});
t('sanitizer: forged id ignored, extra fields dropped, category[0] forced, extras filtered', () => {
  const r = san([Q({ questionId: 'FORGED_1', id: 'F2', _id: 'F3', url: 'http://x', category: ['EVIL_CAT', 'OK_1', 'OK_1', 5, null, 'a///b', 'q"q', '  OK_2 ', CID, 'E3', 'E4', 'E5', 'E6'] })]);
  assert.deepStrictEqual(Object.keys(r.questions[0]), ['problem', 'img', 'choices', 'answer', 'explain', 'category']);
  assert.deepStrictEqual(r.questions[0].category, [CID, 'OK_1', 'OK_2', 'E3', 'E4', 'E5']); // 5 extras max, [0]=categoryId
  assert.deepStrictEqual(san([Q({ category: undefined })]).questions[0].category, [CID]);
  assert.deepStrictEqual(san([Q({ category: 'EVIL' })]).questions[0].category, [CID]);
});

// ── mint ──
t('mint: _1.._7 + stray _12 -> next _13; empty -> _1; metachar prefix safe', () => {
  mkEnv({ qIds: ['CVS_54MCQ1_1', 'CVS_54MCQ1_2', 'CVS_54MCQ1_3', 'CVS_54MCQ1_4', 'CVS_54MCQ1_5', 'CVS_54MCQ1_6', 'CVS_54MCQ1_7', 'CVS_54MCQ1_12', 'CVS_54MCQ1_x', 'CVS_54MCQ1_5_1', 'XCVS_54MCQ1_99', 'CVS_54MCQ10_50'] });
  assert.deepStrictEqual(J(ctx.examMintQuestionIds_(env.ss, 'CVS_54MCQ1', 3)), ['CVS_54MCQ1_13', 'CVS_54MCQ1_14', 'CVS_54MCQ1_15']);
  mkEnv();
  assert.deepStrictEqual(J(ctx.examMintQuestionIds_(env.ss, 'CVS_54MCQ1', 2)), ['CVS_54MCQ1_1', 'CVS_54MCQ1_2']);
  mkEnv({ qIds: ['A.B_1', 'AxB_9', 'A.B_3'] });
  assert.deepStrictEqual(J(ctx.examMintQuestionIds_(env.ss, 'A.B', 1)), ['A.B_4']); // '.' not a wildcard
  const sh = env.sheets.Questions; let args;
  const orig = sh.getRange; sh.getRange = (...a) => (args = a, orig(...a)); ctx.examMintQuestionIds_(env.ss, 'A.B', 1);
  assert.deepStrictEqual(args.slice(0, 2).concat(args[3]), [2, 1, 1]); // col A only
});
t('priorCategoryRow_: same subject/batch/key only', () => {
  mkEnv();
  const rows = env.sheets.Category.rows;
  assert.strictEqual(ctx.examPriorCategoryRow_(rows, 'CVS', 53, 'MCQ2')[2], 'ACC_MCQ2');
  assert.strictEqual(ctx.examPriorCategoryRow_(rows, 'CVS', 53, 'FMT'), null);
  assert.strictEqual(ctx.examPriorCategoryRow_(rows, 'RESP', 53, 'MCQ1'), null);
});

// ── submit: gate ──
const live = () => mkEnv({ claims: [claimRow('claim-00000001', CID, 'a@kku.ac.th', 'CLAIMED', DRIVE)] });
t('submit: wrong owner / unknown / malformed / expired / non-CLAIMED -> claim_invalid, no side effects', () => {
  mkEnv({ claims: [claimRow('claim-00000001', CID, 'a@kku.ac.th', 'CLAIMED'), claimRow('claim-00000002', 'CVS_54MCQ2', 'a@kku.ac.th', 'EXPIRED'), claimRow('claim-00000003', 'CVS_54MCQ2', 'a@kku.ac.th', 'REJECTED'), claimRow('claim-00000004', 'CVS_54MCQ2', 'a@kku.ac.th', 'CANCELLED')] });
  const before = snap(['Questions', 'Category', 'Exam_Claims', 'Pending_Exams']);
  const bad = o => assert.deepStrictEqual(submit(o), { result: 'error', message: 'claim_invalid' }, JSON.stringify(o));
  bad({ email: 'b@kku.ac.th' }); bad({ claimId: 'nope-0000001' }); bad({ claimId: 'bad id!' }); bad({ claimId: 12345678 }); bad({ claimId: undefined }); bad({ email: '' });
  bad({ nowMs: T0 + (ctx.EXAM_CLAIM_TTL_MIN + 1) * MIN });
  ['claim-00000002', 'claim-00000003', 'claim-00000004'].forEach(id => bad({ claimId: id }));
  assert.strictEqual(snap(['Questions', 'Category', 'Exam_Claims', 'Pending_Exams']), before);
  assert.strictEqual(env.files.length, 0);
  mkEnv(); assert.deepStrictEqual(submit(), { result: 'error', message: 'claim_invalid' }); // no Exam_Claims rows
  env.sheets.Exam_Claims = undefined; assert.strictEqual(submit().message, 'claim_invalid'); // no sheet at all
});
t('submit: heartbeat keeps claim live past TTL', () => {
  live(); env.cache.put('claim_hb_claim-00000001', String(T0 + 100 * MIN));
  assert.strictEqual(submit({ nowMs: T0 + 121 * MIN }).mode, 'staged');
});
t('submit: validation errors surface, nothing written', () => {
  live(); const before = snap(['Questions', 'Category', 'Exam_Claims']);
  assert.strictEqual(submit({ questions: [] }).message, 'no_questions');
  assert.strictEqual(submit({ questions: 'x' }).message, 'bad_request');
  assert.strictEqual(submit({ questions: [Q({ choices: 'only' })] }).message, 'bad_request');
  assert.strictEqual(submit({ questions: Array.from({ length: 201 }, () => Q()) }).message, 'too_many_questions');
  assert.strictEqual(snap(['Questions', 'Category', 'Exam_Claims']), before); assert.strictEqual(env.files.length, 0); assert.strictEqual(env.sheets.Pending_Exams, undefined);
});
t('submit: category with questions -> already_has_questions; unknown category -> unknown_category (both roles, no file/row)', () => {
  mkEnv({ qCats: [CID], claims: [claimRow('claim-00000001', CID, 'a@kku.ac.th', 'CLAIMED')] });
  ['Student', 'DEVELOPER', 'Admin'].forEach(role => assert.deepStrictEqual(submit({ role }), { result: 'error', message: 'already_has_questions' }, role));
  assert.strictEqual(env.files.length, 0); assert.strictEqual(env.sheets.Pending_Exams, undefined); assert.strictEqual(env.sheets.Exam_Claims.rows[1][6], 'CLAIMED');
  mkEnv({ claims: [claimRow('claim-00000001', 'CVS_99MCQ1', 'a@kku.ac.th', 'CLAIMED')] });
  ['Student', 'DEVELOPER'].forEach(role => assert.deepStrictEqual(submit({ role }), { result: 'error', message: 'unknown_category' }, role));
  assert.strictEqual(env.files.length, 0);
});

// ── submit: staged ──
t('submit Student -> staged: Drive file in Pending_Exams, Pending row A-L, claim SUBMITTED+PendingRef, no Category/Questions writes', () => {
  live(); env.cache.put('claim_batches_claim-00000001', '3');
  const before = snap(['Questions', 'Category']);
  const r = submit({ questions: [Q({ img: 'require_img', problem: '=x', category: ['EVIL', 'CVS_53MCQ1'] }), Q()] });
  assert.deepStrictEqual(r, { result: 'success', mode: 'staged', pendingId: 'pend-00000001', queued: 2, requireImgCount: 1 });
  assert.strictEqual(snap(['Questions', 'Category']), before);
  assert.strictEqual(calls.ver + calls.catVer + calls.sort + calls.mark.length + calls.logs.length + calls.mirror.length, 0);
  // Drive
  assert.ok(env.folders['ROOT-FOLDER'].children.Pending_Exams, 'subfolder created under DRIVE_FOLDER_ID');
  assert.strictEqual(env.files.length, 1);
  const f = env.files[0];
  assert.strictEqual(f.name, 'pend-00000001.json'); assert.strictEqual(f.mime, 'text/plain');
  assert.strictEqual(env.folders['ROOT-FOLDER/Pending_Exams'].files[0], f);
  assert.deepStrictEqual(JSON.parse(f.content), [{ problem: ' =x', img: 'require_img', choices: 'a///b', answer: 'A', explain: 'E', category: [CID, 'CVS_53MCQ1'] },
    { problem: 'P', img: '', choices: 'a///b', answer: 'A', explain: 'E', category: [CID] }]);
  // Pending row
  const p = env.sheets.Pending_Exams.rows;
  assert.deepStrictEqual(Array.from(p[0]), ['PendingID', 'ClaimID', 'CategoryID', 'Email', 'SubmittedAt', 'QuestionCount', 'Status', 'ReviewedBy', 'ReviewedAt', 'PayloadFileId', 'Note', 'RequireImgCount']);
  assert.strictEqual(p.length, 2);
  assert.deepStrictEqual(Array.from(p[1]), ['pend-00000001', 'claim-00000001', CID, 'a@kku.ac.th', ISO0, 2, 'PENDING', '', '', 'file-1', '', 1]);
  // claim row
  assert.deepStrictEqual(Array.from(env.sheets.Exam_Claims.rows[1]), ['claim-00000001', CID, 'CVS', 54, DRIVE, 'a@kku.ac.th', 'SUBMITTED', ISO0, ISO0, 3, 26, 'pend-00000001']);
  assert.ok(!JSON.stringify(r).includes('kku.ac.th'));
  const rows = ctx.examPendingReadRows_(env.sheets.Pending_Exams);
  assert.deepStrictEqual(J(rows[0]), { row: 2, pendingId: 'pend-00000001', claimId: 'claim-00000001', categoryId: CID, email: 'a@kku.ac.th', submittedAt: ISO0, questionCount: 2, status: 'PENDING', reviewedBy: '', reviewedAt: '', payloadFileId: 'file-1', note: '', requireImgCount: 1 });
});
t('submit: second staged submission reuses Pending_Exams folder; email lowercased', () => {
  mkEnv({ claims: [claimRow('claim-00000001', CID, 'a@kku.ac.th', 'CLAIMED'), claimRow('claim-00000002', 'CVS_54MCQ2', 'b@kku.ac.th', 'CLAIMED')] });
  assert.strictEqual(submit({ email: 'A@KKU.ac.th' }).mode, 'staged');
  assert.strictEqual(submit({ email: 'b@kku.ac.th', claimId: 'claim-00000002' }).mode, 'staged');
  assert.strictEqual(Object.keys(env.folders['ROOT-FOLDER'].children).length, 1);
  assert.strictEqual(env.folders['ROOT-FOLDER/Pending_Exams'].files.length, 2);
  assert.strictEqual(env.sheets.Pending_Exams.rows.length, 3);
});
t('submit: Drive failure -> payload_write_failed, nothing written', () => {
  live(); ctx.DriveApp = { getFolderById: () => { throw new Error('Drive down'); } };
  const before = snap(['Exam_Claims']);
  assert.deepStrictEqual(submit(), { result: 'error', message: 'payload_write_failed' });
  assert.strictEqual(snap(['Exam_Claims']), before); assert.strictEqual(env.sheets.Pending_Exams, undefined);
});
t('submit: sheet write throws after Drive create -> file trashed, error rethrown, claim unchanged', () => {
  live(); const pre = mkSheet([ctx.EXAM_PENDING_HEADER_.slice()]); pre.appendRow = () => { throw new Error('Spreadsheet service timed out'); };
  env.sheets.Pending_Exams = pre;
  const before = snap(['Exam_Claims']);
  assert.throws(() => ctx.submitConvertedExamCore_(env.ss, { email: 'a@kku.ac.th', role: 'Student', displayName: 'Aa', claimId: 'claim-00000001', questions: [Q()], metadata: '', nowMs: T0 }), /timed out/);
  assert.strictEqual(env.files.length, 1); assert.strictEqual(env.files[0].trashed, true);
  assert.strictEqual(snap(['Exam_Claims']), before);
});

// ── submit: published (Admin + DEVELOPER, owner decision 2026-11-30) ──
t('submit DEVELOPER -> published: Category appended w/ prior AccordionGroup, source PDF set (empty), 7-wide rows, claim PUBLISHED, Pending APPROVED', () => {
  live(); env.cache.put('claim_batches_claim-00000001', '2');
  const r = submit({ role: 'DEVELOPER', questions: [Q({ problem: '=1', category: ['EVIL', 'CVS_53MCQ1', 'NOPE_1'] }), Q({ img: 'require_img' }), Q()] });
  assert.deepStrictEqual(r, { result: 'success', mode: 'published', pendingId: 'pend-00000001', added: 3, questionIds: [CID + '_1', CID + '_2', CID + '_3'], categoryCreated: true, requireImgCount: 1 });
  const crows = env.sheets.Category.rows, c = crows[crows.length - 1];
  assert.deepStrictEqual(Array.from(c), [CID, 'CVS', 'ACC_MCQ1', CID, DRIVE]); // real sheet pads col F; stub rows are ragged
  assert.strictEqual(crows.filter(x => x[0] === CID).length, 1);
  const q = env.sheets.Questions.rows;
  assert.strictEqual(q.length, 4);
  assert.deepStrictEqual(Array.from(q[1]), [CID + '_1', ' =1', '', 'a///b', 'A', 'E', '["' + CID + '","CVS_53MCQ1"]']); // unknown extra + client [0] dropped
  assert.deepStrictEqual(Array.from(q[2]), [CID + '_2', 'P', 'require_img', 'a///b', 'A', 'E', '["' + CID + '"]']);
  assert.ok(q.slice(1).every(x => x.length === 7));
  assert.strictEqual(calls.mirror.length, 1); assert.ok(calls.mirror[0].every(x => x.length === 7));
  assert.ok(calls.ver >= 2 && calls.catVer >= 1 && calls.sort === 1);
  assert.ok(calls.mark.filter(x => x === 'Category').length >= 2); // create + source pdf
  const lg = calls.logs.map(a => a[2] + '/' + a[3]);
  assert.ok(lg.includes('CATEGORY/ADD') && lg.includes('CATEGORY/SOURCE_PDF') && lg.includes('DATA/IMPORT') && lg.includes('QUESTION/IMPORT'), lg.join());
  assert.ok(calls.logs.every(a => a[0] === 'Aa' && a[1] === 'DEVELOPER'));
  assert.deepStrictEqual(Array.from(env.sheets.Pending_Exams.rows[1]), ['pend-00000001', 'claim-00000001', CID, 'a@kku.ac.th', ISO0, 3, 'APPROVED', 'a@kku.ac.th', ISO0, '', '', 1]);
  assert.deepStrictEqual(Array.from(env.sheets.Exam_Claims.rows[1]), ['claim-00000001', CID, 'CVS', 54, DRIVE, 'a@kku.ac.th', 'PUBLISHED', ISO0, ISO0, 2, 26, 'pend-00000001']);
  assert.strictEqual(env.files.length, 0); // no Drive payload for auto-publish
  assert.ok(!JSON.stringify(r).includes('kku.ac.th'));
});
t('submit Admin -> published too (owner decision); Student -> staged; other roles -> staged', () => {
  live(); assert.strictEqual(submit({ role: 'Admin' }).mode, 'published');
  live(); assert.strictEqual(submit({ role: 'Student' }).mode, 'staged');
  live(); assert.strictEqual(submit({ role: undefined }).mode, 'staged');
  live(); assert.strictEqual(submit({ role: 'admin' }).mode, 'staged');
});
t('publish: existing empty category (no PDF) gets source PDF; existing PDF never overwritten; no Category append', () => {
  mkEnv({ claims: [claimRow('claim-00000001', 'CVS_54MCQ2', 'a@kku.ac.th', 'CLAIMED', DRIVE)] });
  const r = submit({ role: 'DEVELOPER' });
  assert.strictEqual(r.categoryCreated, false);
  const rows = env.sheets.Category.rows;
  assert.strictEqual(rows.length, 4); assert.strictEqual(rows.find(x => x[0] === 'CVS_54MCQ2')[4], DRIVE2); // EMPTY_WITH_PDF: kept
  assert.ok(!calls.logs.some(a => a[3] === 'SOURCE_PDF')); assert.strictEqual(calls.sort, 0);
  assert.strictEqual(env.sheets.Questions.rows.length, 2);
  mkEnv({ cats: [cat('CVS_53MCQ1', 'CVS', '', 'ACC_MCQ1'), cat(CID, 'CVS', '', 'ACC_MCQ1')], claims: [claimRow('claim-00000001', CID, 'a@kku.ac.th', 'CLAIMED', DRIVE)] });
  assert.strictEqual(submit({ role: 'DEVELOPER' }).categoryCreated, false); // EMPTY_NO_PDF
  assert.strictEqual(env.sheets.Category.rows.find(x => x[0] === CID)[4], DRIVE); assert.strictEqual(env.sheets.Category.rows.length, 3);
  mkEnv({ claims: [claimRow('claim-00000001', CID, 'a@kku.ac.th', 'CLAIMED', '')] }); // no drive file on claim -> column stays empty
  submit({ role: 'DEVELOPER' }); const cr = env.sheets.Category.rows; assert.strictEqual(cr[cr.length - 1][4] || '', '');
  assert.ok(!calls.logs.some(a => a[3] === 'SOURCE_PDF'));
});
t('publish: ids continue from existing max in col A even when col G empty', () => {
  mkEnv({ qIds: [CID + '_5', CID + '_12'], claims: [claimRow('claim-00000001', CID, 'a@kku.ac.th', 'CLAIMED')] });
  assert.deepStrictEqual(submit({ role: 'DEVELOPER', questions: [Q(), Q()] }).questionIds, [CID + '_13', CID + '_14']);
});
t('publish: CategoryName = categoryId; AccordionGroup from prior batch row of same key (not other keys)', () => {
  mkEnv({ cats: [cat('CVS_53MCQ1', 'CVS', '', 'ACC_ONE'), cat('CVS_53MCQ2', 'CVS', '', 'ACC_TWO')], claims: [claimRow('claim-00000001', 'CVS_54MCQ2', 'a@kku.ac.th', 'CLAIMED')] });
  submit({ role: 'DEVELOPER' }); const cr = env.sheets.Category.rows;
  assert.deepStrictEqual(Array.from(cr[cr.length - 1]).slice(0, 4), ['CVS_54MCQ2', 'CVS', 'ACC_TWO', 'CVS_54MCQ2']);
});

// ── duplicate retry ──
t('duplicate retry: staged -> duplicate:true same pendingId, no 2nd row/file; published likewise; other email -> claim_invalid', () => {
  live();
  const a = submit(); assert.strictEqual(a.mode, 'staged');
  const dup = submit({ nowMs: T0 + 10 * MIN });
  assert.deepStrictEqual(dup, { result: 'success', mode: 'staged', pendingId: a.pendingId, duplicate: true });
  assert.strictEqual(env.sheets.Pending_Exams.rows.length, 2); assert.strictEqual(env.files.length, 1);
  assert.deepStrictEqual(submit({ email: 'z@kku.ac.th' }), { result: 'error', message: 'claim_invalid' });
  // retry even after TTL (status is SUBMITTED, not CLAIMED)
  assert.strictEqual(submit({ nowMs: T0 + 500 * MIN }).duplicate, true);
  live();
  const p = submit({ role: 'DEVELOPER' });
  const dp = submit({ role: 'DEVELOPER' });
  assert.deepStrictEqual(dp, { result: 'success', mode: 'published', pendingId: p.pendingId, duplicate: true });
  assert.strictEqual(env.sheets.Pending_Exams.rows.length, 2); assert.strictEqual(env.sheets.Questions.rows.length, 2);
  // SUBMITTED/PUBLISHED claim without PendingRef is not a duplicate
  mkEnv({ claims: [claimRow('claim-00000001', CID, 'a@kku.ac.th', 'SUBMITTED', '', '')] });
  assert.strictEqual(submit().message, 'claim_invalid');
});

// ── router wiring ──
const router = read('router-doPost.gs');
t('router: submitConvertedExam block before var adminActions, inside admin lock, verifyAnySession, rate limit, session_expired', () => {
  const iLock = router.indexOf('adminLock.tryLock(25000)'), iBlock = router.indexOf("if (action === 'submitConvertedExam') {"), iAdm = router.indexOf('var adminActions = [');
  assert.ok(iLock > -1 && iLock < iBlock && iBlock < iAdm);
  assert.strictEqual(router.split("if (action === 'submitConvertedExam')").length, 2);
  const block = router.slice(iBlock, router.indexOf("if (action === 'approvePendingExam' ||"));
  assert.ok(block.includes("checkActionRateLimit('rl_exsubmit_', data.sessionToken || 'anon', 20)") && block.includes("'rate_limited'"));
  assert.ok(block.includes('verifyAnySession(data.sessionToken)') && block.includes("'session_expired'"));
  assert.ok(block.includes('submitConvertedExamCore_(doc,') && !/data\.(email|userEmail)|userObj|LockService/.test(block));
  assert.ok(block.indexOf('rate_limited') < block.indexOf('verifyAnySession') && block.indexOf('verifyAnySession') < block.indexOf('submitConvertedExamCore_'));
  assert.ok(!/var adminActions = \[[^\]]*submitConvertedExam/.test(router));
  assert.ok(iBlock > router.indexOf("if (action === 'restoreImage') {"));
  // doPost var names: exs* only, none redeclared elsewhere
  const vars = block.match(/var (\w+)/g).map(x => x.slice(4));
  vars.forEach(v => { assert.ok(/^exs/.test(v), v); assert.strictEqual(router.split(new RegExp('var ' + v + '\\b')).length, 2, v); });
});
t('router: diff vs T4 base (96ee124) is only the added T6a/T6b blocks (adminImport/claimMissingExam/convertPdfBatch untouched)', () => {
  let base = null; try { base = require('child_process').execSync('git show 96ee124:router-doPost.gs', { cwd: root, encoding: 'utf8', maxBuffer: 1 << 26, stdio: ['ignore', 'pipe', 'ignore'] }).replace(/\r/g, ''); } catch (e) { /* base commit not in this checkout */ }
  if (base === null) return;
  const a = router.indexOf('    // listPendingExams —'), a2 = router.indexOf("    if (action === 'askAIExpert') {");
  const b = router.indexOf('      // submitConvertedExam —'), b2 = router.indexOf('      var adminActions = [');
  assert.ok(a > -1 && a < a2 && a2 < b && b < b2);
  assert.strictEqual(router.slice(0, a) + router.slice(a2, b) + router.slice(b2), base);
});

// ── T6b: list / approve / reject (Admin + DEVELOPER; Student forbidden) ──
const CID2 = 'CVS_54MCQ2';
const roleOk = r => J(ctx.examAutoPublishRole_(r));
t('reviewer role gate: Admin + DEVELOPER only', () => {
  assert.deepStrictEqual(['Admin', 'DEVELOPER', 'Student', undefined, 'admin', ''].map(roleOk), [true, true, false, false, false, false]);
});
// 2 staged submissions: CID (a@) newest-last, CID2 (b@)
const staged = () => {
  mkEnv({ claims: [claimRow('claim-00000001', CID, 'a@kku.ac.th', 'CLAIMED', DRIVE), claimRow('claim-00000002', CID2, 'b@kku.ac.th', 'CLAIMED')] });
  const a = submit({ questions: [Q({ img: 'require_img', problem: '=x' }), Q()] });
  const b = submit({ email: 'b@kku.ac.th', claimId: 'claim-00000002', nowMs: T0 + 5 * MIN, questions: [Q()] });
  return { a: a.pendingId, b: b.pendingId };
};
const list = o => J(ctx.listPendingExamsData_(env.ss, o || {}));
const act = (fn, o) => J(ctx[fn](env.ss, Object.assign({ email: 'rev@kku.ac.th', role: 'Admin', displayName: 'Rev', metadata: 'md', nowMs: T0 + 60 * MIN }, o)));
const REV_ISO = new Date(T0 + 60 * MIN).toISOString();
t('list: default PENDING, newest first, claim join, no questions unless pendingId+includeQuestions', () => {
  const s = staged(), r = list();
  assert.strictEqual(r.result, 'success'); assert.strictEqual(r.total, 2);
  assert.deepStrictEqual(r.items.map(x => x.pendingId), [s.b, s.a]);
  assert.deepStrictEqual(r.items[1], { pendingId: s.a, claimId: 'claim-00000001', categoryId: CID, subjectId: 'CVS', driveFileId: DRIVE, submittedBy: 'a@kku.ac.th', submittedAt: ISO0, questionCount: 2, requireImgCount: 1, status: 'PENDING', reviewedBy: '', reviewedAt: '', note: '' });
  assert.ok(r.items.every(x => !('questions' in x)));
  assert.ok(list({ includeQuestions: true }).items.every(x => !('questions' in x))); // no pendingId -> ignored
  const one = list({ pendingId: s.a, includeQuestions: true });
  assert.strictEqual(one.items.length, 1); assert.strictEqual(one.items[0].questions.length, 2);
  assert.strictEqual(one.items[0].questions[0].problem, ' =x'); assert.deepStrictEqual(one.items[0].questions[0].category, [CID]);
  assert.ok(!('questions' in list({ pendingId: s.a }).items[0]));
  assert.deepStrictEqual(list({ status: 'APPROVED' }), { result: 'success', items: [], total: 0 });
  assert.strictEqual(list({ status: 'bogus' }).message, 'bad_request');
});
t('list: payload gone / tampered -> payload_missing; no sheets -> empty', () => {
  const s = staged();
  env.files[0].trashed = true;
  assert.deepStrictEqual(list({ pendingId: s.a, includeQuestions: true }), { result: 'error', message: 'payload_missing' });
  env.files[0].trashed = false; env.files[0].content = '[{"problem":"","choices":"x"}]';
  assert.strictEqual(list({ pendingId: s.a, includeQuestions: true }).message, 'payload_missing');
  env.files[0].content = 'not json';
  assert.strictEqual(list({ pendingId: s.a, includeQuestions: true }).message, 'payload_missing');
  env.files[0].content = JSON.stringify([{ problem: '=evil', img: 'http://x', choices: 'a///b', answer: 'A', explain: '', category: ['ZZ', 'EXTRA'] }]); // re-sanitized on read
  const q = list({ pendingId: s.a, includeQuestions: true }).items[0].questions[0];
  assert.strictEqual(q.problem, ' =evil'); assert.strictEqual(q.img, ''); assert.deepStrictEqual(q.category, [CID, 'EXTRA']);
  mkEnv(); assert.deepStrictEqual(list(), { result: 'success', items: [], total: 0 });
});
t('list: status filter all/APPROVED/REJECTED; cap 200', () => {
  mkEnv();
  const sh = ctx.examPendingGetSheet_(env.ss, true);
  for (let i = 0; i < 205; i++) sh.appendRow(['p-' + String(i).padStart(8, '0'), 'c', 'X', 'e@x', new Date(T0 + i * MIN).toISOString(), 1, i % 5 === 0 ? 'APPROVED' : 'PENDING', '', '', '', '', 0]);
  const r = list(); assert.strictEqual(r.total, 164); assert.strictEqual(r.items.length, 164);
  const all = list({ status: 'all' }); assert.strictEqual(all.total, 205); assert.strictEqual(all.items.length, 200);
  assert.strictEqual(all.items[0].pendingId, 'p-00000204'); assert.strictEqual(list({ status: 'APPROVED' }).total, 41);
  assert.strictEqual(list({ status: 'REJECTED' }).total, 0);
});
t('approve: publish + Pending APPROVED/reviewer + claim PUBLISHED + file trashed; twice -> not_pending', () => {
  const s = staged();
  const r = act('approvePendingExamCore_', { pendingId: s.a });
  assert.deepStrictEqual(r, { result: 'success', mode: 'published', pendingId: s.a, added: 2, questionIds: [CID + '_1', CID + '_2'], categoryCreated: true });
  const q = env.sheets.Questions.rows;
  assert.strictEqual(q.length, 3); assert.deepStrictEqual(Array.from(q[1]), [CID + '_1', ' =x', 'require_img', 'a///b', 'A', 'E', '["' + CID + '"]']);
  assert.strictEqual(env.sheets.Category.rows.filter(x => x[0] === CID).length, 1);
  assert.strictEqual(env.sheets.Category.rows.find(x => x[0] === CID)[4], DRIVE);
  const p = env.sheets.Pending_Exams.rows.find(x => x[0] === s.a);
  assert.deepStrictEqual(Array.from(p).slice(6, 9), ['APPROVED', 'rev@kku.ac.th', REV_ISO]);
  assert.strictEqual(env.sheets.Exam_Claims.rows[1][6], 'PUBLISHED'); assert.strictEqual(env.sheets.Exam_Claims.rows[1][11], s.a);
  assert.strictEqual(env.files[0].trashed, true); assert.strictEqual(env.files[1].trashed, false);
  assert.ok(calls.logs.every(a => a[0] === 'Rev' && a[1] === 'Admin'));
  assert.ok(!JSON.stringify(r).includes('kku.ac.th'));
  const before = snap(['Questions', 'Category', 'Pending_Exams', 'Exam_Claims']);
  assert.deepStrictEqual(act('approvePendingExamCore_', { pendingId: s.a }), { result: 'error', message: 'not_pending' });
  assert.strictEqual(snap(['Questions', 'Category', 'Pending_Exams', 'Exam_Claims']), before);
  assert.strictEqual(list({ status: 'APPROVED' }).items[0].reviewedBy, 'rev@kku.ac.th');
});
t('approve: bad id / unknown id / payload gone -> errors, row stays PENDING', () => {
  const s = staged();
  [undefined, 5, '', 'x', 'bad id!!!!'].forEach(id => assert.strictEqual(act('approvePendingExamCore_', { pendingId: id }).message, 'bad_request', String(id)));
  assert.strictEqual(act('approvePendingExamCore_', { pendingId: 'nope-00000000' }).message, 'not_found');
  env.files[0].trashed = true;
  assert.strictEqual(act('approvePendingExamCore_', { pendingId: s.a }).message, 'payload_missing');
  assert.strictEqual(env.sheets.Pending_Exams.rows.find(x => x[0] === s.a)[6], 'PENDING'); assert.strictEqual(env.sheets.Questions.rows.length, 1);
});
t('approve: category got questions meanwhile -> already_has_questions, row stays PENDING, file kept; unknown_category likewise', () => {
  const s = staged();
  env.sheets.Questions.appendRow(['other_1', 'p', '', 'a///b', 'A', '', '["' + CID + '"]']);
  const before = snap(['Questions', 'Category', 'Pending_Exams', 'Exam_Claims']);
  assert.deepStrictEqual(act('approvePendingExamCore_', { pendingId: s.a }), { result: 'error', message: 'already_has_questions' });
  assert.strictEqual(snap(['Questions', 'Category', 'Pending_Exams', 'Exam_Claims']), before); assert.strictEqual(env.files[0].trashed, false);
  env.sheets.Questions.rows.pop();
  const cr = env.sheets.Category.rows; cr.splice(cr.findIndex(x => x[0] === 'CVS_53MCQ1'), 1); // prior batch gone -> detector no longer lists
  assert.strictEqual(act('approvePendingExamCore_', { pendingId: s.a }).message, 'unknown_category');
  assert.strictEqual(env.sheets.Pending_Exams.rows.find(x => x[0] === s.a)[6], 'PENDING');
});
t('reject: REJECTED + note<=500 + claim REJECTED + file trashed, no Category/Questions change; twice -> not_pending; category re-claimable', () => {
  const s = staged(); const before = snap(['Questions', 'Category']);
  const r = act('rejectPendingExamCore_', { pendingId: s.a, note: '=' + 'n'.repeat(600) });
  assert.deepStrictEqual(r, { result: 'success', pendingId: s.a });
  assert.strictEqual(snap(['Questions', 'Category']), before); assert.strictEqual(calls.ver + calls.mirror.length + calls.logs.length, 0);
  const p = env.sheets.Pending_Exams.rows.find(x => x[0] === s.a);
  assert.deepStrictEqual(Array.from(p).slice(6, 9), ['REJECTED', 'rev@kku.ac.th', REV_ISO]);
  assert.strictEqual(p[10].length, 501); assert.strictEqual(p[10][0], ' '); // 500 chars + formula-safe prefix
  assert.strictEqual(env.sheets.Exam_Claims.rows[1][6], 'REJECTED'); assert.strictEqual(env.files[0].trashed, true); assert.strictEqual(env.files[1].trashed, false);
  assert.strictEqual(act('rejectPendingExamCore_', { pendingId: s.a }).message, 'not_pending');
  assert.strictEqual(act('approvePendingExamCore_', { pendingId: s.a }).message, 'not_pending');
  assert.strictEqual(act('rejectPendingExamCore_', { pendingId: 'nope-00000000' }).message, 'not_found');
  assert.strictEqual(act('rejectPendingExamCore_', { pendingId: s.b, note: 5 }).message, 'bad_request');
  assert.strictEqual(env.sheets.Pending_Exams.rows.find(x => x[0] === s.b)[6], 'PENDING');
  assert.strictEqual(act('rejectPendingExamCore_', { pendingId: s.b }).result, 'success'); assert.strictEqual(env.sheets.Pending_Exams.rows.find(x => x[0] === s.b)[10], '');
  // category re-claimable by someone else
  const cat = env.sheets.Category.rows, st = env.sheets.Structure.rows;
  const re = J(ctx.claimMissingExamCore_(env.ss, { email: 'c@kku.ac.th', role: 'Student', categoryId: CID, driveFileId: '', pageCount: 5, catRows: cat.map(x => x.slice()), structRows: st.map(x => x.slice()), nowMs: T0 + 90 * MIN }));
  assert.strictEqual(re.result, 'success', JSON.stringify(re));
});
t('router T6b: listPendingExams lock-free outside developerActions array, before askAIExpert; Student forbidden; approve/reject in admin lock before adminActions', () => {
  assert.ok(!/var developerActions = \[[^\]]*listPendingExams/.test(router));
  assert.ok(!/var adminActions = \[[^\]]*(approvePendingExam|rejectPendingExam)/.test(router));
  const iDev = router.indexOf('var developerActions'), iL = router.indexOf("if (action === 'listPendingExams') {"), iAsk = router.indexOf("if (action === 'askAIExpert') {");
  assert.ok(iDev > -1 && iDev < iL && iL < iAsk && router.split("if (action === 'listPendingExams')").length === 2);
  assert.ok(router.indexOf("return setModelRpd(data.model") < iL); // after the setModelRpd fallthrough return
  const lb = router.slice(iL, iAsk);
  assert.ok(lb.includes('verifyAnySession(data.sessionToken)') && lb.includes("'session_expired'") && lb.includes("'forbidden'") && lb.includes('examAutoPublishRole_(exlU.role)'));
  assert.ok(!/tryLock|LockService|token_expired/.test(lb));
  assert.ok(lb.indexOf('session_expired') < lb.indexOf('forbidden') && lb.indexOf('forbidden') < lb.indexOf('listPendingExamsData_'));
  const iLock = router.indexOf('adminLock.tryLock(25000)'), iA = router.indexOf("if (action === 'approvePendingExam' ||"), iAdm = router.indexOf('var adminActions = [');
  assert.ok(iLock > -1 && iLock < iA && iA < iAdm && router.split("action === 'approvePendingExam'").length === 3);
  const ab = router.slice(iA, iAdm);
  assert.ok(ab.includes('verifyAnySession(data.sessionToken)') && ab.includes("'token_expired'") && ab.includes("'forbidden'") && ab.includes('examAutoPublishRole_(exaU.role)'));
  assert.ok(ab.indexOf('token_expired') < ab.indexOf('forbidden') && ab.indexOf('forbidden') < ab.indexOf('approvePendingExamCore_') && ab.indexOf('forbidden') < ab.indexOf('rejectPendingExamCore_'));
  assert.ok(!/data\.(email|userEmail)|userObj|LockService/.test(ab));
  const vars = ab.match(/var (\w+)/g).map(x => x.slice(4));
  vars.forEach(v => { assert.ok(/^exa/.test(v), v); assert.strictEqual(router.split(new RegExp('var ' + v + '\\b')).length, 2, v); });
  assert.ok(/var exlU\b/.test(router) && router.split(/var exlU\b/).length === 2);
});

console.log('exam-pending-harness: ' + n + ' cases, all assertions passed');
