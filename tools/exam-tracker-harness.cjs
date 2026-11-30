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

console.log('exam-tracker-harness: ' + n + ' cases, all assertions passed');
