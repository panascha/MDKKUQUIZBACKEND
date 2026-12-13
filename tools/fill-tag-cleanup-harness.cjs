// Fill-tag cleanup harness: real cleanup-fill-tag.gs in a vm with stubbed GAS services.
// Usage: node tools/fill-tag-cleanup-harness.cjs   (backup scan skipped if the outer repo backup is missing)
'use strict';
const fs = require('fs');
const path = require('path');
const vm = require('vm');

const BACKEND = path.join(__dirname, '..');
const SRC = fs.readFileSync(path.join(BACKEND, 'cleanup-fill-tag.gs'), 'utf8');
const FIXTURE = require('./fill-tag-classify-fixture.json');
const BACKUP = path.join(BACKEND, '..', 'tools', 'audit', 'backup', 'questions_backup.json');
const CANON = '[⚠️ เพิ่มเติมเพื่อความสมบูรณ์: เพิ่มตัวเลือกเพื่อให้ตัวเลือกครบ 5 ตัวเลือก]';
const EDIT = '[⚠️ เพิ่มเติมเพื่อความสมบูรณ์: แก้ไขเลขข้อจาก 59 เป็น 56 ตามลำดับที่ถูกต้อง]';

let pass = 0, fail = 0;
function check(ok, msg) { if (ok) pass++; else { fail++; console.log('FAIL', msg); } }

function makeWorld(rows, opts = {}) {
  const W = { rows: rows.map(r => r.slice()), events: [], logs: [], mirrored: null, setCalls: 0, locked: false };
  const sheet = {
    getLastRow: () => W.rows.length + 1,
    getRange(r, c, nr = 1, nc = 1) {
      return {
        getValues: () => W.rows.slice(r - 2, r - 2 + nr).map(row => row.slice(c - 1, c - 1 + nc)),
        setValue(v) { W.setCalls++; W.events.push('set'); W.rows[r - 2][c - 1] = v; },
      };
    },
  };
  const ctx = {
    console: { log: () => {}, error: () => {} },
    SHEET_ID: 'S', EXEC_START_MS: 0,
    PropertiesService: { getScriptProperties: () => ({ getProperty: k => (k === 'FILL_TAG_APPLY_COLUMNS' ? W.armed : null) }) },
    SpreadsheetApp: { openById: () => ({ getSheetByName: () => sheet }) },
    LockService: { getScriptLock: () => ({
      tryLock: () => { if (opts.lockBusy) return false; W.locked = true; W.events.push('lock'); return true; },
      releaseLock: () => { W.locked = false; W.events.push('unlock'); } }) },
    Session: { getActiveUser: () => ({ getEmail: () => 'dev@kkumail.com' }) },
    DriveApp: { createFile: (name, body) => { W.report = JSON.parse(body); return { getUrl: () => 'drive://' + name }; } },
    MimeType: { PLAIN_TEXT: 'text/plain' },
    Utilities: { formatDate: () => 'TS' },
    writeAdminLog: (u, role, group, type, target, details, oldV) => { W.logs.push({ group, type, target, oldV }); W.events.push('log:' + type); },
    updateVersion: () => W.events.push('version'),
    sbEnabled_: () => true,
    sbCountNow_: () => 7,
    sbMirrorQuestionSheetRows_: rs => { W.mirrored = rs; W.events.push('mirror'); },
    sbFlush_: () => W.events.push(W.locked ? 'flush-under-lock' : 'flush'),
    execBudgetExhausted_: () => !!opts.budgetAfter && W.setCalls >= opts.budgetAfter,
  };
  vm.createContext(ctx);
  vm.runInContext(SRC, ctx);
  W.ctx = ctx;
  return W;
}

const row = (id, problem, choices = 'A///B', answer = 'A', explain = '', cat = '["C1"]') => [id, problem, '', choices, answer, explain, cat];

// classifier parity with tools/audit/sanitize_boilerplate_tags.py classify_inner
{
  const g = makeWorld([]).ctx;
  const missed = FIXTURE.filter(x => x.isPadding && !g.fillTagIsPadding_(x.inner));
  check(missed.length === 0, 'JS strips everything Python calls padding; missed: ' + JSON.stringify(missed.slice(0, 3)));
  const extra = FIXTURE.filter(x => !x.isPadding && g.fillTagIsPadding_(x.inner)).length;
  check(extra === g.FILL_TAG_STRIP_INNERS.length - 1, 'each explicit extra inner occurs in the backup (' + extra + ')');
}

// pure row cases
{
  const g = makeWorld([]).ctx;
  const C = ['problem', 'choices'];
  let r = g.fillTagCleanRow_(row('q1', 'Which drug? ' + CANON), C);
  check(r.changes.problem && r.changes.problem.after === 'Which drug?', 'trailing canonical tag stripped with its space');
  r = g.fillTagCleanRow_(row('q2', 'Stem\n' + CANON + '\nmore'), C);
  check(r.changes.problem.after === 'Stem\nmore', 'mid-text tag removed, following text kept');
  r = g.fillTagCleanRow_(row('q3', 'Stem ' + EDIT), C);
  check(!Object.keys(r.changes).length && r.kept.length === 1, 'edit-recording tag kept and listed');
  r = g.fillTagCleanRow_(row('q4', 'Stem', 'A///B ' + CANON + '///C', 'A'), C);
  check(r.changes.choices.after === 'A///B///C', 'tag cleaned inside one /// segment only');
  r = g.fillTagCleanRow_(row('q5', 'Stem', 'A///B ' + CANON, 'B ' + CANON), C);
  check(!Object.keys(r.changes).length && r.holds.includes('answerMatchesTaggedChoice'), 'answer equal to tagged choice holds the row');
  r = g.fillTagCleanRow_(row('q6', CANON), C);
  check(!Object.keys(r.changes).length && r.holds.includes('emptyAfterClean'), 'tag-only problem is held');
  r = g.fillTagCleanRow_(row('q7', '5 ' + CANON), C);
  check(!Object.keys(r.changes).length && r.holds.includes('coercion:problem'), 'numeric-looking result is held');
  r = g.fillTagCleanRow_(row('q8', 'Stem [⚠️ เพิ่มเติมเพื่อความสมบูรณ์: unclosed'), C);
  check(r.leftover === 1 && !Object.keys(r.changes).length, 'unclosed tag counted as leftover');
  r = g.fillTagCleanRow_(row('q11', 'Stem [⚠️ เพิ่มเติมเพื่อความสมบูรณ์]'), C);
  check(r.changes.problem && r.changes.problem.after === 'Stem', 'empty-body tag stripped');
  r = g.fillTagCleanRow_(row('q9', 'Stem', 'A///B', 'A', 'why ' + CANON), C);
  check(!Object.keys(r.changes).length && r.notes.includes('explainHasTag'), 'explain is out of scope but reported');
  r = g.fillTagCleanRow_(row('q10', 'Stem ' + CANON + ' tail ' + EDIT), C);
  check(r.changes.problem.after === 'Stem tail ' + EDIT, 'padding stripped while edit tag in same cell survives');
}

// full backup scan
if (fs.existsSync(BACKUP)) {
  const qs = JSON.parse(fs.readFileSync(BACKUP, 'utf8')).questions;
  const rows = qs.map(q => [q.questionId, q.problem, q.img, q.choices, q.answer, q.explain].map(v => v == null ? '' : (Array.isArray(v) ? v.join('///') : String(v))));
  const g = makeWorld([]).ctx;
  const scan = g.fillTagScan_(rows, ['problem', 'choices']);
  const s = scan.summary;
  console.log('backup scan', JSON.stringify(s));
  check(s.tagsStripped + s.tagsKept + s.leftoverUnclosed > 0, 'backup has tags to scan');
  let touchedOther = 0, canonLeft = 0, keptLost = 0;
  const cleaned = rows.map(r => r.slice());
  for (const res of scan.results) {
    for (const col of Object.keys(res.changes)) {
      if (!['problem', 'choices'].includes(col)) touchedOther++;
      const after = res.changes[col].after;
      if (after.includes(CANON)) canonLeft++;
      cleaned[res.sheetRow - 2][g.FILL_TAG_COL_[col]] = after;
    }
    const allAfter = ['problem', 'choices'].map(c => res.changes[c] ? res.changes[c].after : rows[res.sheetRow - 2][g.FILL_TAG_COL_[c]]).join('\n');
    if (allAfter.split('เพิ่มเติมเพื่อความสมบูรณ์').length - 1 < res.kept.length) keptLost++;
  }
  check(touchedOther === 0, 'only problem/choices cells change');
  check(canonLeft === 0, 'no canonical tag survives in a changed cell');
  check(keptLost === 0, 'every kept tag is still in the cleaned text');
  const again = g.fillTagScan_(cleaned, ['problem', 'choices']).summary;
  check(again.rowsToChange === 0, 'second scan over cleaned data changes nothing (idempotent)');
}

// apply path
{
  const rows = [];
  for (let i = 0; i < 305; i++) rows.push(row('Q' + i, 'Stem ' + i + ' ' + CANON));
  rows.push(row('QE', 'Stem ' + EDIT));
  rows.push(row('QN', 'plain'));

  let W = makeWorld(rows);
  let threw = false;
  try { W.ctx.fillTagCleanup_(true); } catch (e) { threw = /Apply locked/.test(e.message); }
  check(threw && W.setCalls === 0, 'Apply refuses until the Script Property is set');

  W = makeWorld(rows);
  W.ctx.fillTagCleanup_(false);
  check(W.setCalls === 0 && W.logs.length === 0 && W.report.summary.rowsToChange === 305, 'dry-run writes nothing, reports 305 rows');
  check(W.report.keptTags.length === 1 && W.report.keptTags[0].count === 1, 'dry-run lists the kept edit tag');

  W.armed = 'problem,choices';
  W.ctx.fillTagCleanup_(true);
  check(W.setCalls === 300, 'apply writes at most 300 rows per run');
  check(W.rows[0][1] === 'Stem 0' && W.rows[305][1] === 'Stem ' + EDIT && W.rows[306][1] === 'plain', 'apply strips padding only');
  const firstSet = W.events.indexOf('set');
  const firstBackup = W.events.indexOf('log:AI_TAG_CLEANUP_BACKUP');
  check(firstBackup >= 0 && firstBackup < firstSet, 'backup log written before any cell');
  const qlog = W.logs.find(l => l.type === 'AI_TAG_CLEANUP');
  check(qlog && qlog.group === 'QUESTION' && qlog.target.split(',').length === 300, 'QUESTION log carries the 300 written qids');
  const backups = W.logs.filter(l => l.type === 'AI_TAG_CLEANUP_BACKUP');
  check(backups.every(l => l.oldV.length <= 49000) && backups.reduce((n, l) => n + JSON.parse(l.oldV).length, 0) === 300, 'backup chunks hold all 300 old values under the cell limit');
  check(JSON.parse(backups[0].oldV)[0].problem === 'Stem 0 ' + CANON, 'backup keeps the original text');
  check(W.mirrored.length === 300 && W.mirrored[0].length === 7 && W.mirrored[0][1] === 'Stem 0' && W.mirrored[0][6] === '["C1"]', 'mirror rows carry new text and column G');
  check(W.events.indexOf('version') > firstSet && W.events.includes('flush') && !W.events.includes('flush-under-lock'), 'version bumped after writes, flush after unlock');

  const before = W.setCalls;
  W.ctx.fillTagCleanup_(true);
  check(W.setCalls - before === 5, 'rerun finishes the remaining 5 rows');
  const before2 = W.setCalls;
  W.ctx.fillTagCleanup_(true);
  check(W.setCalls === before2 && W.report.written === 0, 'third run is a no-op');

  W = makeWorld(rows, { lockBusy: true });
  W.armed = 'problem,choices';
  threw = false;
  try { W.ctx.fillTagCleanup_(true); } catch (e) { threw = /lock busy/.test(e.message); }
  check(threw && W.setCalls === 0, 'busy lock writes nothing');

  W = makeWorld(rows, { budgetAfter: 10 });
  W.armed = 'problem,choices';
  W.ctx.fillTagCleanup_(true);
  const ql = W.logs.find(l => l.type === 'AI_TAG_CLEANUP');
  check(W.setCalls === 10 && ql.target.split(',').length === 10 && W.mirrored.length === 10, 'budget stop logs and mirrors only written rows');
}

console.log(`${pass} pass, ${fail} fail`);
process.exitCode = fail ? 1 : 0;
