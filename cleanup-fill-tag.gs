/**
 * ลบแท็ก [⚠️ เพิ่มเติมเพื่อความสมบูรณ์: ...] ที่ converter (DATABASE converter-core.js rule 9) ใส่ไว้
 * รันจาก Apps Script editor เท่านั้น: fillTagCleanupDryRun() ก่อน แล้วค่อย fillTagCleanupApply()
 *
 * นโยบาย (ผู้ใช้เลือก 2026-12-12): ลบเฉพาะแท็กที่เป็นแค่ "เติมตัวเลือกให้ครบ" ใน problem + choices
 * แท็กที่บันทึกการแก้เนื้อหาจริง (แก้คำผิด / เปลี่ยนตัวเลือก / แต่งโจทย์) ไม่ลบ — ลิสต์ใน report ให้ผู้ใช้ตัดสิน
 * จะลบ inner ไหนเพิ่ม ให้เติมลง FILL_TAG_STRIP_INNERS หลังอ่าน report
 */
var FILL_TAG_COLUMNS = ['problem', 'choices'];
// Apply ปลดล็อกด้วย Script Property FILL_TAG_APPLY_COLUMNS = "problem,choices" (ไม่ต้อง push รอบสอง)
var FILL_TAG_APPLY_PROP = 'FILL_TAG_APPLY_COLUMNS';
var FILL_TAG_STRIP_INNERS = [
  'เพิ่มตัวเลือกเพื่อให้ตัวเลือกครบ 5 ตัวเลือก',
  '',
  'เพิ่มตัวเลือกทางการแพทย์เนื่องจากต้นฉบับไม่สมบูรณ์',
  'ปรับตัวเลือกให้เป็นแบบปรนัย 5 ตัวเลือก',
  'ปรับปรุงตัวเลือกให้ครบ 5 ตัวเลือก',
  'สร้างตัวเลือกให้สมบูรณ์ตามเนื้อหาการเรียนการสอน',
  'เติมตัวเลือก E เป็นค่าว่างเนื่องจากต้นฉบับขาดหาย',
  'เติมตัวเลือก D และ E เป็นค่าว่างเนื่องจากต้นฉบับขาดหาย',
  'เติมตัวเลือก C, D, E เป็นค่าว่างเนื่องจากต้นฉบับขาดหาย',
  'เติมตัวเลือก B, C, D, E เป็นค่าว่างเนื่องจากต้นฉบับขาดหาย'
];
var FILL_TAG_APPLY_MAX_ROWS = 300;
var FILL_TAG_PHRASE = 'เพิ่มเติมเพื่อความสมบูรณ์';
var FILL_TAG_RE_ = /\s*\[⚠️?\s*เพิ่มเติมเพื่อความสมบูรณ์([^\]]*)\]/g;
var FILL_TAG_COL_ = { problem: 1, choices: 3, answer: 4, explain: 5 };
var FILL_TAG_LOG_LIMIT_ = 45000;

function fillTagCleanupDryRun() { return fillTagCleanup_(false); }
function fillTagCleanupApply() { return fillTagCleanup_(true); }

function fillTagNormInner_(inner) {
  return String(inner).replace(/^\s*:?\s*/, '').replace(/\s+/g, ' ').trim();
}

function fillTagIsPadding_(inner) {
  return FILL_TAG_STRIP_INNERS.indexOf(fillTagNormInner_(inner)) !== -1;
}

function fillTagCount_(s) {
  return String(s).split(FILL_TAG_PHRASE).length - 1;
}

/** { text, stripped: [inner], kept: [inner] } — text เปลี่ยนเฉพาะเมื่อมีแท็กถูกลบ */
function fillTagCleanText_(s) {
  var stripped = [], kept = [];
  var out = String(s).replace(FILL_TAG_RE_, function (m, inner) {
    if (fillTagIsPadding_(inner)) { stripped.push(fillTagNormInner_(inner)); return ''; }
    kept.push(fillTagNormInner_(inner));
    return m;
  });
  return { text: stripped.length ? out.trim() : String(s), stripped: stripped, kept: kept };
}

// setValue แปลง "5" เป็นตัวเลข และ "=..." เป็นสูตร — ค่าแบบนี้ห้ามเขียนกลับ
function fillTagWouldCoerce_(v) {
  return /^[=+\-]/.test(v) || (v.trim() !== '' && isFinite(Number(v)));
}

/**
 * row = แถวชีท Questions คอลัมน์ A..F
 * คืน { qid, changes: {col: {before, after}}, stripped, kept, holds, notes, leftover }
 * holds ไม่ว่าง = ไม่แก้ทั้งแถว
 */
function fillTagCleanRow_(row, columns) {
  var res = { qid: String(row[0] || '').trim(), changes: {}, stripped: [], kept: [], holds: [], notes: [], leftover: 0 };
  var answer = String(row[FILL_TAG_COL_.answer] == null ? '' : row[FILL_TAG_COL_.answer]);
  var after = {};

  columns.forEach(function (col) {
    var before = String(row[FILL_TAG_COL_[col]] == null ? '' : row[FILL_TAG_COL_[col]]);
    if (before.indexOf(FILL_TAG_PHRASE) === -1) return;
    var keptBefore = res.kept.length;
    var text;
    if (col === 'choices') {
      var segs = before.split('///');
      var out = segs.map(function (seg) {
        var c = fillTagCleanText_(seg);
        res.stripped = res.stripped.concat(c.stripped);
        res.kept = res.kept.concat(c.kept);
        if (c.stripped.length && c.text === '') res.holds.push('emptyChoice');
        if (c.stripped.length && seg.trim() === answer.trim()) res.holds.push('answerMatchesTaggedChoice');
        return c.text;
      });
      text = out.join('///');
    } else {
      var c = fillTagCleanText_(before);
      res.stripped = res.stripped.concat(c.stripped);
      res.kept = res.kept.concat(c.kept);
      if (c.stripped.length && c.text === '') res.holds.push('emptyAfterClean');
      text = c.text;
    }
    if (text !== before) {
      if (fillTagWouldCoerce_(text)) res.holds.push('coercion:' + col);
      after[col] = { before: before, after: text };
    }
    res.leftover += Math.max(0, fillTagCount_(text) - (res.kept.length - keptBefore));
  });

  if (fillTagCount_(answer)) res.notes.push('answerHasTag');
  var expl = String(row[FILL_TAG_COL_.explain] == null ? '' : row[FILL_TAG_COL_.explain]);
  if (fillTagCount_(expl)) res.notes.push('explainHasTag');
  if (!res.holds.length) res.changes = after;
  return res;
}

/** pure: สแกนทั้งชีท (ไม่มี header) → { results (เฉพาะแถวที่มี phrase), summary, keptByInner } */
function fillTagScan_(data, columns) {
  var results = [], keptByInner = {}, holdCounts = {}, noteCounts = {};
  var s = { rowsScanned: data.length, rowsWithPhrase: 0, rowsToChange: 0, rowsHeld: 0,
            cellsToChange: {}, pgExpectedDrop: {}, tagsStripped: 0, tagsKept: 0, leftoverUnclosed: 0 };
  for (var i = 0; i < data.length; i++) {
    var row = data[i];
    var hit = false;
    for (var k in FILL_TAG_COL_) if (fillTagCount_(row[FILL_TAG_COL_[k]] == null ? '' : row[FILL_TAG_COL_[k]])) { hit = true; break; }
    if (!hit) continue;
    var r = fillTagCleanRow_(row, columns);
    r.sheetRow = i + 2;
    s.rowsWithPhrase++;
    s.tagsStripped += r.stripped.length;
    s.tagsKept += r.kept.length;
    s.leftoverUnclosed += r.leftover;
    r.kept.forEach(function (inner) { keptByInner[inner] = (keptByInner[inner] || 0) + 1; });
    r.holds.forEach(function (h) { holdCounts[h] = (holdCounts[h] || 0) + 1; });
    r.notes.forEach(function (n) { noteCounts[n] = (noteCounts[n] || 0) + 1; });
    if (r.holds.length && r.stripped.length) s.rowsHeld++;
    var cols = Object.keys(r.changes);
    if (cols.length) {
      s.rowsToChange++;
      cols.forEach(function (c) {
        s.cellsToChange[c] = (s.cellsToChange[c] || 0) + 1;
        if (!fillTagCount_(r.changes[c].after)) s.pgExpectedDrop[c] = (s.pgExpectedDrop[c] || 0) + 1;
      });
    }
    results.push(r);
  }
  s.holds = holdCounts;
  s.notes = noteCounts;
  return { results: results, summary: s, keptByInner: keptByInner };
}

function fillTagPgCounts_() {
  if (!sbEnabled_()) return { error: 'supabase off' };
  var pat = encodeURIComponent('*' + FILL_TAG_PHRASE + '*');
  return {
    problem: sbCountNow_('v_questions?problem=ilike.' + pat),
    choices: sbCountNow_('v_questions?choices=ilike.' + pat)
  };
}

/** แบ่ง items เป็นก้อน JSON ไม่เกิน FILL_TAG_LOG_LIMIT_ ตัวอักษร */
function fillTagChunks_(items) {
  var chunks = [], cur = [], size = 2;
  items.forEach(function (it) {
    var len = JSON.stringify(it).length + 1;
    if (cur.length && size + len > FILL_TAG_LOG_LIMIT_) { chunks.push(cur); cur = []; size = 2; }
    cur.push(it); size += len;
  });
  if (cur.length) chunks.push(cur);
  return chunks;
}

/** เขียนเฉพาะเซลล์ที่เปลี่ยน — ต้องเรียกใต้ lock, data คืออ่านมาใต้ lock เดียวกัน */
function fillTagWrite_(sheet, todo, user) {
  var backup = todo.map(function (r) {
    var old = { qid: r.qid, sheetRow: r.sheetRow };
    for (var c in r.changes) old[c] = r.changes[c].before;
    return old;
  });
  fillTagChunks_(backup).forEach(function (chunk) {
    var s = JSON.stringify(chunk);
    writeAdminLog(user, 'DEVELOPER', 'DATA', 'AI_TAG_CLEANUP_BACKUP',
      chunk.map(function (o) { return o.qid; }).join(','),
      'Old values of ' + chunk.length + ' rows before fill-tag strip',
      s.length > 49000 ? s.substring(0, 49000) : s, '', '');
  });

  var written = [];
  for (var i = 0; i < todo.length; i++) {
    if (execBudgetExhausted_()) break;
    var r = todo[i];
    for (var c in r.changes) sheet.getRange(r.sheetRow, FILL_TAG_COL_[c] + 1).setValue(r.changes[c].after);
    written.push(r);
  }
  if (written.length) {
    writeAdminLog(user, 'DEVELOPER', 'QUESTION', 'AI_TAG_CLEANUP',
      written.map(function (r) { return r.qid; }).join(','),
      'Stripped fill tag from ' + written.length + ' questions (' + FILL_TAG_COLUMNS.join('+') + ')', '', '', '');
  }
  return written;
}

function fillTagReport_(payload) {
  var name = 'fill-tag-' + (payload.apply ? 'apply' : 'dryrun') + '-' +
    Utilities.formatDate(new Date(), 'Asia/Bangkok', 'yyyyMMdd-HHmmss') + '.json';
  var file = DriveApp.createFile(name, JSON.stringify(payload, null, 1), MimeType.PLAIN_TEXT);
  return file.getUrl();
}

function fillTagCleanup_(apply) {
  EXEC_START_MS = Date.now();
  if (apply && PropertiesService.getScriptProperties().getProperty(FILL_TAG_APPLY_PROP) !== FILL_TAG_COLUMNS.join(',')) {
    throw new Error('Apply locked: set Script Property ' + FILL_TAG_APPLY_PROP + ' = "' + FILL_TAG_COLUMNS.join(',') + '" after reviewing the dry-run');
  }
  var user = Session.getActiveUser().getEmail() || 'EDITOR';
  var sheet = SpreadsheetApp.openById(SHEET_ID).getSheetByName('Questions');
  var pgBefore = fillTagPgCounts_();
  var lock = null, scan, written = [];

  if (apply) {
    lock = LockService.getScriptLock();
    if (!lock.tryLock(25000)) throw new Error('Script lock busy, retry later');
  }
  try {
    var data = sheet.getRange(2, 1, sheet.getLastRow() - 1, 6).getValues();
    scan = fillTagScan_(data, FILL_TAG_COLUMNS);
    if (apply) {
      var todo = scan.results.filter(function (r) { return Object.keys(r.changes).length; })
        .slice(0, FILL_TAG_APPLY_MAX_ROWS);
      written = fillTagWrite_(sheet, todo, user);
      if (written.length) {
        updateVersion();
        var cats = sheet.getRange(2, 7, sheet.getLastRow() - 1, 1).getValues();
        sbMirrorQuestionSheetRows_(written.map(function (r) {
          var row = data[r.sheetRow - 2].slice(0, 6);
          for (var c in r.changes) row[FILL_TAG_COL_[c]] = r.changes[c].after;
          row.push(cats[r.sheetRow - 2][0]);
          return row;
        }));
      }
    }
  } finally {
    if (lock) lock.releaseLock();
  }
  if (apply) sbFlush_();

  var kept = Object.keys(scan.keptByInner).map(function (k) { return { inner: k, count: scan.keptByInner[k] }; })
    .sort(function (a, b) { return b.count - a.count; });
  var payload = {
    apply: apply, at: new Date().toISOString(), columns: FILL_TAG_COLUMNS, stripInners: FILL_TAG_STRIP_INNERS,
    summary: scan.summary, written: written.length,
    remainingToChange: scan.summary.rowsToChange - written.length,
    pgBefore: pgBefore, pgAfter: apply ? fillTagPgCounts_() : null,
    keptTags: kept,
    held: scan.results.filter(function (r) { return r.holds.length && r.stripped.length; })
      .map(function (r) { return { qid: r.qid, sheetRow: r.sheetRow, holds: r.holds }; }),
    keptRows: scan.results.filter(function (r) { return r.kept.length; })
      .map(function (r) { return { qid: r.qid, kept: r.kept }; }),
    changes: scan.results.filter(function (r) { return Object.keys(r.changes).length; })
      .map(function (r) { return { qid: r.qid, sheetRow: r.sheetRow, changes: r.changes, notes: r.notes }; })
  };
  var url = fillTagReport_(payload);
  console.log(JSON.stringify({ report: url, summary: scan.summary, written: written.length, pgBefore: pgBefore, pgAfter: payload.pgAfter }));
  return url;
}
