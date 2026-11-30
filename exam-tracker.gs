// Missing-exam tracker (task #200 / design T2) — read-only detector: "ข้อสอบรุ่นปัจจุบันที่ยังไม่ถูกเพิ่ม"
// Scope v1 (owner Q2): Pre-clinic (Structure year 1-3) + Clinic rotations (year 4-6). NL ยังไม่ทำ — ID แบบ NL1_2024R1 ไม่ match regex จึงไม่เกิด item
// Pure detector รับข้อมูลดิบเป็น argument เพื่อให้ tools/exam-tracker-harness.cjs ทดสอบ offline ได้
// แถว Category: [0]=CategoryID [1]=SubjectRef [2]=AccordionGroup [3]=CategoryName [4]=Source_Exam_Drive_ID [5]=Source_Key_Drive_ID
// แถว Structure: [0]=ชั้นปีหลักสูตร 1-6 [1]=SubjectID [2]=SubjectName

var EXAM_TRACKER_TYPE_RE_ = /^(MCQ|FMT|QUIZ|LAB|OSCE|MEQ|SAQ|SPOT|MOCK|ROT)/i;
var EXAM_TRACKER_NOT_EXAM_RE_ = /BY AI|EXTRACTED|MODULE|_Modified/i;
var EXAM_TRACKER_OPEN_CLAIM_ = { CLAIMED: true, SUBMITTED: true };

// แกะ CategoryID ของข้อสอบ → {batch, key, rest, categoryId, driveId}; null = ไม่ใช่ข้อสอบรุ่น 2 หลัก (xx / NL / topic / junk ถูกข้าม)
// key = ส่วนหลังเลขรุ่น (ตัด "_" นำหน้า, uppercase) เช่น MCQ1, MCQFIN_ROTA — rotation จึงเป็นส่วนของ key (ต่างจาก getPriorYearAuditData)
function parseExamCategory_(subjectRef, row) {
  var categoryId = String(row[0] || '').trim();
  var prefix = subjectRef + '_';
  if (!categoryId || categoryId.indexOf(prefix) !== 0) return null;
  if (EXAM_TRACKER_NOT_EXAM_RE_.test(String(row[2] || '') + ' ' + String(row[3] || '') + ' ' + categoryId)) return null;
  var rest = categoryId.slice(prefix.length);
  var m = /^(\d{2})(_?)([A-Za-z].*)$/.exec(rest);
  if (!m || !EXAM_TRACKER_TYPE_RE_.test(m[3])) return null;
  return {
    batch: parseInt(m[1], 10),
    key: m[3].toUpperCase(),
    rest: rest,
    categoryId: categoryId,
    driveId: String(row[4] || '').trim()
  };
}

function padBatch_(n) { return (n < 10 ? '0' : '') + n; }

// qCatCounts = {categoryId: จำนวนข้อ}; claims = [{categoryId, driveFileId, email, status}]
// opts = {anchor:number, scope:['preclinic','clinic'] (default ทั้งคู่; ค่าอื่นเช่น 'nl' ถูกเมิน), email:string}
function detectMissingExams_(catRows, structRows, qCatCounts, claims, opts) {
  opts = opts || {};
  qCatCounts = qCatCounts || {};
  claims = claims || [];
  var anchor = parseInt(opts.anchor, 10);
  if (!(anchor > 0)) return { status: 'error', message: 'invalid_anchor' };
  var scope = Array.isArray(opts.scope) && opts.scope.length ? opts.scope : ['preclinic', 'clinic'];
  var email = String(opts.email || '').trim().toLowerCase();

  var subj = {}; // sid -> {year, name}
  for (var s = 1; s < (structRows || []).length; s++) {
    var sid = String(structRows[s][1] || '').trim();
    var yr = parseInt(structRows[s][0], 10);
    if (sid && yr >= 1 && yr <= 6 && !subj[sid]) subj[sid] = { year: yr, name: String(structRows[s][2] || '').trim() };
  }

  var by = {}; // sid -> batch -> key -> [parsed]
  var inferred = 0;
  for (var i = 1; i < (catRows || []).length; i++) {
    var sref = String(catRows[i][1] || '').trim();
    if (!subj[sref]) continue;
    var p = parseExamCategory_(sref, catRows[i]);
    if (!p) continue;
    var bs = by[sref] = by[sref] || {};
    var ks = bs[p.batch] = bs[p.batch] || {};
    (ks[p.key] = ks[p.key] || []).push(p);
    inferred = Math.max(inferred, p.batch + subj[sref].year - 1);
  }

  var openClaims = {};
  claims.forEach(function (c) {
    if (c && EXAM_TRACKER_OPEN_CLAIM_[c.status] && c.categoryId && !openClaims[c.categoryId]) openClaims[c.categoryId] = c;
  });

  var items = [];
  Object.keys(by).sort().forEach(function (sid) {
    var info = subj[sid];
    var kind = info.year <= 3 ? 'preclinic' : 'clinic';
    if (scope.indexOf(kind) === -1) return;
    var expected = anchor - (info.year - 1);
    if (expected < 1) return;
    var priorKeys = by[sid][expected - 1];
    if (!priorKeys) return; // ไม่มีรุ่นก่อน = ไม่มีฐานเทียบ ไม่ใช่ "ขาดทั้งหมด"
    var cur = by[sid][expected] || {};
    Object.keys(priorKeys).sort().forEach(function (key) {
      var pr = priorKeys[key][0];
      var list = cur[key];
      var item = { subjectId: sid, subjectName: info.name || sid, curriculumYear: info.year, scope: kind, expectedBatch: expected, group: key };
      if (list) {
        var has = list.some(function (x) { return (qCatCounts[x.categoryId] || 0) > 0; });
        if (has) return;
        var pick = list[0];
        for (var j = 0; j < list.length; j++) if (list[j].driveId) { pick = list[j]; break; }
        item.categoryId = pick.categoryId;
        item.sourceExamDriveId = pick.driveId;
        item.state = pick.driveId ? 'EMPTY_WITH_PDF' : 'EMPTY_NO_PDF';
      } else {
        item.categoryId = sid + '_' + padBatch_(expected) + pr.rest.slice(2); // รูปเดียวกับ ID รุ่นก่อน แค่เปลี่ยนเลขรุ่น
        item.sourceExamDriveId = '';
        item.state = 'MISSING_CATEGORY';
      }
      var c = openClaims[item.categoryId];
      item.claim = c ? { status: c.status, mine: !!email && String(c.email || '').trim().toLowerCase() === email } : null;
      items.push(item);
    });
  });

  var warning = null;
  if (inferred && anchor < inferred) warning = 'anchor_behind';
  else if (inferred && anchor - inferred > 1) warning = 'anchor_far_ahead';
  var summary = { total: items.length, missingCategory: 0, emptyWithPdf: 0, emptyNoPdf: 0 };
  items.forEach(function (it) {
    if (it.state === 'MISSING_CATEGORY') summary.missingCategory++;
    else if (it.state === 'EMPTY_WITH_PDF') summary.emptyWithPdf++;
    else summary.emptyNoPdf++;
  });
  return { status: 'success', anchor: { batch: anchor, source: 'config', inferred: inferred || null, warning: warning }, items: items, summary: summary };
}

// นับจำนวนข้อต่อ CategoryID จาก Questions คอลัมน์ G อย่างเดียว (ไม่โหลดทั้งชีท) — รูปเซลล์: JSON array / pseudo-JSON / string เดี่ยว / ว่าง / พัง (ข้าม)
function countQuestionsByCategory_(colGValues) {
  var counts = {};
  for (var r = 0; r < colGValues.length; r++) {
    var raw = String(colGValues[r][0] == null ? '' : colGValues[r][0]).trim();
    if (!raw) continue;
    var cats;
    try { cats = raw.indexOf('[') > -1 ? parseCatJson_(raw) : [raw]; } catch (e) { continue; }
    if (!Array.isArray(cats)) continue;
    var seen = {};
    for (var k = 0; k < cats.length; k++) {
      if (typeof cats[k] !== 'string') continue;
      var id = cats[k].trim();
      if (!id || seen[id]) continue;
      seen[id] = true;
      counts[id] = (counts[id] || 0) + 1;
    }
  }
  return counts;
}

function readQuestionCategoryCounts_(ss) {
  var sh = ss.getSheetByName('Questions');
  var last = sh ? sh.getLastRow() : 0;
  if (last <= 1) return {};
  return countQuestionsByCategory_(sh.getRange(2, 7, last - 1, 1).getValues());
}

// ชีท Exam_Claims ยังไม่ถูกสร้าง (T4) → []. คอลัมน์ตาม design 2.1: B=CategoryID E=DriveFileId F=Email G=Status
function readExamClaims_(ss) {
  var sh = ss.getSheetByName('Exam_Claims');
  if (!sh || sh.getLastRow() <= 1) return [];
  var rows = sh.getDataRange().getValues();
  var out = [];
  for (var i = 1; i < rows.length; i++) {
    out.push({ categoryId: String(rows[i][1] || '').trim(), driveFileId: String(rows[i][4] || '').trim(), email: String(rows[i][5] || '').trim(), status: String(rows[i][6] || '').trim() });
  }
  return out;
}

function parseMissingExamScope_(raw) {
  var all = ['preclinic', 'clinic'];
  var req = String(raw || '').split(',').map(function (x) { return x.trim().toLowerCase(); });
  var out = all.filter(function (x) { return req.indexOf(x) !== -1; });
  return out.length ? out : all;
}

// GET public (ไม่มี session → claim.mine เป็น false เสมอ, ไม่คืน email ใครเลย)
function getMissingExamsData(scopeRaw, startTime) {
  var ss = SpreadsheetApp.openById(SHEET_ID);
  var catRows = getCategorySheetDataCached(ss, startTime);
  var structRows = getStructureSheetDataCached(ss, startTime);
  if (startTime) assertNotTimedOut_(startTime, 'getMissingExamsData:before_counts');
  var result = detectMissingExams_(catRows, structRows, readQuestionCategoryCounts_(ss), readExamClaims_(ss),
    { anchor: CURRENT_BATCH_ANCHOR, scope: parseMissingExamScope_(scopeRaw) });
  result.serverTime = Date.now();
  return ContentService.createTextOutput(JSON.stringify(result)).setMimeType(ContentService.MimeType.JSON);
}

// TTL 5 นาที (claims เปลี่ยนโดยไม่ bump v) — key ผูก v + v_cat + scope + anchor
function getMissingExamsDataCached(scopeRaw, startTime) {
  var scope = parseMissingExamScope_(scopeRaw);
  var cacheKey = 'missing_exams_' + getVersionCached() + '_' + getCategoryVersionCached() + '_' + CURRENT_BATCH_ANCHOR + '_' + scope.join('-');
  var cachedStr = getLargeCache(cacheKey);
  if (cachedStr != null) return ContentService.createTextOutput(cachedStr).setMimeType(ContentService.MimeType.JSON);
  var response = getMissingExamsData(scope.join(','), startTime);
  putLargeCache(cacheKey, response.getContent(), 300);
  return response;
}
