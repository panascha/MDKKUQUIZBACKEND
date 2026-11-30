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
// CLAIMED ที่เกิน TTL (ไม่มี heartbeat) → อ่านเป็น EXPIRED ทันที (read-only, ไม่เขียนชีท — sweep จริงยังอยู่ใน claimMissingExamCore_)
function readExamClaims_(ss, nowMs) {
  var now = nowMs == null ? Date.now() : nowMs;
  return examClaimReadRows_(ss.getSheetByName(EXAM_CLAIMS_SHEET)).map(function (c) {
    return { categoryId: c.categoryId, driveFileId: c.driveFileId, email: c.email,
      status: c.status === 'CLAIMED' && !examClaimIsLive_(c, now) ? 'EXPIRED' : c.status };
  });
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

// ── Exam claims (task #202 / design T4) — จองข้อสอบก่อนแปลง (localized lock tier ที่ router) ──
// Exam_Claims: A ClaimID, B CategoryID, C SubjectID, D Batch, E DriveFileId, F Email, G Status, H CreatedAt, I UpdatedAt, J BatchesUsed, K BatchBudget, L PendingRef
// readExamClaims_ ใช้ examClaimReadRows_ (A-K) — ห้ามสลับลำดับคอลัมน์
var EXAM_CLAIMS_SHEET = 'Exam_Claims';
var EXAM_CLAIMS_HEADER_ = ['ClaimID', 'CategoryID', 'SubjectID', 'Batch', 'DriveFileId', 'Email', 'Status', 'CreatedAt', 'UpdatedAt', 'BatchesUsed', 'BatchBudget', 'PendingRef'];

function examClaimBangkokDay_(ms) { return new Date(ms + 7 * 3600000).toISOString().slice(0, 10); }

function examClaimBudget_(pages) { return Math.ceil(pages / EXAM_CLAIM_PAGES_PER_BATCH) + EXAM_CLAIM_BATCH_SLACK; }

function examClaimGetSheet_(ss, create) {
  var sh = ss.getSheetByName(EXAM_CLAIMS_SHEET);
  if (!sh) {
    if (!create) return null;
    sh = ss.insertSheet(EXAM_CLAIMS_SHEET);
    sh.appendRow(EXAM_CLAIMS_HEADER_);
    sh.getRange(1, 1, 1, EXAM_CLAIMS_HEADER_.length).setFontWeight('bold').setBackground('#f3f3f3');
  } else if (create && sh.getLastRow() === 0) {
    sh.appendRow(EXAM_CLAIMS_HEADER_);
    sh.getRange(1, 1, 1, EXAM_CLAIMS_HEADER_.length).setFontWeight('bold').setBackground('#f3f3f3');
  }
  return sh;
}

function examClaimMs_(v) { var ms = new Date(v).getTime(); return isNaN(ms) ? 0 : ms; }

function examClaimReadRows_(sh) {
  var out = [];
  if (!sh || sh.getLastRow() <= 1) return out;
  var v = sh.getDataRange().getValues();
  for (var i = 1; i < v.length; i++) {
    out.push({
      row: i + 1, claimId: String(v[i][0] || '').trim(), categoryId: String(v[i][1] || '').trim(), subjectId: String(v[i][2] || '').trim(),
      batch: v[i][3], driveFileId: String(v[i][4] || '').trim(), email: String(v[i][5] || '').trim().toLowerCase(), status: String(v[i][6] || '').trim(),
      createdAt: examClaimMs_(v[i][7]), updatedAt: examClaimMs_(v[i][8]),
      batchesUsed: parseInt(v[i][9], 10) || 0, batchBudget: parseInt(v[i][10], 10) || 0
    });
  }
  return out;
}

function examClaimLastActivityMs_(c) {
  var hb = parseInt(CacheService.getScriptCache().get('claim_hb_' + c.claimId) || '0', 10) || 0;
  return Math.max(c.updatedAt, c.createdAt, hb);
}

function examClaimIsLive_(c, nowMs) {
  return c.status === 'CLAIMED' && nowMs - examClaimLastActivityMs_(c) <= EXAM_CLAIM_TTL_MIN * 60000;
}

function examClaimCounter_(claimId) {
  return Math.max(parseInt(CacheService.getScriptCache().get('claim_batches_' + claimId) || '0', 10) || 0, 0);
}

// p = {email, role, categoryId, driveFileId, pageCount, catRows, structRows, nowMs}; email มาจาก session เท่านั้น, response ไม่มี email
function claimMissingExamCore_(ss, p) {
  var bad = { result: 'error', message: 'bad_request' };
  var categoryId = p.categoryId, driveFileId = p.driveFileId == null ? '' : p.driveFileId;
  if (typeof categoryId !== 'string' || !/^[A-Za-z0-9_-]{1,80}$/.test(categoryId)) return bad;
  if (typeof driveFileId !== 'string' || (driveFileId !== '' && !/^[A-Za-z0-9_-]{25,}$/.test(driveFileId))) return bad;
  if (typeof p.pageCount !== 'number' && !(typeof p.pageCount === 'string' && p.pageCount.trim() !== '')) return bad;
  var pages = Number(p.pageCount);
  if (!isFinite(pages) || Math.floor(pages) !== pages || pages < 1 || pages > EXAM_CLAIM_MAX_PAGES) return bad;
  var email = String(p.email || '').trim().toLowerCase();
  var nowMs = p.nowMs;

  var counts = readQuestionCategoryCounts_(ss);
  if (counts[categoryId] > 0) return { result: 'error', message: 'already_has_questions' };
  var det = detectMissingExams_(p.catRows, p.structRows, counts, [], { anchor: CURRENT_BATCH_ANCHOR });
  var item = null;
  if (det.status === 'success') {
    for (var i = 0; i < det.items.length; i++) { if (det.items[i].categoryId === categoryId) { item = det.items[i]; break; } }
  }
  if (!item) return { result: 'error', message: 'unknown_category' };

  var sh = examClaimGetSheet_(ss, true);
  var rows = examClaimReadRows_(sh);
  var nowIso = new Date(nowMs).toISOString();
  var r, used;
  for (r = 0; r < rows.length; r++) {
    if (rows[r].status === 'CLAIMED' && !examClaimIsLive_(rows[r], nowMs)) {
      used = Math.max(rows[r].batchesUsed, examClaimCounter_(rows[r].claimId));
      sh.getRange(rows[r].row, 7).setValue('EXPIRED');
      sh.getRange(rows[r].row, 9, 1, 2).setValues([[nowIso, used]]);
      rows[r].status = 'EXPIRED';
      rows[r].batchesUsed = used;
    }
  }
  for (r = 0; r < rows.length; r++) {
    if (rows[r].status === 'CLAIMED' && rows[r].categoryId === categoryId && rows[r].email === email && email &&
        (driveFileId === '' || driveFileId === rows[r].driveFileId)) {
      sh.getRange(rows[r].row, 9).setValue(nowIso);
      return { result: 'success', claimId: rows[r].claimId, batchBudget: rows[r].batchBudget, resumed: true };
    }
  }
  for (r = 0; r < rows.length; r++) {
    if (!EXAM_TRACKER_OPEN_CLAIM_[rows[r].status]) continue;
    if (rows[r].categoryId === categoryId) return { result: 'error', message: 'already_claimed' };
    if (driveFileId !== '' && rows[r].driveFileId === driveFileId) return { result: 'error', message: 'already_claimed', categoryId: rows[r].categoryId };
  }
  if (!requireRole_({ role: p.role }, 'DEVELOPER')) {
    var today = examClaimBangkokDay_(nowMs), todayN = 0;
    for (r = 0; r < rows.length; r++) {
      if (rows[r].email === email && rows[r].status !== 'CANCELLED' && rows[r].createdAt && examClaimBangkokDay_(rows[r].createdAt) === today) todayN++;
    }
    if (todayN >= EXAM_CLAIMS_PER_DAY) return { result: 'error', message: 'daily_cap' };
  }
  var budget = examClaimBudget_(pages), claimId = Utilities.getUuid();
  sh.appendRow([claimId, categoryId, item.subjectId, item.expectedBatch, driveFileId, email, 'CLAIMED', nowIso, nowIso, 0, budget, '']);
  return { result: 'success', claimId: claimId, batchBudget: budget, resumed: false };
}

// read-only; ใช้ใน convertPdfBatch (lock-free)
function examClaimGate_(ss, claimId, email, nowMs) {
  var no = { ok: false, message: 'claim_invalid' };
  if (!/^[A-Za-z0-9-]{8,64}$/.test(claimId) || !email) return no;
  var rows = examClaimReadRows_(examClaimGetSheet_(ss, false));
  for (var i = 0; i < rows.length; i++) {
    if (rows[i].claimId !== claimId) continue;
    return rows[i].email === email && examClaimIsLive_(rows[i], nowMs) ? { ok: true, claim: rows[i] } : no;
  }
  return no;
}

// counter + heartbeat อยู่ใน CacheService เท่านั้น (non-atomic โดยออกแบบ — tier ไม่มี lock)
function examClaimTakeBatch_(claim, nowMs) {
  var used = Math.max(examClaimCounter_(claim.claimId), claim.batchesUsed);
  if (used >= claim.batchBudget) return { ok: false, message: 'claim_budget_exhausted' };
  var cache = CacheService.getScriptCache();
  cache.put('claim_batches_' + claim.claimId, String(used + 1), 21600);
  cache.put('claim_hb_' + claim.claimId, String(nowMs), 21600);
  return { ok: true };
}
