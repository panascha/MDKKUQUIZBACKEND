// Missing-exam tracker T6a (task #210, split from #204) — submitConvertedExam: ตรวจ/ทำความสะอาดข้อสอบที่แปลงแล้ว แล้ว "publish" ทันที (Admin/DEVELOPER) หรือ "stage" รอ review (Student)
// ผู้เรียก (router-doPost.gs submitConvertedExam) ถือ admin lock แล้ว; email/role มาจาก session เท่านั้น
// Pending_Exams: A PendingID, B ClaimID, C CategoryID, D Email, E SubmittedAt(ISO), F QuestionCount, G Status(PENDING/APPROVED/REJECTED),
//   H ReviewedBy, I ReviewedAt, J PayloadFileId, K Note, L RequireImgCount
// ทุกข้อที่เขียนลงชีทต้องผ่าน examSanitizeQuestions_ — server mint id เอง, ไม่รับ URL รูปจาก client

var EXAM_PENDING_SHEET = 'Pending_Exams';
var EXAM_PENDING_HEADER_ = ['PendingID', 'ClaimID', 'CategoryID', 'Email', 'SubmittedAt', 'QuestionCount', 'Status', 'ReviewedBy', 'ReviewedAt', 'PayloadFileId', 'Note', 'RequireImgCount'];

function examPendingGetSheet_(ss, create) {
  var sh = ss.getSheetByName(EXAM_PENDING_SHEET);
  if (!sh) {
    if (!create) return null;
    sh = ss.insertSheet(EXAM_PENDING_SHEET);
    sh.appendRow(EXAM_PENDING_HEADER_);
    sh.getRange(1, 1, 1, EXAM_PENDING_HEADER_.length).setFontWeight('bold').setBackground('#f3f3f3');
  } else if (create && sh.getLastRow() === 0) {
    sh.appendRow(EXAM_PENDING_HEADER_);
    sh.getRange(1, 1, 1, EXAM_PENDING_HEADER_.length).setFontWeight('bold').setBackground('#f3f3f3');
  }
  return sh;
}

function examPendingReadRows_(sh) {
  var out = [];
  if (!sh || sh.getLastRow() <= 1) return out;
  var v = sh.getDataRange().getValues();
  for (var i = 1; i < v.length; i++) {
    out.push({
      row: i + 1, pendingId: String(v[i][0] || '').trim(), claimId: String(v[i][1] || '').trim(), categoryId: String(v[i][2] || '').trim(),
      email: String(v[i][3] || '').trim().toLowerCase(), submittedAt: String(v[i][4] || ''), questionCount: parseInt(v[i][5], 10) || 0,
      status: String(v[i][6] || '').trim(), reviewedBy: String(v[i][7] || ''), reviewedAt: String(v[i][8] || ''),
      payloadFileId: String(v[i][9] || '').trim(), note: String(v[i][10] || ''), requireImgCount: parseInt(v[i][11], 10) || 0
    });
  }
  return out;
}

// Sheets แปลง string ที่ขึ้นต้น = + - @ เป็นสูตรตอน setValues → เติมช่องว่างนำหน้า (idempotent)
function examSafeCell_(s) {
  s = String(s);
  return /^[=+\-@]/.test(s) ? ' ' + s : s;
}

// raw = questions จาก client; คืน {ok:true, questions, requireImgCount} | {ok:false, message}
// เลือกเฉพาะฟิลด์ที่รู้จัก (id จาก client ถูกทิ้ง), category[0] = categoryId เสมอ, img รับแค่ '' / 'require_img'
function examSanitizeQuestions_(raw, categoryId) {
  if (!Array.isArray(raw)) return { ok: false, message: 'bad_request' };
  if (raw.length === 0) return { ok: false, message: 'no_questions' };
  if (raw.length > EXAM_SUBMIT_MAX_QUESTIONS) return { ok: false, message: 'too_many_questions' };
  var bad = { ok: false, message: 'bad_request' };
  var out = [], requireImg = 0;
  for (var i = 0; i < raw.length; i++) {
    var q = raw[i];
    if (!q || typeof q !== 'object' || Array.isArray(q)) return bad;
    if (typeof q.problem !== 'string' || q.problem.trim() === '' || q.problem.length > 20000) return bad;
    if (typeof q.choices !== 'string') return bad;
    var parts = q.choices.split('///');
    if (parts.length < 2 || parts.length > 8) return bad;
    for (var c = 0; c < parts.length; c++) if (parts[c].trim() === '') return bad;
    if (typeof q.answer !== 'string' || q.answer.trim() === '' || q.answer.length > 2000) return bad;
    if (typeof q.explain !== 'string' || q.explain.length > 20000) return bad;
    var img = q.img === 'require_img' ? 'require_img' : '';
    if (img) requireImg++;
    var cats = [categoryId], seen = {};
    seen[categoryId] = true;
    var rawCats = Array.isArray(q.category) ? q.category.slice(1) : [];
    for (var k = 0; k < rawCats.length && cats.length < 6; k++) {
      var x = rawCats[k];
      if (typeof x !== 'string') continue;
      x = x.trim();
      if (!x || x.indexOf('///') > -1 || x.indexOf('"') > -1 || seen[x]) continue;
      seen[x] = true;
      cats.push(x);
    }
    out.push({ problem: examSafeCell_(q.problem), img: img, choices: examSafeCell_(q.choices), answer: examSafeCell_(q.answer), explain: examSafeCell_(q.explain), category: cats });
  }
  return { ok: true, questions: out, requireImgCount: requireImg };
}

// id รูปแบบ <CategoryID>_<n> — max+1 จากคอลัมน์ A ของ Questions (อ่านคอลัมน์เดียว)
function examMintQuestionIds_(ss, categoryId, n) {
  var sh = ss.getSheetByName('Questions');
  var last = sh ? sh.getLastRow() : 0;
  var vals = last > 1 ? sh.getRange(2, 1, last - 1, 1).getValues() : [];
  var re = new RegExp('^' + categoryId.replace(/[.*+?^${}()|[\]\\]/g, '\\$&') + '_(\\d+)$');
  var max = 0;
  for (var i = 0; i < vals.length; i++) {
    var m = re.exec(String(vals[i][0]).trim());
    if (m) max = Math.max(max, parseInt(m[1], 10));
  }
  var ids = [];
  for (var j = 1; j <= n; j++) ids.push(categoryId + '_' + (max + j));
  return ids;
}

// แถว Category ของรุ่นก่อนหน้า (batch) กลุ่มเดียวกัน (key) — ใช้ยืม AccordionGroup
function examPriorCategoryRow_(catRows, subjectId, batch, key) {
  for (var i = 1; i < (catRows || []).length; i++) {
    if (String(catRows[i][1] || '').trim() !== subjectId) continue;
    var p = parseExamCategory_(subjectId, catRows[i]);
    if (p && p.batch === batch && p.key === key) return catRows[i];
  }
  return null;
}

// เขียน Exam_Claims: G Status, I UpdatedAt, J BatchesUsed, L PendingRef (claimRow = เลขแถวในชีท)
function examClaimSetStatus_(sh, claimRow, status, nowIso, pendingRef, batchesUsed) {
  sh.getRange(claimRow, 7).setValue(status);
  sh.getRange(claimRow, 9, 1, 2).setValues([[nowIso, batchesUsed]]);
  sh.getRange(claimRow, 12).setValue(pendingRef);
}

// ตรวจว่า category ยังว่างและ detector ยังรายงานอยู่ → {ok:true, item, catRows} | {ok:false, message}
function examResolveMissingItem_(doc, categoryId) {
  var counts = readQuestionCategoryCounts_(doc);
  if (counts[categoryId] > 0) return { ok: false, message: 'already_has_questions' };
  var catSheet = doc.getSheetByName('Category');
  var stSheet = doc.getSheetByName('Structure');
  var catRows = catSheet ? catSheet.getDataRange().getValues() : [];
  var structRows = stSheet ? stSheet.getDataRange().getValues() : [];
  var det = detectMissingExams_(catRows, structRows, counts, [], { anchor: CURRENT_BATCH_ANCHOR });
  if (det.status === 'success') {
    for (var i = 0; i < det.items.length; i++) {
      if (det.items[i].categoryId === categoryId) return { ok: true, item: det.items[i], catRows: catRows };
    }
  }
  return { ok: false, message: 'unknown_category' };
}

// ใช้ร่วมกับ approve (T6b) — questions ต้องผ่าน examSanitizeQuestions_ มาแล้ว; ctx = {user, userRole, metadata, nowMs}
// claim = แถวจาก examClaimReadRows_ (categoryId, driveFileId); caller ถือ admin lock
function publishExamQuestions_(doc, claim, questions, ctx) {
  var categoryId = claim.categoryId;
  var res = examResolveMissingItem_(doc, categoryId);
  if (!res.ok) return res;
  var item = res.item, catRows = res.catRows;
  var catSheet = doc.getSheetByName('Category');
  var created = false;

  if (item.state === 'MISSING_CATEGORY') {
    var prior = examPriorCategoryRow_(catRows, item.subjectId, item.expectedBatch - 1, item.group);
    if (!prior) return { ok: false, message: 'unknown_category' };
    catSheet.appendRow([categoryId, item.subjectId, prior[2], categoryId]);
    created = true;
    updateVersion(); updateCategoryVersion();
    sortCategorySheet(doc);
    sbMarkSheet_('Category');
    writeAdminLog(ctx.user, ctx.userRole, 'CATEGORY', 'ADD', categoryId, 'Created category for missing exam (submitConvertedExam)', '', { categoryId: categoryId, subjectId: item.subjectId }, ctx.metadata);
  }

  if (claim.driveFileId && !item.sourceExamDriveId) {
    var pdf = setCategorySourcePdfData(doc, [{ CategoryID: categoryId, exam: claim.driveFileId }]);
    if (pdf && pdf.result === 'success' && pdf.updated > 0) {
      updateVersion(); updateCategoryVersion();
      sbMarkSheet_('Category');
      writeAdminLog(ctx.user, ctx.userRole, 'CATEGORY', 'SOURCE_PDF', categoryId, 'Set source exam PDF (submitConvertedExam)', '', claim.driveFileId, ctx.metadata);
    }
  }

  var known = {};
  known[categoryId] = true;
  for (var i = 1; i < catRows.length; i++) known[String(catRows[i][0]).trim()] = true;
  var ids = examMintQuestionIds_(doc, categoryId, questions.length);
  var rows = [];
  for (var n = 0; n < questions.length; n++) {
    var q = questions[n], cats = [categoryId];
    for (var k = 1; k < q.category.length; k++) if (known[q.category[k]]) cats.push(q.category[k]);
    rows.push([ids[n], q.problem, q.img, q.choices, q.answer, q.explain, JSON.stringify(cats)]);
  }
  var imp = importQuestionRows_(doc.getSheetByName('Questions'), rows, ctx.user, ctx.userRole, ctx.metadata);
  return { ok: true, added: imp.added, questionIds: ids, categoryCreated: created };
}

// Admin + DEVELOPER (owner decision 2026-11-30) publish ทันที; Student ถูก stage
function examAutoPublishRole_(role) {
  var u = { role: role };
  return requireRole_(u, 'DEVELOPER') || requireRole_(u, 'Admin');
}

// p = {email, role, displayName, claimId, questions, metadata, nowMs}; response ไม่มี email
function submitConvertedExamCore_(doc, p) {
  var fail = function (m) { return { result: 'error', message: m }; };
  var email = String(p.email || '').trim().toLowerCase();
  var claimId = p.claimId;
  if (typeof claimId !== 'string' || !/^[A-Za-z0-9-]{8,64}$/.test(claimId) || !email) return fail('claim_invalid');
  var nowMs = p.nowMs, nowIso = new Date(nowMs).toISOString();

  var csh = examClaimGetSheet_(doc, false);
  var claim = null, rows = examClaimReadRows_(csh);
  for (var r = 0; r < rows.length; r++) if (rows[r].claimId === claimId) { claim = rows[r]; break; }
  if (!claim || claim.email !== email) return fail('claim_invalid');

  // retry หลังสำเร็จแล้ว: ก่อน gate (gate ต้องการ CLAIMED)
  if (claim.status === 'SUBMITTED' || claim.status === 'PUBLISHED') {
    var ref = String(csh.getRange(claim.row, 12).getValue() || '').trim();
    if (!ref) return fail('claim_invalid');
    return { result: 'success', mode: claim.status === 'PUBLISHED' ? 'published' : 'staged', pendingId: ref, duplicate: true };
  }
  if (!examClaimIsLive_(claim, nowMs)) return fail('claim_invalid');

  var san = examSanitizeQuestions_(p.questions, claim.categoryId);
  if (!san.ok) return fail(san.message);
  var qs = san.questions;
  var pendingId = Utilities.getUuid();
  var used = Math.max(claim.batchesUsed, examClaimCounter_(claimId));
  var ctx = { user: p.displayName || 'Unknown', userRole: p.role || 'Student', metadata: p.metadata || '', nowMs: nowMs };

  if (examAutoPublishRole_(p.role)) {
    var pub = publishExamQuestions_(doc, claim, qs, ctx);
    if (!pub.ok) return fail(pub.message);
    examPendingGetSheet_(doc, true).appendRow([pendingId, claimId, claim.categoryId, email, nowIso, qs.length, 'APPROVED', email, nowIso, '', '', san.requireImgCount]);
    examClaimSetStatus_(csh, claim.row, 'PUBLISHED', nowIso, pendingId, used);
    return { result: 'success', mode: 'published', pendingId: pendingId, added: pub.added, questionIds: pub.questionIds, categoryCreated: pub.categoryCreated, requireImgCount: san.requireImgCount };
  }

  var chk = examResolveMissingItem_(doc, claim.categoryId);
  if (!chk.ok) return fail(chk.message);
  var file = null;
  try {
    var folder = getOrCreateFolder(DriveApp.getFolderById(DRIVE_FOLDER_ID), EXAM_PENDING_SUBFOLDER);
    file = folder.createFile(pendingId + '.json', JSON.stringify(qs), MimeType.PLAIN_TEXT);
  } catch (e) {
    return fail('payload_write_failed');
  }
  try {
    examPendingGetSheet_(doc, true).appendRow([pendingId, claimId, claim.categoryId, email, nowIso, qs.length, 'PENDING', '', '', file.getId(), '', san.requireImgCount]);
    examClaimSetStatus_(csh, claim.row, 'SUBMITTED', nowIso, pendingId, used);
  } catch (e2) {
    try { file.setTrashed(true); } catch (e3) { /* best-effort */ }
    throw e2;
  }
  return { result: 'success', mode: 'staged', pendingId: pendingId, queued: qs.length, requireImgCount: san.requireImgCount };
}

// ── T6b (task #211): list / approve / reject — Admin + DEVELOPER (owner decision 2026-11-30, แทน DEVELOPER-only ใน spec) ──

// อ่าน payload ที่ staged ใน Drive แล้ว sanitize ซ้ำ → questions[] | null (ไม่มีไฟล์/ถูก trash/JSON พัง/ไม่ผ่าน sanitize)
function examLoadPayload_(row) {
  if (!row.payloadFileId) return null;
  try {
    var f = DriveApp.getFileById(row.payloadFileId);
    if (f.isTrashed()) return null;
    var san = examSanitizeQuestions_(JSON.parse(f.getBlob().getDataAsString()), row.categoryId);
    return san.ok ? san.questions : null;
  } catch (e) { return null; }
}

function examTrashPayload_(row) {
  try { if (row.payloadFileId) DriveApp.getFileById(row.payloadFileId).setTrashed(true); } catch (e) { /* best-effort */ }
}

// หา Pending row + claim ที่ผูกกัน; คืน {ok:false,message} | {ok:true, pending, csh, claim|null}
function examFindPending_(doc, pendingId, mustBePending) {
  if (typeof pendingId !== 'string' || !/^[A-Za-z0-9-]{8,64}$/.test(pendingId)) return { ok: false, message: 'bad_request' };
  var rows = examPendingReadRows_(examPendingGetSheet_(doc, false)), pending = null;
  for (var i = 0; i < rows.length; i++) if (rows[i].pendingId === pendingId) { pending = rows[i]; break; }
  if (!pending) return { ok: false, message: 'not_found' };
  if (mustBePending && pending.status !== 'PENDING') return { ok: false, message: 'not_pending' };
  var csh = examClaimGetSheet_(doc, false), claim = null, crows = examClaimReadRows_(csh);
  for (var c = 0; c < crows.length; c++) if (crows[c].claimId === pending.claimId) { claim = crows[c]; break; }
  return { ok: true, pending: pending, csh: csh, claim: claim };
}

// p = {status?, pendingId?, includeQuestions?}; lock-free; response มี email ของผู้ส่ง (submittedBy) → caller ต้องตรวจ role ก่อน
function listPendingExamsData_(ss, p) {
  var status = p.status == null ? 'PENDING' : p.status;
  if (['PENDING', 'APPROVED', 'REJECTED', 'all'].indexOf(status) < 0) return { result: 'error', message: 'bad_request' };
  var pid = typeof p.pendingId === 'string' && p.pendingId ? p.pendingId : '';
  var claims = {}, crows = examClaimReadRows_(examClaimGetSheet_(ss, false));
  for (var c = 0; c < crows.length; c++) claims[crows[c].claimId] = crows[c];
  var rows = examPendingReadRows_(examPendingGetSheet_(ss, false)).filter(function (r) {
    return (status === 'all' || r.status === status) && (!pid || r.pendingId === pid);
  });
  rows.sort(function (a, b) { return a.submittedAt < b.submittedAt ? 1 : a.submittedAt > b.submittedAt ? -1 : b.row - a.row; });
  var items = rows.slice(0, 200).map(function (r) {
    var cl = claims[r.claimId];
    return { pendingId: r.pendingId, claimId: r.claimId, categoryId: r.categoryId, subjectId: cl ? cl.subjectId : '', driveFileId: cl ? cl.driveFileId : '',
      submittedBy: cl ? cl.email : r.email, submittedAt: r.submittedAt, questionCount: r.questionCount, requireImgCount: r.requireImgCount,
      status: r.status, reviewedBy: r.reviewedBy, reviewedAt: r.reviewedAt, note: r.note };
  });
  if (p.includeQuestions === true && pid && items.length === 1) {
    var qs = examLoadPayload_(rows[0]);
    if (!qs) return { result: 'error', message: 'payload_missing' };
    items[0].questions = qs;
  }
  return { result: 'success', items: items, total: rows.length };
}

// p = {email, displayName, role, pendingId, metadata, nowMs}; caller ถือ admin lock + ตรวจ role แล้ว; publish พลาด → แถวยัง PENDING
function approvePendingExamCore_(doc, p) {
  var f = examFindPending_(doc, p.pendingId, true);
  if (!f.ok) return { result: 'error', message: f.message };
  var pending = f.pending, claim = f.claim || { categoryId: pending.categoryId, driveFileId: '' };
  var qs = examLoadPayload_(pending);
  if (!qs) return { result: 'error', message: 'payload_missing' };
  var nowIso = new Date(p.nowMs).toISOString();
  var pub = publishExamQuestions_(doc, claim, qs, { user: p.displayName || 'Unknown', userRole: p.role || 'Admin', metadata: p.metadata || '', nowMs: p.nowMs });
  if (!pub.ok) return { result: 'error', message: pub.message };
  examPendingGetSheet_(doc, false).getRange(pending.row, 7, 1, 3).setValues([['APPROVED', p.email, nowIso]]);
  if (f.claim) examClaimSetStatus_(f.csh, claim.row, 'PUBLISHED', nowIso, pending.pendingId, Math.max(claim.batchesUsed, examClaimCounter_(claim.claimId)));
  examTrashPayload_(pending);
  return { result: 'success', mode: 'published', pendingId: pending.pendingId, added: pub.added, questionIds: pub.questionIds, categoryCreated: pub.categoryCreated };
}

// p = {email, pendingId, note?, nowMs}; ไม่แตะ Category/Questions
function rejectPendingExamCore_(doc, p) {
  if (p.note != null && typeof p.note !== 'string') return { result: 'error', message: 'bad_request' };
  var f = examFindPending_(doc, p.pendingId, true);
  if (!f.ok) return { result: 'error', message: f.message };
  var pending = f.pending, nowIso = new Date(p.nowMs).toISOString();
  var psh = examPendingGetSheet_(doc, false);
  psh.getRange(pending.row, 7, 1, 3).setValues([['REJECTED', p.email, nowIso]]);
  psh.getRange(pending.row, 11).setValue(examSafeCell_(String(p.note || '').slice(0, 500)));
  if (f.claim) examClaimSetStatus_(f.csh, f.claim.row, 'REJECTED', nowIso, pending.pendingId, Math.max(f.claim.batchesUsed, examClaimCounter_(f.claim.claimId)));
  examTrashPayload_(pending);
  return { result: 'success', pendingId: pending.pendingId };
}
