/*
   =========================================
   supabase-mirror.gs — dual-write ไป Postgres แบบ best-effort (D14)
   แผน: Idea/active/supabase-migration-plan-v3.md §7 Phase 1, §9.11, §9.12
   =========================================

   ── หลักการที่ห้ามผิด ─────────────────────────────────────────────────────
   1. ชีทคือความจริง Postgres คือเงา. mirror พังไม่ว่ากรณีใด ต้องไม่ทำให้ handler พัง
      ⇒ sbFlush_() กลืน error ทุกชนิด แล้วบันทึก POSTGRES_MIRROR_FAIL ลง Logs
   2. ห้ามเรียก UrlFetchApp ใต้ LockService (D14). โครงจึงแยกเป็นสองจังหวะ:
        - ใน lock: จัดคิว + ถ่ายภาพชีท (getValues ครั้งเดียว = atomic)
        - นอก lock: ยิง HTTP
   3. ไม่มีคีย์ใน ScriptProperties = ทุกทางเข้าเป็น no-op เงียบๆ
      ⇒ ไฟล์นี้ deploy ได้ก่อนจะมีคีย์ โดยไม่เปลี่ยนพฤติกรรมอะไรเลยแม้แต่นิดเดียว

   ── ทำไมถ่ายภาพชีท "ใน lock" ถึงเป็นเรื่องคอขาดบาดตาย ────────────────────
   replace_*_all ลบทุกแถวที่ไม่ได้ส่งไป การ์ด §Q ของ 004 กันได้แค่ "array ว่าง"
   แต่ถ้าอ่านชีทตอน doPost อีกตัวกำลัง deleteRow อยู่ จะได้ snapshot ที่ขาดบางแถว
   ซึ่ง "ไม่ว่าง" จึงผ่านการ์ด แล้วแถวที่ขาดจะถูกลบจริงใน Postgres
   ⇒ อ่านใน lock เสมอ ยิงทีหลังได้ แต่ห้ามอ่านทีหลัง

   ── ตั้งค่าครั้งเดียว ────────────────────────────────────────────────────
   ScriptProperties: SUPABASE_URL = https://<ref>.supabase.co
                     SUPABASE_SERVICE_KEY = sb_secret_…  (ห้ามใช้ anon key)
   แล้วรัน setupSupabaseMirror() หนึ่งครั้งเพื่อสร้าง trigger ของ sweep + on-edit (onInstallableSheetEdit)
*/

var SB_RPC_PATH = '/rest/v1/rpc/';
// แถวต่อหนึ่ง POST — service_role รับ statement_timeout 8s จาก authenticator
// วัด 2026-11-28: 400 แถว = 2.2s / 18.5s (สะดุดเป็นพักๆ), 50 แถว = 0.25–0.66s
var SB_QUESTION_CHUNK = 50;
var SB_SWEEP_CURSOR_PROP = 'SB_SWEEP_CURSOR';
var SB_LOG_TAIL_ROWS = 2000;       // แถว Logs ท้ายสุดที่ sweep จะส่อง

// ชีท → RPC ที่ใช้แทนที่ทั้ง slice (004). ครอบคลุมทุก handler ที่แตะสามชีทนี้
// โดยไม่ต้อง map ฟิลด์รายตัวต่อ handler — ซึ่งเป็นจุดที่พลาดง่ายที่สุด
var SB_SLICE_RPC = {
  'Category':      'replace_categories_all',
  'Structure':     'replace_subjects_all',
  'Announcements': 'replace_announcements_all',
  'Votes':         'replace_votes_all',
  'Report':        'replace_reports_all'
};

// คิวต่อหนึ่ง execution — GAS ให้ global ใหม่ทุกครั้งที่รัน จึงไม่ต้องล้างเอง
var SB_QUEUE_ = [];
var SB_DIRTY_SHEETS_ = {};

// ────────────────────────────────────────────────────────────────────────────
// ชั้นล่าง
// ────────────────────────────────────────────────────────────────────────────

// อ่าน ScriptProperties ครั้งเดียวต่อ execution — sbEnabled_() ถูกเรียกที่ทุกทางเข้า
// รวมถึงในลูปของ bulkAddQuestionCategories ที่วิ่ง 100 รอบ
var SB_CFG_CACHED_;
function sbConfig_() {
  if (SB_CFG_CACHED_ === undefined) {
    // PropertiesService throw ต้องไม่หลุดไปถึงเส้นทางเขียนชีต — ถือว่า mirror ปิดสำหรับ execution นี้
    try {
      var props = PropertiesService.getScriptProperties();
      var url = props.getProperty('SUPABASE_URL');
      var key = props.getProperty('SUPABASE_SERVICE_KEY');
      SB_CFG_CACHED_ = (url && key)
        ? { url: String(url).replace(/\/+$/, ''), key: String(key) }
        : null;
    } catch (e) {
      console.error('sbConfig_: ' + e.message);
      SB_CFG_CACHED_ = null;
    }
  }
  return SB_CFG_CACHED_;
}

function sbEnabled_() {
  return sbConfig_() !== null;
}

/** จัดคิวเรียก RPC หนึ่งครั้ง — ถูกเสมอที่จะเรียกใน lock เพราะไม่มี network */
function sbQueue_(fn, payload) {
  if (!sbEnabled_()) return;
  if (!payload) return;
  if (Array.isArray(payload) && payload.length === 0) return;   // §Q: อย่าส่ง array ว่างไปให้ RAISE เปล่าๆ
  SB_QUEUE_.push({ fn: fn, payload: payload });
}

/**
 * มาร์คว่าชีทนี้เปลี่ยนแล้ว — "ยังไม่อ่าน" ตรงนี้
 * เพราะ handler หลายตัวยังแก้ชีทต่ออีกหลังบรรทัดที่เรียก (เช่น addCategory → sortCategorySheet)
 * การอ่านจริงเกิดครั้งเดียวใน sbSnapshotDirtySheets_() ตอนท้ายสุดที่ยังถือ lock อยู่
 */
function sbMarkSheet_(sheetName) {
  if (!sbEnabled_()) return;
  if (!SB_SLICE_RPC[sheetName]) return;
  SB_DIRTY_SHEETS_[sheetName] = true;
}

/**
 * ★ ต้องเรียก "ก่อน releaseLock() เสมอ" ★
 * อ่านชีทที่ถูกมาร์คทั้งหมด ชีทละหนึ่ง getDataRange().getValues() แล้วจัดคิวเป็น replace_*_all
 */
function sbSnapshotDirtySheets_() {
  if (!sbEnabled_()) return;
  var names = Object.keys(SB_DIRTY_SHEETS_);
  if (!names.length) return;
  try {
    var ss = SpreadsheetApp.openById(SHEET_ID);
    for (var i = 0; i < names.length; i++) {
      var rows = getSheetDataJSON(names[i], ss);   // header-keyed + Date→ISO อยู่แล้ว (§9.7)
      if (!rows || !rows.length) continue;          // ชีทว่าง = อ่านพลาด ⇒ ไม่ส่ง ปล่อยให้ sweep เก็บ
      sbQueue_(SB_SLICE_RPC[names[i]], rows);
    }
  } catch (e) {
    console.error('sbSnapshotDirtySheets_: ' + e.message);
  }
  SB_DIRTY_SHEETS_ = {};
}

/**
 * ★ ต้องเรียก "หลัง releaseLock() เสมอ" ★  (D14: ห้าม UrlFetchApp ใต้ lock)
 * กลืน error ทุกชนิด — ถ้า throw ออกไป ค่าที่ handler กำลังจะ return จะถูกแทนที่ด้วย exception
 */
function sbFlush_() {
  if (!SB_QUEUE_.length) return;
  var queue = SB_QUEUE_;
  SB_QUEUE_ = [];

  var cfg = sbConfig_();
  if (!cfg) return;

  var failures = [];
  for (var i = 0; i < queue.length; i++) {
    // งบเวลาหมด = ปล่อยให้ sweep รอบหน้าเก็บ ดีกว่าโดน GAS ตัดกลางคัน (config.gs §EXECUTION BUDGET)
    if (execBudgetExhausted_()) {
      failures.push(queue[i].fn + ': ข้ามเพราะงบเวลา execution ใกล้หมด');
      continue;
    }
    var chunks = sbChunk_(queue[i].fn, queue[i].payload);
    for (var k = 0; k < chunks.length; k++) {
      var err = sbCall_(cfg, queue[i].fn, chunks[k]);
      if (err) failures.push(queue[i].fn + ': ' + err);
    }
  }

  if (failures.length) {
    try {
      writeAdminLog('SYSTEM', 'MIRROR', 'SYSTEM', 'POSTGRES_MIRROR_FAIL',
                    '', failures.length + ' rpc call(s) failed', '',
                    failures.slice(0, 5).join(' | ').slice(0, 4000), '');
    } catch (e) { console.error('POSTGRES_MIRROR_FAIL log failed: ' + e.message); }
  }
}

/** แบ่ง payload คำถามเป็นก้อน — ชุดอื่นเล็กพอที่จะไปทั้งก้อน */
function sbChunk_(fn, payload) {
  if (fn !== 'upsert_questions_batch' || !Array.isArray(payload)) return [payload];
  if (payload.length <= SB_QUESTION_CHUNK) return [payload];
  var out = [];
  for (var i = 0; i < payload.length; i += SB_QUESTION_CHUNK) {
    out.push(payload.slice(i, i + SB_QUESTION_CHUNK));
  }
  return out;
}

/** ยิง RPC หนึ่งครั้ง — คืน null ถ้าสำเร็จ, คืนข้อความ error ถ้าไม่ */
function sbCall_(cfg, fn, payload) {
  try {
    // เส้นทาง inline คือ "แอดมินเพิ่งบันทึกของจริง" ⇒ ปั้นหมวดที่ยังไม่มีได้ตามค่าเริ่มต้น
    // ต่างจาก sweep ที่เล่นซ้ำย้อนหลังและต้องปิด autocreate (§9.11 ข้อ 5, ดู sbCallNow_)
    var body = (fn === 'soft_delete_questions')
      ? { p_ids: payload }
      : { p_rows: payload };

    var res = UrlFetchApp.fetch(cfg.url + SB_RPC_PATH + fn, {
      method: 'post',
      contentType: 'application/json',
      headers: {
        // ทั้งสองหัวข้อจำเป็น: apikey ไม่มี = PostgREST ปฏิเสธก่อนถึง Authorization (§9.9)
        'apikey': cfg.key,
        'Authorization': 'Bearer ' + cfg.key
      },
      payload: JSON.stringify(body),
      muteHttpExceptions: true
    });
    var code = res.getResponseCode();
    if (code >= 200 && code < 300) return null;
    return 'HTTP ' + code + ' ' + String(res.getContentText()).slice(0, 300);
  } catch (e) {
    return e.message;
  }
}

/** เรียก RPC ตรงๆ นอกคิว — ใช้ใน sweep ที่ต้องอ่านผลลัพธ์ */
function sbCallNow_(fn, body) {
  var cfg = sbConfig_();
  if (!cfg) return null;
  try {
    var res = UrlFetchApp.fetch(cfg.url + SB_RPC_PATH + fn, {
      method: 'post',
      contentType: 'application/json',
      headers: { 'apikey': cfg.key, 'Authorization': 'Bearer ' + cfg.key },
      payload: JSON.stringify(body || {}),
      muteHttpExceptions: true
    });
    if (res.getResponseCode() >= 300) {
      return { error: 'HTTP ' + res.getResponseCode() + ' ' + String(res.getContentText()).slice(0, 300) };
    }
    return JSON.parse(res.getContentText() || 'null');
  } catch (e) {
    return { error: e.message };
  }
}

// ────────────────────────────────────────────────────────────────────────────
// Phase 3 step 3 — write RPC (006) แบบ named-arg ผ่าน sbCallNow_
// เรียก "หลัง releaseLock() เสมอ" (D14) · ชีตคือ source of truth · ล้มเหลวแล้วแค่ log ไม่ throw
// ────────────────────────────────────────────────────────────────────────────

/** เรียก RPC ตรงๆ แล้วกลืนทุก error — คืนผลลัพธ์ (หรือ {error}) / null ถ้าไม่มีคีย์ */
function sbWriteNow_(fn, body) {
  if (!sbEnabled_()) return null;
  try {
    var res = sbCallNow_(fn, body);
    if (res && res.error) sbLogWriteFail_(fn, res.error);
    return res;
  } catch (e) {
    sbLogWriteFail_(fn, e.message);
    return { error: e.message };
  }
}

function sbLogWriteFail_(fn, msg) {
  try {
    writeAdminLog('SYSTEM', 'MIRROR', 'SYSTEM', 'POSTGRES_MIRROR_FAIL',
                  '', '1 rpc call(s) failed', '', (fn + ': ' + msg).slice(0, 4000), '');
  } catch (e) { console.error('POSTGRES_MIRROR_FAIL log failed: ' + e.message); }
}

/**
 * saveProgress — ts = rev ของชีต (server-assigned, เพิ่มขึ้นเสมอ) · guard monotonic อยู่ใน save_progress
 * stale ฝั่ง PG = ชีตกับ PG ไม่ตรงกัน → log เป็น POSTGRES_MIRROR_FAIL ด้วย
 * สำเร็จ → ตั้ง flag ของ sbBackfillProgress_ ให้ getProgress รอบถัดไปไม่ต้องยิง PG ซ้ำ
 */
// deviceId = slot ของ ProgressSlots (014: 5-arg save_progress) · ว่าง = แถว legacy (4-arg เดิม, ไม่ส่ง p_device_id)
function sbMirrorProgress_(email, subject, ts, state, deviceId) {
  if (!sbEnabled_()) return null;
  var body = { p_email: String(email), p_subject: String(subject), p_ts: Number(ts), p_state: state };
  if (deviceId) body.p_device_id = String(deviceId);
  var res = sbWriteNow_('save_progress', body);
  if (res && res.result === 'stale') sbLogWriteFail_('save_progress', 'stale ts ' + ts + ' (pg ' + res.cloudTimestamp + ')');
  if (res && !res.error && res.result === 'success') {
    try { CacheService.getScriptCache().put(sbProgressFlagKey_(email, subject, ts, deviceId), '1', 21600); } catch (e) {}
  }
  return res;
}

function sbProgressFlagKey_(email, subject, ts, deviceId) {
  var k = email + '|' + subject + '|' + ts + (deviceId ? '|' + deviceId : '');
  return 'sbpg_' + Utilities.base64EncodeWebSafe(Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, k));
}

/**
 * getProgress — backfill แถวจากชีตเข้า PG แบบ lazy ผ่าน save_progress (ห้ามใช้ upsert_progress_batch: ไม่มี guard)
 * flag ใน CacheService (6 ชม.) กันยิง PG ทุกครั้งที่อ่าน; ตั้งเมื่อ call สำเร็จเท่านั้น
 */
function sbBackfillProgress_(email, subject, ts, state) {
  if (!sbEnabled_()) return;
  try {
    var key = sbProgressFlagKey_(email, subject, ts);
    var cache = CacheService.getScriptCache();
    if (cache.get(key)) return;
    var res = sbMirrorProgress_(email, subject, ts, state);
    if (res && !res.error && res.result !== 'error') cache.put(key, '1', 21600);
  } catch (e) {
    console.error('sbBackfillProgress_: ' + e.message);
  }
}

/** postComment — คืน {id,timestamp} ของแถว PG หรือ null */
function sbMirrorDiscussionPost_(qid, email, nickname, tag, text) {
  if (!sbEnabled_()) return null;
  return sbWriteNow_('post_discussion_comment', {
    p_question_id: String(qid), p_email: String(email), p_nickname: String(nickname),
    p_tag: String(tag), p_content: String(text), p_tags: [], p_references: null
  });
}

/**
 * ชีตใช้ (qid, timestamp ISO) แต่ PG ใช้ uuid และ created_at ของ PG ≠ Timestamp ของชีต (คนละนาฬิกา)
 * ⇒ หา uuid จาก qid + email + content + created_at ในช่วง ±120 วินาทีของ timestamp ชีต
 * (โพสต์ซ้ำข้อความเดียวกันของคนเดียวกันใน 4 นาที = เลือกแถวที่ใกล้ที่สุด)
 */
function sbFindDiscussionId_(pg) {
  var cfg = sbConfig_();
  if (!cfg || !pg) return null;
  try {
    var t = new Date(pg.ts).getTime();
    if (isNaN(t)) return null;
    var url = cfg.url + '/rest/v1/discussions?select=id,created_at'
      + '&question_id=eq.' + encodeURIComponent(pg.qid)
      + '&user_email=eq.' + encodeURIComponent(pg.email)
      + '&content=eq.' + encodeURIComponent(pg.text)
      + '&deleted_at=is.null'
      + '&created_at=gte.' + encodeURIComponent(new Date(t - 120000).toISOString())
      + '&created_at=lte.' + encodeURIComponent(new Date(t + 120000).toISOString());
    var res = UrlFetchApp.fetch(url, {
      method: 'get',
      headers: { 'apikey': cfg.key, 'Authorization': 'Bearer ' + cfg.key },
      muteHttpExceptions: true
    });
    if (res.getResponseCode() >= 300) {
      sbLogWriteFail_('discussions lookup', 'HTTP ' + res.getResponseCode());
      return null;
    }
    var rows = JSON.parse(res.getContentText() || '[]');
    // กำกวม (>1 แถวตรงเงื่อนไข) = ไม่เดา: ข้อความซ้ำของคนเดียวกันใน 4 นาที ถ้าเลือกผิดจะลบ/ปักหมุดคอมเมนต์ผิดตัวใน PG
    if (rows.length > 1) {
      sbLogWriteFail_('discussions lookup', 'ambiguous ' + rows.length + ' rows for qid=' + pg.qid);
      return null;
    }
    return rows.length === 1 ? rows[0].id : null;
  } catch (e) {
    sbLogWriteFail_('discussions lookup', e.message);
    return null;
  }
}

/**
 * uuid ของคอมเมนต์ใน PG: ใช้ที่เก็บไว้ในชีต (pg.pgId) ก่อน
 * 'none' = ตอนโพสต์ mirror ล้มเหลว ⇒ PG ไม่มีแถวนี้ ห้ามเดา (heuristic อาจไปโดนคอมเมนต์ข้อความเดียวกันตัวอื่น)
 * ว่าง = แถวเก่าก่อนมีคอลัมน์ PgId ⇒ fallback heuristic
 */
function sbResolveDiscussionId_(pg) {
  if (!pg) return null;
  if (pg.pgId === 'none') return null;
  if (pg.pgId) return pg.pgId;
  return sbFindDiscussionId_(pg);
}

/** deleteComment — pg = {qid,email,text,ts,pgId} ของแถวชีตที่เพิ่งลบ */
function sbMirrorDiscussionDelete_(pg, requestorEmail, isAdmin) {
  if (!sbEnabled_()) return null;
  var id = sbResolveDiscussionId_(pg);
  if (!id) return null;
  return sbWriteNow_('soft_delete_discussion_comment', {
    p_id: id, p_requestor_email: String(requestorEmail || ''), p_is_admin: !!isAdmin
  });
}

/** setCommentStatus — gate admin อยู่ที่ router แล้ว (verifySessionToken/verifyAdmin เท่านั้น) */
function sbMirrorDiscussionStatus_(pg, newStatus) {
  if (!sbEnabled_()) return null;
  var id = sbResolveDiscussionId_(pg);
  if (!id) return null;
  return sbWriteNow_('set_discussion_comment_status', {
    p_id: id, p_status: String(newStatus), p_is_admin: true
  });
}

/** submitFeedback — append-only */
function sbMirrorFeedback_(type, description, email, clientId, context, images) {
  if (!sbEnabled_()) return null;
  return sbWriteNow_('submit_feedback', {
    p_type: type, p_description: description, p_email: email,
    p_client_id: clientId, p_context: context, p_images: images || []
  });
}

// ────────────────────────────────────────────────────────────────────────────
// ทางเข้าระดับ handler — ทุกตัวเป็น no-op เมื่อไม่มีคีย์
// ────────────────────────────────────────────────────────────────────────────

/**
 * คำถามหนึ่งข้อจาก editQuestion
 * ⚠️ ส่ง data.data.category (array ดิบ) ไม่ใช่ catToSave ที่ผ่าน JSON.stringify มาแล้ว —
 *    ตัวหลังทำงานได้ด้วยความบังเอิญของ path double-quote ใน parser §5.1 เท่านั้น
 *
 * splitRes = ค่าคืนจาก autoCreateSplitCategories (อาจเป็น undefined เมื่อมันคืนก่อนกำหนด)
 *   - finalCategories: ขั้นที่ 7 ของมันเขียนทับคอลัมน์ category "หลังจาก" handler เขียนไปแล้ว
 *     ⇒ ถ้ามีค่านี้ต้องใช้แทน q.category ไม่งั้น mirror ส่งรายการหมวดเก่าไป
 *   - sheetsChanged: มันเพิ่งเพิ่มแถวใน Category และ/หรือ Structure ⇒ ต้อง replace ทั้งสอง slice
 */
function sbMirrorQuestion_(q, splitRes) {
  if (!sbEnabled_() || !q || !q.id) return;
  sbQueue_('upsert_questions_batch', [{
    questionId: String(q.id),
    problem: q.problem,
    img: q.img,
    choices: q.choices,
    answer: q.answer,
    explain: q.explain,
    category: (splitRes && splitRes.finalCategories) || q.category
  }]);
  if (splitRes && splitRes.sheetsChanged) {
    sbMarkSheet_('Category');
    sbMarkSheet_('Structure');
  }
}

/** หลายข้อพร้อมกัน — [{questionId, category}] จาก bulkAddQuestionCategories */
function sbMirrorQuestionRows_(rows) {
  if (!sbEnabled_() || !rows || !rows.length) return;
  sbQueue_('upsert_questions_batch', rows);
}

/** adminImport: แถวดิบของชีท Questions → object ตามลำดับคอลัมน์ 0..6 (getQuestionsArray) */
function sbMirrorQuestionSheetRows_(sheetRows) {
  if (!sbEnabled_() || !sheetRows || !sheetRows.length) return;
  var out = [];
  for (var i = 0; i < sheetRows.length; i++) {
    var r = sheetRows[i];
    var qid = String(r[0] || '').trim();
    if (!qid) continue;
    out.push({
      questionId: qid,
      problem: r[1],
      img: r[2],
      choices: r[3],
      answer: r[4],
      explain: r[5],
      category: r[6]        // สตริง pseudo-JSON ก็ได้ — RPC parse ให้ตาม §5.1
    });
  }
  sbQueue_('upsert_questions_batch', out);
}

function sbMirrorQuestionDeleted_(questionId) {
  if (!sbEnabled_() || !questionId) return;
  sbQueue_('soft_delete_questions', [String(questionId)]);
}

/** หลายข้อพร้อมกัน — bulkDeleteQuestions (<=100 id, ยิง RPC เดียว) */
function sbMirrorQuestionsDeleted_(ids) {
  if (!sbEnabled_() || !ids || !ids.length) return;
  sbQueue_('soft_delete_questions', ids.map(String));
}

/** โหวตหนึ่งแถวที่ "เขียนค่าสุดท้ายแล้ว" — ไม่ใช่ delta (§9.11 หมายเหตุ upsert_votes_batch) */
function sbMirrorVoteRow_(row) {
  if (!sbEnabled_() || !row) return;
  sbQueue_('upsert_votes_batch', [row]);
}

function sbMirrorVoteDeleted_(questionId, category) {
  if (!sbEnabled_()) return;
  sbQueue_('delete_votes_batch', [{ QuestionID: String(questionId), SuggestedTopic: String(category) }]);
}

/** รายงานหนึ่งแถว — คีย์คือ Time (§9.11 ข้อ 7) ⇒ ไม่มี Time = ไม่ต้องส่ง */
function sbMirrorReportRow_(row) {
  if (!sbEnabled_() || !row || !row.Time) return;
  sbQueue_('upsert_reports_batch', [row]);
}

/** เรียกจาก writeAdminLog จุดเดียว ครอบคลุมทุก action ของแอดมินรวมถึง REPORT_AUTOFIX */
function sbMirrorLogRow_(row) {
  if (!sbEnabled_() || !row) return;
  sbQueue_('insert_logs_batch', [row]);
}

// ────────────────────────────────────────────────────────────────────────────
// SWEEP — คืนสภาพสิ่งที่ inline hook พลาด (D14) รันจาก trigger ทุก 10 นาที
//
// ทำไมต้องมีทั้งที่ inline hook ครบแล้ว:
//   - POST ที่ล้มเหลวไม่มีใคร retry
//   - processVotes()/processReports() รันนอก lock และแก้ชีทเอง ไม่มี hook (ตามเจตนา)
//   - deleteQuestion ลบแถวจริงในชีท ⇒ ไม่มีอะไรใน "สภาพปัจจุบัน" ที่บอกได้ว่ามันเคยมี
//     ต้องอ่านย้อนจาก feed ของ Logs เท่านั้น
// ────────────────────────────────────────────────────────────────────────────

function runSupabaseMirrorSweep() {
  if (!sbEnabled_()) return;

  var lock = LockService.getScriptLock();
  if (!lock.tryLock(25000)) return;    // ชนกับ doPost อยู่ — รอบหน้าค่อยว่ากัน

  var snapshot = null;
  var cursorMs = parseInt(PropertiesService.getScriptProperties().getProperty(SB_SWEEP_CURSOR_PROP)) || 0;
  try {
    snapshot = sbSweepRead_(cursorMs);   // อ่านทุกอย่างใน lock ครั้งเดียว
  } catch (e) {
    console.error('sweep read: ' + e.message);
  } finally {
    lock.releaseLock();
  }
  if (!snapshot) return;

  // ตั้งแต่บรรทัดนี้ไปคือนอก lock แล้ว ยิง HTTP ได้
  var failed = false;
  var errors = [];
  var noteErr = function (fn, res) {
    failed = true;
    errors.push(fn + ': ' + (res ? res.error : 'no response'));
  };

  // 0) คีย์ซ้ำ: ตรวจจาก snapshot ที่ถืออยู่แล้ว ไม่มีการอ่านชีทเพิ่ม และไม่แตะ failed
  //    (แถวซ้ำไม่ใช่ของค้างที่ sweep รอบหน้าจะเคลียร์ได้ ⇒ ห้ามใช้มันหยุด cursor)
  //    ครอบ try ไว้เพราะมันยืนขวางหน้าทางเขียนทั้งหมด: ถ้ามันโยน sweep จะตายก่อน
  //    ยิงอะไรสักอย่าง แล้ว mirror จะหยุดเงียบๆ — ของแถมต้องไม่ล้มของหลัก
  try { sbWarnDupSlices_(snapshot.slices); } catch (e) { console.error('dup scan: ' + e.message); }

  // 1) ลบก่อนเสมอ: ถ้า upsert วิ่งก่อนแล้ว delete ล้ม ข้อที่ลบแล้วจะโผล่กลับมาให้นักศึกษาเห็น
  if (snapshot.deletedQids.length) {
    var dRes = sbCallNow_('soft_delete_questions', { p_ids: snapshot.deletedQids });
    if (!dRes || dRes.error) noteErr('soft_delete_questions', dRes);
  }

  // 2) ข้อที่ถูกแก้/นำเข้า — p_autocreate=false: ชีทยังอ้างหมวดที่ deleteCategory เพิ่งลบไป
  //    ถ้าปั้นคืนจะได้หมวดผีกลับมาทุกรอบ sweep (§9.11 ข้อ 5) ลิงก์ที่ข้ามคืนมาใน skippedLinks
  for (var i = 0; i < snapshot.questionRows.length; i += SB_QUESTION_CHUNK) {
    if (execBudgetExhausted_()) { failed = true; errors.push('upsert_questions_batch: exec budget'); break; }
    var qRes = sbCallNow_('upsert_questions_batch', {
      p_rows: snapshot.questionRows.slice(i, i + SB_QUESTION_CHUNK),
      p_autocreate: false
    });
    if (!qRes || qRes.error) noteErr('upsert_questions_batch[' + i + ']', qRes);
  }

  // 3) slice เล็กทั้งห้า — แทนที่ทั้งก้อน ครอบคลุมทั้งการแก้และการลบในตัวเอง
  var slices = [
    ['replace_categories_all',    snapshot.slices.Category],
    ['replace_subjects_all',      snapshot.slices.Structure],
    ['replace_announcements_all', snapshot.slices.Announcements],
    ['replace_votes_all',         snapshot.slices.Votes],
    ['replace_reports_all',       snapshot.slices.Report]
  ];
  for (var s = 0; s < slices.length; s++) {
    var rows = slices[s][1];
    if (!rows || !rows.length) continue;        // ว่าง = อ่านพลาด ⇒ ไม่ส่ง (§Q จะ RAISE อยู่ดี)
    if (execBudgetExhausted_()) { failed = true; errors.push(slices[s][0] + ': exec budget'); break; }
    var sRes = sbCallNow_(slices[s][0], { p_rows: rows });
    if (!sRes || sRes.error) noteErr(slices[s][0], sRes);
  }

  // 4) log rows เอง
  if (snapshot.logRows.length) {
    var lRes = sbCallNow_('insert_logs_batch', { p_rows: snapshot.logRows });
    if (!lRes || lRes.error) noteErr('insert_logs_batch', lRes);
  }

  // 5) ★ cursor มาจาก "เวลาสูงสุดของแถว Logs ที่ประมวลผลจริง" ไม่ใช่ Date.now() ★
  //    นาฬิกาเครื่องที่เดินเร็วกว่า timestamp ในชีทจะทำให้รอบหน้าข้ามทุกแถวในช่วงต่างนั้น
  //    และล้มทั้งรอบ = ไม่ขยับ cursor เลย เพื่อให้รอบหน้าลองใหม่ทั้งหมด
  if (!failed && snapshot.maxLogMs > cursorMs) {
    PropertiesService.getScriptProperties()
      .setProperty(SB_SWEEP_CURSOR_PROP, String(snapshot.maxLogMs));
  }
  if (failed) {
    try {
      writeAdminLog('SYSTEM', 'MIRROR', 'SYSTEM', 'POSTGRES_MIRROR_FAIL', '',
                    'sweep รอบนี้ไม่ครบ — ไม่ขยับ cursor', '',
                    errors.slice(0, 5).join(' | ').slice(0, 4000), '');
    } catch (e) { console.error(e.message); }
  }
}

/** อ่านทุกอย่างที่ sweep ต้องใช้ ในครั้งเดียวขณะยังถือ lock อยู่ */
function sbSweepRead_(cursorMs) {
  var ss = SpreadsheetApp.openById(SHEET_ID);

  // --- Logs tail: หา qid ที่เปลี่ยนตั้งแต่ cursor + แถว log เองไปด้วย ---
  var deleted = {}, touched = {}, logRows = [], maxLogMs = cursorMs;
  var logSheet = ss.getSheetByName('Logs');
  if (logSheet) {
    var lastRow = logSheet.getLastRow();
    if (lastRow > 1) {
      var take = Math.min(SB_LOG_TAIL_ROWS, lastRow - 1);
      var logVals = logSheet.getRange(lastRow - take + 1, 1, take, 10).getValues();
      for (var i = 0; i < logVals.length; i++) {
        var r = logVals[i];
        var ts = (r[0] instanceof Date) ? r[0].getTime() : new Date(r[0]).getTime();
        if (!ts || ts <= cursorMs) continue;
        if (ts > maxLogMs) maxLogMs = ts;

        logRows.push({
          Timestamp: (r[0] instanceof Date) ? r[0].toISOString() : String(r[0]),
          User: String(r[1] || ''), Role: String(r[2] || ''),
          ActionGroup: String(r[3] || ''), ActionType: String(r[4] || ''),
          TargetID: String(r[5] || ''), Details: String(r[6] || ''),
          OldValue: String(r[7] || ''), NewValue: String(r[8] || ''),
          Metadata: String(r[9] || '')
        });

        if (String(r[3]) !== 'QUESTION') continue;
        // TargetID เป็น qid เดี่ยว หรือหลาย qid คั่นด้วย comma (bulk/import — ดู router-doPost)
        var ids = String(r[5] || '').split(',');
        for (var k = 0; k < ids.length; k++) {
          var qid = ids[k].trim();
          if (!qid) continue;
          if (String(r[4]) === 'DELETE') deleted[qid] = true;
          else touched[qid] = true;
        }
      }
    }
  }

  // แถวที่ถูกลบทีหลังชนะเสมอ — upsert ไม่เคยล้าง deleted_at อยู่แล้ว (§9.11 ข้อ 4)
  // แต่ยังต้องกันไม่ให้ส่ง qid เดียวกันไปทั้งสองทางในรอบเดียว
  for (var d in deleted) { if (touched[d]) delete touched[d]; }

  // --- อ่านค่าปัจจุบันของ qid ที่ถูกแตะ จากชีท Questions ---
  var questionRows = [];
  var touchedIds = Object.keys(touched);
  if (touchedIds.length) {
    var qSheet = ss.getSheetByName('Questions');
    if (qSheet && qSheet.getLastRow() > 1) {
      var qLast = qSheet.getLastRow();
      var want = {};
      for (var t = 0; t < touchedIds.length; t++) want[touchedIds[t]] = true;
      var pushQRow = function (id, rv) {
        questionRows.push({
          questionId: id, problem: rv[1], img: rv[2], choices: rv[3],
          answer: rv[4], explain: rv[5], category: rv[6]
        });
      };
      if (touchedIds.length > 50) {
        var qVals = qSheet.getRange(2, 1, qLast - 1, 7).getValues();
        for (var j = 0; j < qVals.length; j++) {
          var id = String(qVals[j][0] || '').trim();
          if (!id || !want[id]) continue;
          pushQRow(id, qVals[j]);
          delete want[id];
        }
      } else {
        // touched น้อย → อ่านแค่คอลัมน์ A แล้วดึงเฉพาะแถวที่ตรง แทนการอ่านทั้งชีท
        var idCol = qSheet.getRange(2, 1, qLast - 1, 1).getValues();
        var wantLeft = touchedIds.length;
        for (var j = 0; j < idCol.length && wantLeft > 0; j++) {
          var id = String(idCol[j][0] || '').trim();
          if (!id || !want[id]) continue;
          pushQRow(id, qSheet.getRange(j + 2, 1, 1, 7).getValues()[0]);
          delete want[id];
          wantLeft--;
        }
      }
      // qid ที่ log บอกว่าเปลี่ยนแต่หาไม่เจอในชีท = ถูกลบไปแล้วโดยไม่มี log DELETE (เช่นลบด้วยมือ)
      for (var missing in want) deleted[missing] = true;
    }
  }

  return {
    deletedQids: Object.keys(deleted),
    questionRows: questionRows,
    logRows: logRows,
    maxLogMs: maxLogMs,
    slices: {
      Category:      getSheetDataJSON('Category', ss),
      Structure:     getSheetDataJSON('Structure', ss),
      Announcements: getSheetDataJSON('Announcements', ss),
      Votes:         getSheetDataJSON('Votes', ss),
      Report:        getSheetDataJSON('Report', ss)
    }
  };
}

// ────────────────────────────────────────────────────────────────────────────
// แก้ชีทด้วยมือ → mirror ทันที (installable on-edit trigger)
//
// ทำไมต้องมี: การแก้ด้วยมือไม่ผ่าน doPost จึงไม่มี inline hook ตัวไหนทำงาน
//   - slice: ต้องรอ sweep 10 นาที
//   - Questions: sweep ไม่เห็นเลย เพราะมันหา qid ที่เปลี่ยนจาก Logs เท่านั้น และมือไม่เขียน Logs
// ต้องเป็น installable trigger — simple onEdit(e) เรียก UrlFetchApp ไม่ได้
// นี่คือทางเข้า "ตัวเดียว" ของ on-edit: มันเรียก onSheetEdit (bump version + split) เอง
// ห้ามติดตั้ง trigger ของ onSheetEdit แยกอีกตัว ไม่งั้นทุกการแก้จะทำงานซ้ำสองรอบ
//
// ไม่ครอบคลุม (ต้องพึ่ง checkSupabaseMirror): ลบ/แทรกแถว (เป็น onChange ไม่ใช่ onEdit)
// และการแก้ qid ในคอลัมน์ A ซึ่งทิ้งแถวเก่าค้างใน Postgres
// ────────────────────────────────────────────────────────────────────────────

function onInstallableSheetEdit(e) {
  if (!e || !e.range) return;

  var lock = LockService.getScriptLock();
  var locked = false;
  try { locked = lock.tryLock(25000); } catch (lockErr) { locked = false; }

  var questionRows = [];
  try {
    // 1) ของเดิม: bump version + split คอลัมน์ G — ทำเสมอ ไม่ว่าจะได้ lock หรือไม่
    var res = null;
    try { res = onSheetEdit(e); } catch (editErr) { console.error('onSheetEdit: ' + editErr.message); }

    if (sbEnabled_()) {
      var sheet = e.range.getSheet();
      var sheetName = sheet.getName();

      if (SB_SLICE_RPC[sheetName]) sbMarkSheet_(sheetName);

      if (sheetName === 'Questions' && e.range.getColumn() <= 7) {
        var startRow = Math.max(2, e.range.getRow());
        var endRow = e.range.getLastRow();
        if (endRow >= startRow) {
          // อ่าน "หลัง" split เสมอ — split เขียนทับคอลัมน์ G ด้วยรายการหมวดสุดท้าย
          var vals = sheet.getRange(startRow, 1, endRow - startRow + 1, 7).getValues();
          var qids = [];
          for (var i = 0; i < vals.length; i++) {
            var qid = String(vals[i][0] || '').trim();
            if (!qid) continue;
            qids.push(qid);
            questionRows.push({
              questionId: qid, problem: vals[i][1], img: vals[i][2], choices: vals[i][3],
              answer: vals[i][4], explain: vals[i][5], category: vals[i][6]
            });
          }
          if (qids.length) {
            // e.user มักเป็น undefined ใน installable trigger ⇒ ห้ามแตะ property ของมันตรงๆ
            var userEmail = (e.user && typeof e.user.getEmail === 'function' && e.user.getEmail()) || 'SHEET_MANUAL';
            // ActionGroup='QUESTION' + TargetID คั่น comma = รูปแบบที่ sbSweepRead_ อ่าน
            // ⇒ ถ้า POST ด้านล่างล้ม sweep รอบหน้าจะเก็บให้เอง
            writeAdminLog(userEmail, 'MANUAL', 'QUESTION', 'SHEET_EDIT', qids.join(','),
                          'แก้ชีท Questions ด้วยมือ ' + qids.length + ' ข้อ', '', '', '');
          }
          if (res && res.splitRan) {
            sbMarkSheet_('Category');
            sbMarkSheet_('Structure');
          }
        }
      }

      // ★ replace_*_all ลบทุกแถวที่ไม่ได้ส่งไป ⇒ ถ่ายภาพ slice ได้เฉพาะตอนถือ lock (ดูหัวไฟล์)
      //   ไม่ได้ lock = ทิ้งเครื่องหมายไป ปล่อยให้ sweep เก็บภายใน 10 นาที
      if (locked) sbSnapshotDirtySheets_();
      else SB_DIRTY_SHEETS_ = {};
    }
  } catch (err) {
    console.error('onInstallableSheetEdit: ' + err.message);
  } finally {
    if (locked) { try { lock.releaseLock(); } catch (relErr) {} }
  }

  // ตั้งแต่บรรทัดนี้ไปคือนอก lock แล้ว ยิง HTTP ได้ (D14)
  try {
    // p_autocreate=false เหมือน sweep: รหัสหมวดที่พิมพ์ด้วยมือมีโอกาสเป็นคำผิดสูง
    // ถ้าปล่อยให้ปั้นหมวดเองจะได้หมวดผีใน Postgres (§9.11 ข้อ 5)
    for (var c = 0; c < questionRows.length; c += SB_QUESTION_CHUNK) {
      if (execBudgetExhausted_()) break;
      var qRes = sbCallNow_('upsert_questions_batch', {
        p_rows: questionRows.slice(c, c + SB_QUESTION_CHUNK),
        p_autocreate: false
      });
      if (qRes && qRes.error) console.error('sheet-edit upsert: ' + qRes.error);
    }
    sbFlush_();   // slice ที่ถ่ายภาพไว้ + แถว log
  } catch (flushErr) {
    console.error('onInstallableSheetEdit flush: ' + flushErr.message);
  }
}

// ────────────────────────────────────────────────────────────────────────────
// ติดตั้ง / ตรวจสภาพ — รันจากตัวแก้ไข GAS
// ────────────────────────────────────────────────────────────────────────────

function setupSupabaseMirror() {
  // ลบ onSheetEdit ด้วย: ตอนนี้มันถูกเรียกจาก onInstallableSheetEdit แล้ว ถ้าปล่อย trigger เก่าไว้จะรันซ้ำสองรอบ
  // หมายเหตุ: getProjectTriggers() เห็นเฉพาะ trigger ของบัญชีที่รันฟังก์ชันนี้
  // ถ้าบัญชีอื่นเคยติดตั้ง onSheetEdit ไว้ ต้องไปลบเองในหน้า Triggers
  var owned = ['runSupabaseMirrorSweep', 'onInstallableSheetEdit', 'onSheetEdit'];
  var triggers = ScriptApp.getProjectTriggers();
  for (var i = 0; i < triggers.length; i++) {
    if (owned.indexOf(triggers[i].getHandlerFunction()) > -1) {
      ScriptApp.deleteTrigger(triggers[i]);
    }
  }
  ScriptApp.newTrigger('runSupabaseMirrorSweep').timeBased().everyMinutes(10).create();
  console.log('sweep trigger ทุก 10 นาที: ติดตั้งแล้ว');
  ScriptApp.newTrigger('onInstallableSheetEdit')
    .forSpreadsheet(SpreadsheetApp.openById(SHEET_ID)).onEdit().create();
  console.log('on-edit trigger (onInstallableSheetEdit): ติดตั้งแล้ว');
  console.log(sbEnabled_()
    ? 'พบ SUPABASE_URL + SUPABASE_SERVICE_KEY — mirror ทำงาน'
    : '⚠️ ยังไม่มี SUPABASE_URL / SUPABASE_SERVICE_KEY ใน ScriptProperties — mirror เป็น no-op');
}

/**
 * นับแถวของ view ผ่าน PostgREST — ใช้ Prefer: count=exact + Range: 0-0
 * คืนตัวเลข หรือ { error } ไม่เคย throw
 */
function sbCountNow_(view) {
  var cfg = sbConfig_();
  if (!cfg) return { error: 'no config' };
  try {
    // view อาจมี filter ติดมาแล้ว (เช่น 'v_categories?Status=eq.auto_created')
    // ต่อ '?select=*' ดื้อๆ จะได้ '?' สองตัว แล้ว PostgREST อ่าน filter เพี้ยนทั้งเส้น
    var sep = (view.indexOf('?') === -1) ? '?' : '&';
    var res = UrlFetchApp.fetch(cfg.url + '/rest/v1/' + view + sep + 'select=*', {
      method: 'get',
      headers: {
        'apikey': cfg.key,
        'Authorization': 'Bearer ' + cfg.key,
        'Prefer': 'count=exact',
        'Range': '0-0'
      },
      muteHttpExceptions: true
    });
    if (res.getResponseCode() >= 300) {
      return { error: 'HTTP ' + res.getResponseCode() + ' ' + String(res.getContentText()).slice(0, 200) };
    }
    // GAS ให้ header มาโดยไม่รับประกันตัวพิมพ์ — กวาดหาแบบไม่สนตัวพิมพ์
    var all = res.getAllHeaders(), cr = null;
    for (var h in all) if (String(h).toLowerCase() === 'content-range') cr = all[h];
    if (!cr) return { error: 'ไม่มี Content-Range' };
    var total = String(cr).split('/')[1];
    if (!total || total === '*') return { error: 'Content-Range ไม่มียอดรวม: ' + cr };
    return parseInt(total, 10);
  } catch (e) {
    return { error: e.message };
  }
}

/**
 * แกนกลางของสถิติคีย์ — รับ "คีย์ที่สกัดมาแล้ว" เรียงตามลำดับแถวข้อมูล
 * index i ⇒ แถวจริงในชีท i + 2 (แถว 1 เป็น header) ⇒ ผู้เรียกต้องส่งมาครบทุกแถว ห้ามกรองก่อน
 * คีย์ว่าง = ข้าม ให้ตรงกับ RPC ฝั่ง postgres ที่ CONTINUE เมื่อค่าคีย์ว่าง
 * คืน { rows, unique, dups[], rowsOfDup{} }
 */
function sbKeyStatsFromKeys_(keys) {
  // prefix กัน key ชนกับ prototype ('constructor', '__proto__', ...)
  var seen = {}, dups = [], rowsOfDup = {}, uniq = 0;
  for (var i = 0; i < keys.length; i++) {
    var k = keys[i];
    if (!k) continue;
    var kk = 'k:' + k;
    if (seen[kk]) {
      if (dups.indexOf(k) === -1) { dups.push(k); rowsOfDup[k] = [seen[kk]]; }
      rowsOfDup[k].push(i + 2);                       // เลขแถวจริงในชีท (1-based, มี header)
    } else {
      seen[kk] = i + 2;
      uniq++;
    }
  }
  return { rows: keys.length, unique: uniq, dups: dups, rowsOfDup: rowsOfDup };
}

/**
 * ต่อคีย์จากหลายคอลัมน์เป็นคีย์เดียว — ส่วนไหนว่าง = ทั้งแถวไม่มีคีย์ (คืน '')
 * ⚠️ ห้ามคืน '|' หรือ '' แบบนับเป็นคีย์จริง: upsert_subjects_batch ข้ามแถวที่ SubjectID
 *    หรือ AccordionGroup ว่าง ⇒ ถ้านับเข้ามาด้วย สองแถวว่างจะกลายเป็น "คีย์ซ้ำ" ที่ไม่มีอยู่จริง
 */
function sbJoinKey_(parts) {
  var out = [];
  for (var i = 0; i < parts.length; i++) {
    var p = String(parts[i] == null ? '' : parts[i]).trim();
    if (!p) return '';
    out.push(p);
  }
  return out.join('|');
}

/**
 * นับแถว + คีย์ซ้ำของชีทหนึ่งใบ รองรับคีย์ประกอบหลายคอลัมน์ (Structure = SubjectID|AccordionGroup)
 *
 * ⚠️ คีย์ซ้ำคือจุดบอดของการเทียบ "จำนวนแถว" เฉยๆ: ชีทมี 2 แถว, PK ฝั่ง postgres
 *    ยุบเหลือ 1 ⇒ ยอดไม่ตรงตลอดกาลและ sweep รอบถัดไปก็ไม่ช่วย เพราะไม่ใช่ของค้าง
 *    (เจอจริง 2026-09-10: Category ซ้ำหนึ่งคู่ ⇒ ชีท 1439 / postgres 1440)
 * ⚠️ อ่านเฉพาะช่วงคอลัมน์ที่เป็นคีย์ ไม่ใช่ getDataRange() — ชีทใหญ่ๆ การดึง
 *    problem/choices/explain ทั้งใบมาเพื่อ "นับคีย์" คือทางลัดไปชนลิมิต 6 นาที
 * คืน { rows, unique, dups[], rowsOfDup{} } หรือ { error }
 */
function sbSheetKeyStats_(ss, sheetName, keyHeaders) {
  var sh = ss.getSheetByName(sheetName);
  if (!sh) return { error: 'ไม่พบชีท ' + sheetName };
  var last = sh.getLastRow();
  if (last < 2) return { rows: 0, unique: 0, dups: [], rowsOfDup: {} };

  var header = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0];
  var cols = [];
  for (var i = 0; i < keyHeaders.length; i++) {
    var col = -1;
    for (var j = 0; j < header.length; j++) {
      if (String(header[j]).trim() === keyHeaders[i]) { col = j; break; }
    }
    if (col < 0) return { error: 'ไม่พบคอลัมน์ ' + keyHeaders[i] + ' ในชีท ' + sheetName };
    cols.push(col);
  }

  var lo = Math.min.apply(null, cols), hi = Math.max.apply(null, cols);
  var values = sh.getRange(2, lo + 1, last - 1, hi - lo + 1).getValues();
  var keys = [];
  for (var r = 0; r < values.length; r++) {
    var parts = [];
    for (var c = 0; c < cols.length; c++) parts.push(values[r][cols[c] - lo]);
    keys.push(sbJoinKey_(parts));
  }
  return sbKeyStatsFromKeys_(keys);
}

/**
 * เตือนคีย์ซ้ำจาก slice ที่ sweep ถืออยู่ในหน่วยความจำแล้ว — ไม่อ่านชีทเพิ่มแม้แถวเดียว
 *
 * ทำไมต้องอยู่ใน sweep: checkSupabaseMirror() ไม่มีใครเรียกและไม่มี trigger
 *   ⇒ ถ้าเช็คแต่ในนั้น คีย์ซ้ำจะไม่มีวันถูกพบเองเลย (เจอ 2026-09-10 เพราะไล่มือ)
 * ทำไมไม่ตั้ง failed: failed = ไม่ขยับ cursor แต่แถวซ้ำมีแต่คนเท่านั้นที่ลบได้
 *   ⇒ mirror จะค้างตลอดกาลรอสิ่งที่โค้ดแก้เองไม่ได้
 * ทำไมไม่ writeAdminLog: trigger ทุก 10 นาที × ซ้ำที่ยังไม่มีใครลบ = ชีท Logs บวมไม่จบ
 * ทำไมไม่มี Votes/Report: PK ฝั่ง postgres เป็น identity ⇒ ไม่มีการยุบแถว ไม่มีคีย์ให้ซ้ำ
 */
function sbWarnDupSlices_(slices) {
  var SPEC = [
    ['Category',      ['CategoryID']],
    ['Structure',     ['SubjectID', 'AccordionGroup']],
    ['Announcements', ['Id']]
  ];
  for (var i = 0; i < SPEC.length; i++) {
    var name = SPEC[i][0], fields = SPEC[i][1], rows = slices[name];
    if (!rows || !rows.length) continue;

    var keys = [];
    for (var r = 0; r < rows.length; r++) {
      var parts = [];
      for (var f = 0; f < fields.length; f++) parts.push(rows[r][fields[f]]);
      keys.push(sbJoinKey_(parts));
    }
    var st = sbKeyStatsFromKeys_(keys);
    if (!st.dups.length) continue;

    var sample = [];
    for (var d = 0; d < Math.min(st.dups.length, 5); d++) {
      sample.push(st.dups[d] + ' (แถว ' + st.rowsOfDup[st.dups[d]].join(', ') + ')');
    }
    console.warn('⚠️ คีย์ซ้ำในชีท ' + name + ' ' + st.dups.length + ' คีย์ — postgres ยุบเหลือแถวเดียวเสมอ: ' +
                 sample.join(' | ') + ' — ลบแถวซ้ำให้เหลือใบเดียว แล้วรอ sweep รอบถัดไป');
  }
}

/** พิมพ์รายการคีย์ซ้ำของชีทหนึ่งใบ คืนจำนวน issue ที่ต้องบวกเข้า bad (0 หรือ 1) */
function sbPrintDups_(sheetName, st) {
  if (!st.dups.length) return 0;
  console.log('  ⚠️ คีย์ซ้ำในชีท ' + sheetName + ' ' + st.dups.length + ' คีย์ — postgres ยุบเหลือแถวเดียวเสมอ');
  for (var d = 0; d < Math.min(st.dups.length, 10); d++) {
    var k = st.dups[d];
    console.log('     ' + k + ' → แถว ' + st.rowsOfDup[k].join(', '));
  }
  console.log('  แก้ที่ชีท: ลบแถวซ้ำให้เหลือใบเดียว แล้วรอ sweep รอบถัดไป (10 นาที)');
  return 1;
}

/**
 * อ่าน view ทั้งใบผ่าน PostgREST แบบ keyset (keyCol > ตัวสุดท้ายของหน้าก่อน) หน้าละ 1000 แถว
 * ⚠️ ไม่ใช้ offset: v_questions_delta มี array_agg แบบ correlated ต่อแถว ⇒ offset ลึกๆ
 *    คือคำนวณแถวที่ข้ามไปซ้ำทุกหน้า (วัดจริง 2026-10-04: keyset 26 หน้า รวม ~6 วิ)
 * keyCol ต้อง unique และอยู่ใน select
 * filter (ไม่บังคับ) = ตัวกรอง PostgREST ดิบ เช่น 'deleted_at=not.is.null'
 * คืน array ของแถว หรือ { error } ไม่เคย throw
 */
function sbReadAllNow_(view, select, keyCol, filter) {
  var cfg = sbConfig_();
  if (!cfg) return { error: 'no config' };
  var PAGE = 1000, out = [], last = null;
  try {
    for (var guard = 0; guard < 200; guard++) {
      var url = cfg.url + '/rest/v1/' + view + '?select=' + select + (filter ? '&' + filter : '') +
                '&order=' + keyCol + '.asc&limit=' + PAGE +
                // ⚠️ ห้ามครอบ "..." — ตัวกรองเดี่ยว (gt./eq.) PostgREST อ่านค่าทั้งก้อนตามตัวอักษร
                //    ใส่ quote = quote กลายเป็นส่วนของค่า ⇒ หน้าไม่ขยับ วนจนชน guard (ลองแล้ว 2026-10-04)
                (last === null ? '' : '&' + keyCol + '=gt.' + encodeURIComponent(String(last)));
      var res = UrlFetchApp.fetch(url, {
        method: 'get',
        headers: { 'apikey': cfg.key, 'Authorization': 'Bearer ' + cfg.key },
        muteHttpExceptions: true
      });
      if (res.getResponseCode() >= 300) {
        return { error: 'HTTP ' + res.getResponseCode() + ' ' + String(res.getContentText()).slice(0, 200) };
      }
      var rows = JSON.parse(res.getContentText() || '[]');
      for (var i = 0; i < rows.length; i++) out.push(rows[i]);
      if (rows.length < PAGE) return out;
      last = rows[rows.length - 1][keyCol];
    }
    return { error: 'เกิน 200 หน้า — หยุดกันลูปไม่จบ' };
  } catch (e) {
    return { error: e.message };
  }
}

/**
 * แปลงเซลล์หมวด (Questions คอลัมน์ G) เป็น array ของ id — ทำตาม upsert_questions_batch (003 §K)
 * ไม่ใช่ตาม data-read.gs: เซลล์ที่ RPC parse ไม่ได้ (ว่าง / ไม่ใช่ array) RPC จะ "ไม่แตะ junction"
 * ⇒ คืน null เพื่อให้ผู้เรียกข้ามแถวนั้น ไม่ใช่เดาเป็น [] หรือ ["Uncategorized"] แล้วแจ้ง drift ลวง
 */
function sbParseCatCell_(cell) {
  var raw = String(cell == null ? '' : cell);
  var arr;
  try { arr = parseCatJson_(raw); } catch (e) { return null; }
  if (!Array.isArray(arr)) return null;
  var out = [];
  for (var i = 0; i < arr.length; i++) {
    var c = String(arr[i] == null ? '' : arr[i]).trim();
    if (c) out.push(c);
  }
  return out;
}

/**
 * เทียบ "ชุดหมวดต่อข้อ" ระหว่างชีทกับ postgres — ฟังก์ชันล้วน ไม่อ่านไม่เขียนอะไร
 *
 * ทำไมต้องมี: การเทียบจำนวน id เขียวตลอดแม้ลิงก์หมวดจะเพี้ยนทั้งวิชา (เจอจริง 2026-10-04:
 *   HEMATO 794 ข้อ คอลัมน์ G ถูกแก้โดยไม่มีแถว Logs ⇒ sweep ไม่เคยเห็น ⇒ postgres ค้างชุดเก่า)
 *
 * qKeys[i] / catCells[i] = คอลัมน์ A / G ของแถวข้อมูลเดียวกัน
 * pgRows = [{questionId, category[]}] (จาก v_questions_delta ⇒ รวมข้อที่ถูกลบอ่อน ไม่งั้นข้อพวกนั้น
 *          จะกลายเป็น "ลิงก์หายทั้งข้อ" ลวงๆ)
 * catSet = { 'k:<CategoryID>': true } ของทุกหมวดใน postgres
 *
 * ชุดที่คาดหวัง = หมวดในชีท "เฉพาะที่มีใน categories": RPC ข้ามลิงก์ไปหาหมวดที่ไม่มี (sweep ปิด
 *   autocreate) ⇒ sweep แก้ไม่ได้ จึงนับแยกเป็น catAbsent ไม่ใช่ drift
 * หมวด auto_created อยู่ใน catSet อยู่แล้ว ⇒ ลิงก์ของมันถูกเทียบตามปกติ ไม่ถูกรายงานว่าเกิน
 */
function sbCatDrift_(qKeys, catCells, pgRows, catSet) {
  var pg = {}, i, j;
  for (i = 0; i < pgRows.length; i++) pg['k:' + pgRows[i].questionId] = pgRows[i].category || [];

  var seen = {};
  for (i = 0; i < qKeys.length; i++) if (qKeys[i]) seen['k:' + qKeys[i]] = (seen['k:' + qKeys[i]] || 0) + 1;

  var r = { compared: 0, drifted: 0, missing: 0, extra: 0, catAbsent: 0, unparsed: 0, notInPg: 0,
            samples: [], absentSamples: [] };
  for (i = 0; i < qKeys.length; i++) {
    var id = qKeys[i];
    if (!id || seen['k:' + id] > 1) continue;         // id ซ้ำ: sbPrintDups_ รายงานแล้ว และไม่รู้ว่าแถวไหนชนะ
    var pgCats = pg['k:' + id];
    if (!pgCats) { r.notInPg++; continue; }           // การเทียบจำนวน id ด้านบนรายงานแล้ว
    var cats = sbParseCatCell_(catCells[i]);
    if (cats === null) { r.unparsed++; continue; }

    var want = {}, have = {}, miss = [], extra = [];
    for (j = 0; j < cats.length; j++) {
      if (catSet['k:' + cats[j]]) want['k:' + cats[j]] = true;
      else {
        r.catAbsent++;
        if (r.absentSamples.length < 5) r.absentSamples.push(id + ' → ' + cats[j]);
      }
    }
    for (j = 0; j < pgCats.length; j++) have['k:' + pgCats[j]] = true;
    for (var w in want) if (!have[w]) miss.push(w.slice(2));
    for (var h in have) if (!want[h]) extra.push(h.slice(2));

    r.compared++;
    if (miss.length || extra.length) {
      r.drifted++; r.missing += miss.length; r.extra += extra.length;
      if (r.samples.length < 10) {
        r.samples.push(id + (miss.length ? '  ขาด [' + miss.join(', ') + ']' : '') +
                            (extra.length ? '  เกิน [' + extra.join(', ') + ']' : ''));
      }
    }
  }
  return r;
}

/**
 * เช็คสุขภาพ: เทียบทุก slice ที่ mirror ดูแล ระหว่างชีทกับ postgres
 * ไม่เขียนอะไรทั้งนั้น เรียกได้ทุกเมื่อ
 *
 * เทียบ "คีย์ไม่ซ้ำ" ไม่ใช่ "จำนวนแถว" เพราะฝั่ง postgres มี PK ⇒ แถวซ้ำในชีทยุบหายไปเสมอ
 * Category ฝั่ง postgres มีแถว auto_created ที่ไม่มีในชีทโดยเจตนา (004 §R) จึงหักออกก่อนเทียบ
 */
function checkSupabaseMirror() {
  if (!sbEnabled_()) { console.log('mirror ปิดอยู่ (ไม่มีคีย์)'); return; }

  var v = sbCallNow_('data_version', {});
  if (!v || v.error) { console.log('data_version ล้มเหลว: ' + (v && v.error)); return; }

  var ss = SpreadsheetApp.openById(SHEET_ID);
  var bad = 0;

  // ── questions: data_version() นับให้แล้ว (ไม่รวมที่ถูกลบอ่อน)
  // ⚠️ อ่านคอลัมน์ A อย่างเดียว — 23,905 แถว × getDataRange() = ลาก problem/choices/explain
  //    ทั้งชีทมาเพื่อ "นับ id" เสี่ยงชนลิมิต 6 นาทีโดยไม่ได้อะไรเพิ่มเลย
  // ⚠️ เทียบด้วย "id ไม่ซ้ำ" ไม่ใช่จำนวนแถว: questions.question_id เป็น PK ⇒ id ซ้ำในชีท
  //    ยุบเหลือแถวเดียวฝั่ง postgres เหมือนที่ Category เคยเจอ
  var qSh = ss.getSheetByName('Questions');
  var qLast = qSh ? qSh.getLastRow() : 0;
  var qKeys = [];
  if (qLast > 1) {
    var qCol = qSh.getRange(2, 1, qLast - 1, 1).getValues();
    for (var qi = 0; qi < qCol.length; qi++) qKeys.push(sbJoinKey_([qCol[qi][0]]));
  }
  var qst = sbKeyStatsFromKeys_(qKeys);

  // data_version() นับเฉพาะแถวที่ยังไม่ถูกลบอ่อน ⇒ ข้อที่ลบอ่อนแล้ว "แต่ยังอยู่ในชีท" ต้องบวกกลับก่อนเทียบ
  // ⚠️ บวกเฉพาะ id ที่ยังอยู่ในชีทจริง ไม่ใช่ยอดลบอ่อนทั้งหมด: deleteQuestion ลบแถวออกจากชีทด้วย
  //    ⇒ บวกทั้งยอด = "ไม่ตรง" ลวงๆ ตลอดกาล (เจอจริง 2026-10-04: RP_51LAB_29 ลบไปแล้วทั้งสองฝั่ง)
  // (ถ้าเรียกไม่ได้ก็แค่ไม่บวก — ไม่ทำให้ check ล้ม แต่ต้องบอก ไม่งั้นกลายเป็น "ไม่ตรง" ลวงๆ เงียบๆ)
  var del = sbReadAllNow_('questions', 'question_id', 'question_id', 'deleted_at=not.is.null');
  if (del.error) console.log('  (อ่านข้อที่ถูกลบอ่อนไม่ได้ — ' + del.error + ' ⇒ ไม่ได้บวกกลับ ยอดอาจแจ้งไม่ตรงลวงๆ)');
  var delN = 0;
  if (!del.error) {
    var inSheet = {};
    for (var ki = 0; ki < qKeys.length; ki++) if (qKeys[ki]) inSheet['k:' + qKeys[ki]] = true;
    for (var di = 0; di < del.length; di++) if (inSheet['k:' + del[di].question_id]) delN++;
  }
  var qExpected = Number(v.questionCount) + delN;

  console.log('cursor  : ' + v.questions);
  console.log('Questions      sheet ' + qst.rows + ' แถว / id ไม่ซ้ำ ' + qst.unique +
              ' / postgres ' + v.questionCount +
              (delN ? ' (+ ลบอ่อน ' + delN + ' = ' + qExpected + ')' : '') +
              (qExpected === qst.unique ? '  ตรงกัน' : '  ⚠️ ไม่ตรง'));
  if (qExpected !== qst.unique) bad++;
  bad += sbPrintDups_('Questions', qst);
  if (delN) {
    console.log('  หมายเหตุ: ' + delN + ' ข้อถูกลบอ่อนใน postgres แต่ยังอยู่ในชีท —');
    console.log('  คนที่อ่านผ่าน Supabase จะไม่เห็น ส่วนคนที่ตกไป GAS จะยังเห็น');
  }

  // ── ชุดหมวดต่อข้อ: ยอด id ตรงกันไม่ได้แปลว่าลิงก์หมวดตรง (ดู sbCatDrift_)
  // ⚠️ อ่านคอลัมน์ G แยกอีกหนึ่ง range — อย่ารวบ A..G เป็นก้อนเดียว เพราะจะลาก B–F มาด้วย
  if (qLast > 1) {
    var gCol = qSh.getRange(2, 7, qLast - 1, 1).getValues();
    var gCells = [];
    for (var gi = 0; gi < gCol.length; gi++) gCells.push(gCol[gi][0]);

    var pgQ = sbReadAllNow_('v_questions_delta', 'questionId,category', 'questionId');
    var pgC = pgQ.error ? pgQ : sbReadAllNow_('v_categories', 'CategoryID', 'CategoryID');
    // หน้าที่สั้นกว่า 1000 = จบการอ่าน ⇒ ถ้า max-rows ของ PostgREST ถูกตั้งต่ำกว่านั้น จะได้แค่หน้าแรก
    // แล้วข้อที่เหลือเงียบหายไปเป็น notInPg ⇒ ต้องเทียบกับยอดจริงก่อนเชื่อผล
    if (!pgC.error) {
      var pgTotal = sbCountNow_('v_questions_delta');
      if (pgTotal && pgTotal.error) pgC = { error: 'นับ v_questions_delta ไม่ได้ — ' + pgTotal.error };
      else if (pgTotal !== pgQ.length) pgC = { error: 'อ่านได้ ' + pgQ.length + ' จาก ' + pgTotal + ' แถว (อ่านไม่ครบ)' };
    }
    if (pgC.error) {
      console.log('หมวดต่อข้อ: อ่าน postgres ไม่ได้ — ' + pgC.error);
      bad++;
    } else {
      var catSet = {};
      for (var ci = 0; ci < pgC.length; ci++) catSet['k:' + pgC[ci].CategoryID] = true;

      var cd = sbCatDrift_(qKeys, gCells, pgQ, catSet);
      console.log('หมวดต่อข้อ     เทียบ ' + cd.compared + ' ข้อ / เพี้ยน ' + cd.drifted +
                  ' ข้อ (ลิงก์ขาด ' + cd.missing + ', เกิน ' + cd.extra + ')' +
                  (cd.drifted === 0 ? '  ตรงกัน' : '  ⚠️ ไม่ตรง'));
      for (var si = 0; si < cd.samples.length; si++) console.log('     ' + cd.samples[si]);
      if (cd.drifted) {
        console.log('  sweep ไม่แก้ให้เอง: มันอ่านซ้ำเฉพาะข้อที่มีแถว Logs — ต้อง upsert {questionId, category} ของข้อพวกนี้ใหม่');
        bad++;
      }
      // สองยอดนี้ sweep แก้ไม่ได้และไม่ใช่ของค้าง ⇒ แจ้งให้รู้ แต่ไม่นับเป็น issue
      if (cd.catAbsent) {
        console.log('  หมายเหตุ: ' + cd.catAbsent + ' ลิงก์ในชีทชี้ไปหาหมวดที่ไม่มีใน postgres (ไม่ถูก mirror): ' +
                    cd.absentSamples.join(' | '));
      }
      if (cd.notInPg) console.log('  หมายเหตุ: ' + cd.notInPg + ' ข้อในชีทไม่มีใน postgres — ไม่ได้เทียบหมวด (ดูยอด Questions ด้านบน)');
      if (cd.unparsed) console.log('  หมายเหตุ: ' + cd.unparsed + ' ข้อ เซลล์หมวดว่าง/parse ไม่ได้ — RPC ไม่แตะลิงก์ของข้อพวกนี้ จึงไม่ได้เทียบ');
    }
  }

  // ── slice ที่เหลือ: [ชีท, view, คอลัมน์คีย์ (ประกอบได้)]
  // Structure ใช้คีย์ประกอบตาม PK ฝั่ง postgres (subject_id, accordion_group)
  // Votes/Report ไม่อยู่ในนี้: PK เป็น identity ⇒ ไม่มีคีย์จากชีทให้เทียบ และยังไม่มี read path
  var SLICES = [
    ['Category',      'v_categories',    ['CategoryID']],
    ['Structure',     'v_structure',     ['SubjectID', 'AccordionGroup']],
    ['Announcements', 'v_announcements', ['Id']]
  ];

  for (var i = 0; i < SLICES.length; i++) {
    var sheetName = SLICES[i][0], view = SLICES[i][1], keyCol = SLICES[i][2];

    var st = sbSheetKeyStats_(ss, sheetName, keyCol);
    if (st.error) { console.log(sheetName + ': อ่านชีทไม่ได้ — ' + st.error); bad++; continue; }

    var pg = sbCountNow_(view);
    if (pg && pg.error) { console.log(sheetName + ': นับ ' + view + ' ไม่ได้ — ' + pg.error); bad++; continue; }

    // Category: หักแถว auto_created ออก (ไม่มีต้นทางในชีท จึงไม่ควรถูกนับว่าเกิน)
    var extra = 0;
    if (sheetName === 'Category') {
      var auto = sbCountNow_('v_categories?Status=eq.auto_created');
      // เงียบตรงนี้ = รายงาน "ไม่ตรง" ทั้งที่ระบบปกติ เพราะหักแถว auto_created ไม่ออก
      if (auto && auto.error) console.log('  (นับ auto_created ไม่ได้ — ' + auto.error + ' ⇒ ไม่ได้หักออก)');
      else extra = auto;
    }

    var expected = pg - extra;
    var okRow = (expected === st.unique);
    console.log(sheetName + '       sheet ' + st.rows + ' แถว / คีย์ไม่ซ้ำ ' + st.unique +
                ' / postgres ' + pg + (extra ? ' (auto_created ' + extra + ')' : '') +
                (okRow ? '  ตรงกัน' : '  ⚠️ ไม่ตรง'));
    if (!okRow) bad++;
    bad += sbPrintDups_(sheetName, st);
  }

  console.log('');
  console.log(bad === 0 ? 'sum: OK - all slices match' : 'sum: WARN - ' + bad + ' issue(s)');
}

/**
 * ซ่อม "หมวดต่อข้อ" ที่ checkSupabaseMirror รายงานว่าเพี้ยน — upsert {questionId, category} ของข้อพวกนั้นใหม่
 * (รูปแบบเดียวกับ bulkSetQuestionCategories ⇒ คอลัมน์อื่นใน postgres ไม่ถูกแตะ)
 * ทำไมเพี้ยนได้: ข้อถูก mirror ไปก่อนหมวดจะมีใน postgres ⇒ RPC ข้ามลิงก์นั้น แล้ว sweep ไม่ย้อนมาเก็บ
 *
 * รันจาก editor: repairSupabaseCatDriftDryRun() ก่อน (ไม่เขียน) แล้วค่อย repairSupabaseCatDriftApply()
 * แล้วรัน checkSupabaseMirror() ซ้ำ — หวังผล "หมวดต่อข้อ ... ตรงกัน"
 * อ่านชีทใต้ script lock แล้วปลดก่อนยิง HTTP (D14: ห้าม UrlFetchApp ใต้ lock)
 */
function repairSupabaseCatDriftDryRun() { return repairSupabaseCatDrift_(false); }
function repairSupabaseCatDriftApply() { return repairSupabaseCatDrift_(true); }

function repairSupabaseCatDrift_(apply) {
  EXEC_START_MS = Date.now();   // รันจาก editor ⇒ ไม่ได้ผ่าน doPost ที่ reset ให้
  if (!sbEnabled_()) { console.log('mirror ปิดอยู่ (ไม่มีคีย์)'); return; }

  var lock = LockService.getScriptLock();
  if (!lock.tryLock(25000)) { console.log('ไม่ได้ lock — มี admin กำลังเขียนอยู่ ลองใหม่ทีหลัง'); return; }
  var qKeys = [], gCells = [];
  try {
    var qSh = SpreadsheetApp.openById(SHEET_ID).getSheetByName('Questions');
    var qLast = qSh ? qSh.getLastRow() : 0;
    if (qLast > 1) {
      var aCol = qSh.getRange(2, 1, qLast - 1, 1).getValues();
      var gCol = qSh.getRange(2, 7, qLast - 1, 1).getValues();
      for (var i = 0; i < aCol.length; i++) { qKeys.push(sbJoinKey_([aCol[i][0]])); gCells.push(gCol[i][0]); }
    }
  } finally {
    lock.releaseLock();
  }

  var pgQ = sbReadAllNow_('v_questions_delta', 'questionId,category', 'questionId');
  if (pgQ.error) { console.log('อ่าน v_questions_delta ไม่ได้ — ' + pgQ.error); return; }
  var pgTotal = sbCountNow_('v_questions_delta');
  if (pgTotal !== pgQ.length) { console.log('อ่านได้ ' + pgQ.length + ' จาก ' + pgTotal + ' แถว (อ่านไม่ครบ) — หยุด'); return; }
  var pgC = sbReadAllNow_('v_categories', 'CategoryID', 'CategoryID');
  if (pgC.error) { console.log('อ่าน v_categories ไม่ได้ — ' + pgC.error); return; }

  var catSet = {}, pg = {}, seen = {}, j;
  for (j = 0; j < pgC.length; j++) catSet['k:' + pgC[j].CategoryID] = true;
  for (j = 0; j < pgQ.length; j++) pg['k:' + pgQ[j].questionId] = pgQ[j].category || [];
  for (j = 0; j < qKeys.length; j++) if (qKeys[j]) seen['k:' + qKeys[j]] = (seen['k:' + qKeys[j]] || 0) + 1;

  // เกณฑ์เดียวกับ sbCatDrift_: เทียบเฉพาะหมวดที่มีใน postgres, ข้ามข้อ id ซ้ำ / ไม่มีใน pg / parse ไม่ได้
  var rows = [];
  for (var n = 0; n < qKeys.length; n++) {
    var id = qKeys[n];
    if (!id || seen['k:' + id] > 1) continue;
    var pgCats = pg['k:' + id];
    if (!pgCats) continue;
    var cats = sbParseCatCell_(gCells[n]);
    if (cats === null) continue;
    var want = {}, have = {}, drift = false, w;
    for (j = 0; j < cats.length; j++) if (catSet['k:' + cats[j]]) want['k:' + cats[j]] = true;
    for (j = 0; j < pgCats.length; j++) have['k:' + pgCats[j]] = true;
    for (w in want) if (!have[w]) drift = true;
    for (w in have) if (!want[w]) drift = true;
    if (drift) rows.push({ questionId: id, category: cats });
  }

  console.log('เพี้ยน ' + rows.length + ' ข้อ' + (apply ? ' — กำลัง upsert' : ' — dry run ไม่เขียน'));
  for (j = 0; j < Math.min(rows.length, 15); j++) console.log('  ' + rows[j].questionId + '  ' + JSON.stringify(rows[j].category));
  if (!apply || !rows.length) return rows.length;

  sbMirrorQuestionRows_(rows);
  sbFlush_();   // ล้มเหลว ⇒ POSTGRES_MIRROR_FAIL ใน Logs (sbFlush_ กลืน error เอง)
  console.log('ส่งแล้ว — รัน checkSupabaseMirror() ซ้ำเพื่อยืนยัน');
  return rows.length;
}

/**
 * กู้ ENT4_50MCQ_ROTC_1..80 ที่ถูกลบอ่อนใน postgres (2026-10-20 07:01Z) แต่ยังอยู่ในชีท
 * ⇒ คนอ่านผ่าน Supabase เห็นแค่ 23/103 ข้อ
 * เลือกเฉพาะ id ที่ "ลบอ่อนใน pg และยังอยู่ในชีท" แล้ว upsert ทั้งแถวจากชีทด้วย p_restore=true
 * (ล้าง deleted_at — ทางเดียวที่ 003 เปิดไว้) · p_autocreate=false ⇒ ไม่ปั้นหมวดใหม่
 *
 * รันจาก editor: repairEnt50SoftDeleteDryRun() ก่อน แล้ว repairEnt50SoftDeleteApply()
 * แล้ว checkSupabaseMirror() — หวังผล Questions "ตรงกัน" (ไม่มี "+ ลบอ่อน 80")
 */
function repairEnt50SoftDeleteDryRun() { return repairEnt50SoftDelete_(false); }
function repairEnt50SoftDeleteApply() { return repairEnt50SoftDelete_(true); }

function repairEnt50SoftDelete_(apply) {
  EXEC_START_MS = Date.now();   // รันจาก editor ⇒ ไม่ได้ผ่าน doPost ที่ reset ให้
  if (!sbEnabled_()) { console.log('mirror ปิดอยู่ (ไม่มีคีย์)'); return; }
  var re = /^ENT4_50MCQ_ROTC_\d+$/;

  var lock = LockService.getScriptLock();
  if (!lock.tryLock(25000)) { console.log('ไม่ได้ lock — มี admin กำลังเขียนอยู่ ลองใหม่ทีหลัง'); return; }
  var sheetRows = [];
  try {
    var qSh = SpreadsheetApp.openById(SHEET_ID).getSheetByName('Questions');
    var qLast = qSh ? qSh.getLastRow() : 0;
    if (qLast > 1) {
      var vals = qSh.getRange(2, 1, qLast - 1, 7).getValues();
      for (var i = 0; i < vals.length; i++) if (re.test(String(vals[i][0]).trim())) sheetRows.push(vals[i]);
    }
  } finally {
    lock.releaseLock();
  }

  var del = sbReadAllNow_('questions', 'question_id', 'question_id',
                          'deleted_at=not.is.null&question_id=like.ENT4_50MCQ_ROTC_*');
  if (del.error) { console.log('อ่านข้อที่ลบอ่อนไม่ได้ — ' + del.error); return; }
  var delSet = {}, j;
  for (j = 0; j < del.length; j++) if (re.test(del[j].question_id)) delSet['k:' + del[j].question_id] = true;

  var seen = {}, rows = [], bad = [];
  for (j = 0; j < sheetRows.length; j++) {
    var qid = String(sheetRows[j][0]).trim();
    seen['k:' + qid] = (seen['k:' + qid] || 0) + 1;
  }
  for (j = 0; j < sheetRows.length; j++) {
    var r = sheetRows[j], id = String(r[0]).trim();
    if (!delSet['k:' + id]) continue;
    var nChoices = String(r[3] || '').split('///').filter(function (s) { return s.trim(); }).length;
    var why = [];
    if (seen['k:' + id] > 1) why.push('id ซ้ำในชีท');
    if (!String(r[1] || '').trim()) why.push('โจทย์ว่าง');
    if (nChoices < 2) why.push('ตัวเลือก ' + nChoices);
    if (!String(r[4] || '').trim()) why.push('ไม่มีเฉลย');
    if (sbParseCatCell_(r[6]) === null) why.push('หมวด parse ไม่ได้');
    if (why.length) bad.push(id + ' — ' + why.join(', '));
    rows.push({ questionId: id, problem: r[1], img: r[2], choices: r[3], answer: r[4], explain: r[5], category: r[6] });
  }

  console.log('ชีทมี ENT4_50MCQ_ROTC ' + sheetRows.length + ' ข้อ / ลบอ่อนใน pg ' + del.length +
              ' / จะกู้ ' + rows.length + ' ข้อ' + (apply ? '' : ' — dry run ไม่เขียน'));
  for (j = 0; j < Math.min(rows.length, 5); j++) {
    console.log('  ' + rows[j].questionId + '  ' + String(rows[j].problem).slice(0, 70).replace(/\s+/g, ' ') +
                '  | ' + JSON.stringify(rows[j].category));
  }
  if (bad.length) {
    console.log('⚠️ แถวน่าสงสัย ' + bad.length + ' ข้อ (Apply จะไม่ทำจนกว่าจะแก้):');
    for (j = 0; j < Math.min(bad.length, 20); j++) console.log('  ' + bad[j]);
  }
  if (!apply || !rows.length) return rows.length;
  if (bad.length) { console.log('หยุด — มีแถวน่าสงสัย'); return; }

  var res = sbCallNow_('upsert_questions_batch', { p_rows: rows, p_autocreate: false, p_restore: true });
  if (!res || res.error) { console.log('upsert ล้ม — ' + (res && res.error)); return; }
  console.log('กู้แล้ว — ' + JSON.stringify(res).slice(0, 500));
  console.log('รัน checkSupabaseMirror() ซ้ำเพื่อยืนยัน');
  return rows.length;
}
