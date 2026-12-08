
/* 
   ========================================
   ส่วนที่ 1: การดึงข้อมูล (GET)
   =========================================
*/

function onSheetEdit(e) {
  if (!e || !e.range) return { splitRan: false };
  var sheet = e.range.getSheet();
  var sheetName = sheet.getName();

  var watchSheetsQuestions = ['Questions', 'Structure', 'Category', 'Admins', 'Announcements'];
  var watchSheetsVotes = ['Report', 'Votes'];

  if (watchSheetsQuestions.indexOf(sheetName) > -1) {
    updateVersion();
  }
  // แก้ Category/Structure ด้วยมือในชีต → ต้อง bump v_cat ด้วย ไม่งั้นแคชหมวด (30 นาที) ค้างของเก่า
  if (sheetName === 'Category' || sheetName === 'Structure') {
    updateCategoryVersion();
  }
  if (watchSheetsVotes.indexOf(sheetName) > -1) {
    updateVotesVersion();
  }
  // แก้ทะเบียนโมเดลด้วยมือ → ล้าง cache 5 นาทีของ registry/getAIModels (ai-gemini.gs) ให้เห็นผลทันที
  // แยกจาก watchSheetsQuestions โดยตั้งใจ — ไม่ต้อง bump version คลังข้อสอบ
  if (sheetName === AI_MODELS_SHEET_NAME) {
    invalidateAIModelsCache_();
  }

  // ระบบตรวจสอบอัตโนมัติเมื่อคอลัมน์ Category (G) ของชีต Questions มีการแก้ไข
  if (sheetName === 'Questions') {
    var range = e.range;
    var startCol = range.getColumn();
    var endCol = range.getLastColumn();

    if (startCol <= 7 && endCol >= 7) {
      var startRow = Math.max(2, range.getRow()); // ข้ามหัวตาราง (Header)
      var endRow = range.getLastRow();
      var sortedNeeded = false;

      // อ่านทั้งช่วงครั้งเดียว — paste หลายร้อยแถวแบบ getValue ทีละเซลล์จะถือ lock นานเกิน 30 วินาที
      var editedVals = (endRow >= startRow)
        ? sheet.getRange(startRow, 1, endRow - startRow + 1, 7).getValues()
        : [];

      for (var r = startRow; r <= endRow; r++) {
        var qId = String(editedVals[r - startRow][0]).trim();
        var catRaw = String(editedVals[r - startRow][6]).trim();
        if (qId && catRaw !== "") {
          try {
            var categories = [];
            if (catRaw.indexOf("[") > -1) {
              categories = parseCatJson_(catRaw);
            } else {
              categories = [catRaw];
            }
            if (categories.length >= 2) {
              // r = แถวจริงของข้อนี้ ⇒ ส่งเป็น knownRowIndex ไม่ต้องสแกนคอลัมน์ id ซ้ำทุกแถว
              autoCreateSplitCategories(qId, categories, true, r);
              sortedNeeded = true;
            }
          } catch (err) {
            console.error("Split error in onSheetEdit for row " + r + ": " + err.message);
          }
        }
      }

      if (sortedNeeded) {
        sortCategorySheet();
      }
      // onInstallableSheetEdit ใช้ค่านี้ตัดสินว่าต้อง mirror Category/Structure ด้วยหรือไม่
      return { splitRan: sortedNeeded };
    }
  }
  return { splitRan: false };
}

function updateVersion() {
  var cache = PropertiesService.getScriptProperties();
  // ใช้ Timestamp ปัจจุบันเป็น Version ID (แม่นยำกว่าการนับเลข)
  var newVer = new Date().getTime().toString();
  cache.setProperty('v', newVer);
  try {
    CacheService.getScriptCache().put("v_cache", newVer, 60);
  } catch(e) {
    console.warn("Version cache put failed: " + e.message);
  }
  return newVer;
}

// --- SESSION TOKEN SYSTEM (30-day admin sessions) ---

var SESSION_EXPIRY_DAYS = 30;

function generateSessionToken() {
  var chars = 'ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789';
  var token = '';
  for (var i = 0; i < 64; i++) {
    token += chars.charAt(Math.floor(Math.random() * chars.length));
  }
  return token;
}

function createSession(email, userObj) {
  var ss = SpreadsheetApp.openById(SHEET_ID);
  var sheet = ss.getSheetByName("Sessions") || ss.insertSheet("Sessions");
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(["Token", "Email", "CreatedAt", "ExpiresAt", "LastUsed"]);
    sheet.getRange(1, 1, 1, 5).setFontWeight("bold");
  }
  // Multi-device: รวมแถวที่กำลังจะเพิ่มแล้วไม่เกิน 10 session ต่ออีเมล (ตัดเหลือ 9 ก่อน append)
  capSessionsByEmail(sheet, email, 9);
  var token = generateSessionToken();
  var now = new Date();
  var expiry = new Date(now.getTime() + SESSION_EXPIRY_DAYS * 24 * 60 * 60 * 1000);
  sheet.appendRow([token, email, now.toISOString(), expiry.toISOString(), now.toISOString()]);
  return token;
}

var SESSION_CACHE_TTL = 300; // seconds
function sessionCacheGet_(prefix, token) {
  try {
    var raw = CacheService.getScriptCache().get(prefix + token);
    return raw ? JSON.parse(raw) : null;
  } catch (e) { return null; }
}
// ttl = min(300, seconds until expiry); skip if <=0. Never called with null user.
function sessionCachePut_(prefix, token, user, expiry) {
  try {
    var secs = Math.floor((expiry.getTime() - Date.now()) / 1000);
    var ttl = Math.min(SESSION_CACHE_TTL, secs);
    if (!user || ttl < 1) return;
    CacheService.getScriptCache().put(prefix + token, JSON.stringify(user), ttl);
  } catch (e) {}
}
function sessionCacheRemove_(token) {
  try { CacheService.getScriptCache().removeAll(['sess_admin_' + token, 'sess_any_' + token]); } catch (e) {}
}

function verifySessionToken(token) {
  if (!token) return null;
  var hit = sessionCacheGet_('sess_admin_', token);
  if (hit) return hit;
  var ss = SpreadsheetApp.openById(SHEET_ID);
  var sheet = ss.getSheetByName("Sessions");
  if (!sheet) return null;
  var data = sheet.getDataRange().getValues();
  var now = new Date();
  for (var i = 1; i < data.length; i++) {
    if (data[i][0] === token) {
      var expiry = new Date(data[i][3]);
      if (now > expiry) {
        sheet.deleteRow(i + 1);
        return null;
      }
      // T2.6: เขียน LastUsed เฉพาะเมื่อค่าเดิมเก่ากว่า 1 ชั่วโมง (ลด Sheets write ทุก request ของแอดมิน)
      var lastUsed = data[i][4] ? new Date(data[i][4]) : null;
      if (!lastUsed || isNaN(lastUsed.getTime()) || (now.getTime() - lastUsed.getTime()) > 3600000) {
        sheet.getRange(i + 1, 5).setValue(now.toISOString());
      }
      var u = findAdminByEmail(data[i][1]);
      if (u) sessionCachePut_('sess_admin_', token, u, expiry);
      return u;
    }
  }
  return null;
}

// ตรวจ token ของ "ใครก็ได้" (Admin หรือ Student) — ใช้กับ endpoint ที่เปิดให้ทั้งสอง role เช่น
// sync ความคืบหน้า, verifySession, deleteGlossaryTerm, Discussion (postComment/deleteComment)
// ห้ามใช้แทน verifySessionToken ใน action ฝั่งแอดมิน: token ของ Student ต้องผ่านไม่ได้
function verifyAnySession(token) {
  if (!token) return null;
  var hit = sessionCacheGet_('sess_any_', token);
  if (hit) return hit;
  var ss = SpreadsheetApp.openById(SHEET_ID);
  var sheet = ss.getSheetByName("Sessions");
  if (!sheet) return null;
  var data = sheet.getDataRange().getValues();
  var now = new Date();
  for (var i = 1; i < data.length; i++) {
    if (data[i][0] === token) {
      var expiry = new Date(data[i][3]);
      if (now > expiry) {
        sheet.deleteRow(i + 1);
        return null;
      }
      // T2.6: เขียน LastUsed เฉพาะเมื่อค่าเดิมเก่ากว่า 1 ชั่วโมง
      var lastUsed = data[i][4] ? new Date(data[i][4]) : null;
      if (!lastUsed || isNaN(lastUsed.getTime()) || (now.getTime() - lastUsed.getTime()) > 3600000) {
        sheet.getRange(i + 1, 5).setValue(now.toISOString());
      }
      var email = data[i][1];
      var adminUser = findAdminByEmail(email);
      var u = adminUser || { email: email, role: "Student", displayName: String(email).split("@")[0] };
      sessionCachePut_('sess_any_', token, u, expiry);
      return u;
    }
  }
  return null;
}

// เก็บ session ไว้ไม่เกิน keep รายการต่ออีเมล — ลบอันที่ใช้ล่าสุดนานที่สุดก่อน
// LastUsed (คอลัมน์ 5, เขียนทุก ~1 ชม.) ถ้าไม่มีใช้ CreatedAt (คอลัมน์ 3)
function capSessionsByEmail(sheet, email, keep) {
  var data = sheet.getDataRange().getValues();
  var key = String(email || '').trim().toLowerCase();
  var rows = [];
  for (var i = 1; i < data.length; i++) {
    if (String(data[i][1] || '').trim().toLowerCase() !== key) continue;
    var used = new Date(data[i][4]).getTime() || new Date(data[i][2]).getTime() || 0;
    rows.push({ row: i + 1, token: data[i][0], used: used });
  }
  if (rows.length <= keep) return;
  rows.sort(function (a, b) { return a.used - b.used; }); // ใช้ล่าสุดนานสุดก่อน
  var evicted = rows.slice(0, rows.length - keep);
  evicted.forEach(function (r) { sessionCacheRemove_(r.token); });
  var toDelete = evicted.map(function (r) { return r.row; });
  toDelete.sort(function (a, b) { return b - a; }); // ลบจากล่างขึ้นบน กัน index เลื่อน
  toDelete.forEach(function (rowIdx) { sheet.deleteRow(rowIdx); });
}

// --- PROGRESS SYNC (cross-device continue) ---

function getOrCreateProgressSheet(ss) {
  var sheet = ss.getSheetByName("Progress");
  if (!sheet) {
    sheet = ss.insertSheet("Progress");
    sheet.appendRow(["Email", "Subject", "Timestamp", "Blob"]);
    sheet.getRange(1, 1, 1, 4).setFontWeight("bold").setBackground("#d0e0f0");
  }
  return sheet;
}

function progressEmailKey_(email) { return String(email || '').trim().toLowerCase(); }

// client ส่งข้อที่ยังไม่ได้ทำเป็น qid เปล่า (ลดขนาด upload) — ขยายกลับเป็น object เต็มก่อน merge/เก็บ/คืน
// ชีตจึงเก็บ blob รูปเดิมเสมอ (client เก่า + PG อ่านได้เหมือนเดิม)
function progressExpand_(state) {
  state.currentQuestionsState = (state.currentQuestionsState || []).map(function (e) {
    return (e && typeof e === 'object') ? e : { questionId: e, state: false, select: '', attemptCount: 0, failCount: 0 };
  });
  return state;
}

function progressAnswered_(state) {
  return (state.currentQuestionsState || []).filter(function (e) { return e && e.state; }).length;
}

function progressModeKey_(state) {
  return String(state.filterMode || 'category') + (state.setSource ? ':' + state.setSource : '');
}

function progressMergeable_(a, b) {
  var k = progressModeKey_(a);
  return k === progressModeKey_(b) && (k === 'category' || k === 'attribute');
}

// union merge: ลำดับ/ตัวกรองมาจากเครื่องที่ส่ง, เติมคำตอบจาก cloud ลงข้อที่ยังไม่ได้ทำ (เฉพาะ entry แรกของ qid —
// โหมดทวนข้อผิดแทรกสำเนาข้อซ้ำ qid เดียวกัน), ข้อที่ cloud ทำแล้วแต่ไม่อยู่ในชุดนี้ต่อท้าย
function progressMerge_(incoming, cloud) {
  var cloudAns = {};
  (cloud.currentQuestionsState || []).forEach(function (e) {
    if (e && e.state && !cloudAns[e.questionId]) cloudAns[e.questionId] = e;
  });
  var seen = {};
  var out = incoming.currentQuestionsState.map(function (e) {
    var first = !seen[e.questionId];
    seen[e.questionId] = true;
    var c = cloudAns[e.questionId];
    if (!first || e.state || !c) return e;
    return {
      questionId: e.questionId, state: c.state, select: c.select,
      attemptCount: Math.max(Number(e.attemptCount) || 0, Number(c.attemptCount) || 0),
      failCount: Math.max(Number(e.failCount) || 0, Number(c.failCount) || 0)
    };
  });
  Object.keys(cloudAns).forEach(function (qid) { if (!seen[qid]) out.push(cloudAns[qid]); });
  var merged = JSON.parse(JSON.stringify(incoming));
  merged.currentQuestionsState = out;
  return merged;
}

function progressDecode_(cells) {
  var b64 = cells.filter(function (c) { return c !== "" && c != null; }).join("");
  return JSON.parse(Utilities.ungzip(Utilities.newBlob(Utilities.base64Decode(b64), 'application/x-gzip')).getDataAsString());
}

// แถว Progress ของ (email, subject) แบบไม่สนตัวพิมพ์ — ถ้าซ้ำหลายแถวเลือก col C (rev) มากสุด · คืน {row, rev} หรือ null
function readProgressRow_(sheet, emailKey, subject) {
  if (!sheet || sheet.getLastRow() < 2) return null;
  var keys = sheet.getRange(1, 1, sheet.getLastRow(), 3).getValues();
  var best = null;
  for (var i = 1; i < keys.length; i++) {
    if (progressEmailKey_(keys[i][0]) === emailKey && keys[i][1] === subject) {
      var rev = Number(keys[i][2]) || 0;
      if (!best || rev > best.rev) best = { row: i + 1, rev: rev };
    }
  }
  return best;
}

function progressReadState_(sheet, row) {
  var lastCol = sheet.getLastColumn();
  return progressDecode_(sheet.getRange(row, 4, 1, Math.max(lastCol - 3, 1)).getValues()[0]);
}

/**
 * ตัดสิน + เขียน saveProgress (เรียกใต้ lock) · state ขยายแล้ว
 * rev = server-assigned (col C + state.rev) · state.rev ที่ client ส่ง = base ที่มันต่อยอดมา
 * client เก่า (ไม่มี state.rev) = legacy: ห้ามล้าง cloud ด้วย state ว่าง/โหมดอื่น
 * คืน {result:'success'|'merged'|'stale', rev, state?}
 */
function progressEncode_(state) {
  var b64 = Utilities.base64Encode(
    Utilities.gzip(Utilities.newBlob(JSON.stringify(state), 'application/octet-stream')).getBytes()
  );
  var chunks = [];
  for (var off = 0; off < b64.length; off += 45000) chunks.push(b64.substring(off, off + 45000));
  return chunks;
}

// gzip นอก lock: client ใหม่ (มี base rev) เดา rev = max(now, base+1) แล้ว encode ไว้ก่อน — fast-forward ใช้ซ้ำได้ทันที
function progressPreEncode_(state) {
  if (state.rev === undefined || state.rev === null) return null;
  var rev = Math.max(Date.now(), (Number(state.rev) || 0) + 1);
  var stamped = {};
  for (var k in state) stamped[k] = state[k];
  stamped.rev = rev;
  stamped.timestamp = rev;
  return { rev: rev, chunks: progressEncode_(stamped) };
}

function saveProgressCore_(doc, email, subject, state, intent, pre) {
  var emailKey = progressEmailKey_(email);
  var sheet = getOrCreateProgressSheet(doc);
  var found = readProgressRow_(sheet, emailKey, subject);
  var answered = progressAnswered_(state);
  var overwrite = intent === 'overwrite';
  var legacy = state.rev === undefined || state.rev === null;
  if (!found && answered === 0 && !overwrite) return { result: 'success', rev: 0 };
  var stored = found ? found.rev : 0;
  var final = state;
  var merged = false;
  if (found && !overwrite) {
    var base = Number(state.rev) || 0;
    if (!legacy && base === stored) {
      final = state;
    } else if (answered === 0) {
      return { result: 'stale', rev: stored };
    } else if (legacy && !((Number(state.timestamp) || 0) > stored)) {
      return { result: 'stale', rev: stored };
    } else {
      var cloud = progressExpand_(progressReadState_(sheet, found.row));
      if (!progressMergeable_(state, cloud)) return { result: 'stale', rev: stored };
      final = progressMerge_(state, cloud);
      merged = true;
    }
  }
  var usePre = !merged && pre && pre.rev > stored;
  var rev = usePre ? pre.rev : Math.max(Date.now(), stored + 1);
  final.rev = rev;
  final.timestamp = rev;
  var rowVals = [emailKey, subject, rev].concat(usePre ? pre.chunks : progressEncode_(final));
  if (found) {
    var width = Math.max(sheet.getLastColumn(), rowVals.length);
    while (rowVals.length < width) rowVals.push('');
    sheet.getRange(found.row, 1, 1, width).setValues([rowVals]);
  } else {
    sheet.appendRow(rowVals);
  }
  return { result: merged ? 'merged' : 'success', rev: rev, state: final };
}

function cleanupSessionsByEmail(sheet, email) {
  var data = sheet.getDataRange().getValues();
  for (var i = data.length - 1; i >= 1; i--) {
    if (data[i][1] === email) {
      sessionCacheRemove_(data[i][0]);
      sheet.deleteRow(i + 1);
    }
  }
}

function cleanupExpiredSessions() {
  var ss = SpreadsheetApp.openById(SHEET_ID);
  var sheet = ss.getSheetByName("Sessions");
  if (!sheet) return;
  var data = sheet.getDataRange().getValues();
  var now = new Date();
  for (var i = data.length - 1; i >= 1; i--) {
    if (new Date(data[i][3]) < now) sheet.deleteRow(i + 1);
  }
}

// ติดตั้ง time-driven trigger รันทุกวัน ~ตี 2 (idempotent) — เว้นตี 3-6 ให้ batch jobs เดิม
// รันเองครั้งเดียวจาก Apps Script editor (ไม่เรียกอัตโนมัติตอนโหลด — เหมือน install*Trigger ตัวอื่น)
function installSessionCleanupTrigger() {
  var triggers = ScriptApp.getProjectTriggers();
  for (var i = 0; i < triggers.length; i++) {
    if (triggers[i].getHandlerFunction() === 'cleanupExpiredSessions') {
      ScriptApp.deleteTrigger(triggers[i]);
    }
  }
  ScriptApp.newTrigger('cleanupExpiredSessions').timeBased().everyDays(1).atHour(2).create();
  return 'installed';
}

function getOrCreateAnnouncementsSheet(ss) {
  var sheet = ss.getSheetByName("Announcements");
  if (!sheet) {
    sheet = ss.insertSheet("Announcements");
    sheet.appendRow(["Id", "Text", "Type", "Active", "Order"]);
    sheet.getRange(1, 1, 1, 5).setFontWeight("bold").setBackground("#d9ead3");
    // Add default values
    sheet.appendRow([
      "ANN_1", 
      "<strong><i class=\"fas fa-bullhorn\"></i> ยินดีต้อนรับสู่ MDKKUQUIZ!</strong> ระบบคลังข้อสอบและวิเคราะห์จุดอ่อนสำหรับเตรียมตัวสอบ", 
      "info", 
      "TRUE", 
      1
    ]);
    sheet.appendRow([
      "ANN_2", 
      "<strong style=\"color: #ea580c;\"><i class=\"fas fa-star\"></i> อัปเดตใหม่!</strong> ระบบแก้ไขข้อสอบ & Rich Explanation พร้อมระบบ AI Assistant เรียบร้อยแล้ว", 
      "warning", 
      "TRUE", 
      2
    ]);
  }
  return sheet;
}
