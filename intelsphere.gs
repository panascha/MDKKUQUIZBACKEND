// จำแนก provider จาก prefix ของ model ID — ทนต่อโมเดลใหม่ในตระกูลเดิมที่ KKU เพิ่มภายหลัง
function inferProviderFromModel(modelId) {
  if (/^claude-/i.test(modelId))                          return "Claude";
  if (/^deepseek-/i.test(modelId))                         return "Deepseek";
  if (/^gemini-/i.test(modelId))                           return "Gemini";
  if (/^llama-/i.test(modelId))                            return "Meta";
  if (/^minimax-/i.test(modelId))                          return "MiniMax";
  if (/^(mistral-|codestral-|devstral-)/i.test(modelId))   return "Mistral";
  if (/^kimi/i.test(modelId))                              return "MoonshotAI";
  if (/^nova-/i.test(modelId))                             return "Nova";
  if (/^gpt-/i.test(modelId))                              return "OpenAI";
  // KKU Local LLM (self-hosted): qwen3.8-27b + gemma4-* / medgemma* — ต้องอยู่ก่อนกฎ ^qwen (cloud qwen3.7-* ยังเป็น "Qwen")
  if (/^qwen3\.8-27b$/i.test(modelId) || /^(med)?gemma\d/i.test(modelId)) return "KKULocal";
  if (/^qwen/i.test(modelId))                              return "Qwen";
  if (/^grok-/i.test(modelId))                             return "xAI";
  if (/^glm-/i.test(modelId))                              return "ZAI";  // owned_by "Z.ai"
  if (/^sonar-/i.test(modelId))                            return "Perplexity"; // classified for display only — still excluded from rotation
  return null; // unrecognized prefix — log it, don't silently drop
}

// โมเดลไหน "อ่านรูปได้" — whitelist แบบอนุรักษ์นิยม (ไม่รู้จัก = ถือว่าอ่านไม่ได้)
// เจตนา: ยอมทิ้งรูปเงียบๆ ไม่ได้ ต้องรู้ให้แน่ว่าโมเดลเห็นรูปจริง มิฉะนั้นแจ้งนิสิตว่าไม่ได้ดูรูป
// probe 2026-11-29 (ภาพสีเขียว + สีแดง ตอบถูกทั้งคู่): deepseek-v4.1-flash-maas, gemma4-*, medgemma1.5-4b, qwen3.8-27b
// glm-5.2-maas ส่งภาพแล้วได้ 503 "Vertex AI is unavailable" สองครั้ง (text ปกติ) → ไม่อยู่ในลิสต์
function isVisionModel(modelId) {
  var m = String(modelId || "").toLowerCase();
  if (/^gemini-/.test(m)) return true;                 // Gemini ทุกตัวรับภาพ
  if (m === "deepseek-v4.1-flash-maas" || m === "qwen3.8-27b") return true;
  if (/^gemma4-/.test(m) || /^medgemma1\.5-/.test(m)) return true;
  if (/^claude-(3|opus|sonnet|haiku|[4-9])/.test(m)) return true;
  if (/^gpt-(4o|4\.|5)/.test(m)) return true;
  if (/^qwen.*(vl|omni)/.test(m)) return true;         // เฉพาะสาย VL เท่านั้น
  if (/^llama-.*(vision|scout)/.test(m)) return true;  // maverick ตัดออก: gateway คืน 200 แต่ body ไม่มี choices (ทดสอบ 2026-07-28)
  if (/^nova-(lite|pro|premier)/.test(m)) return true;
  if (/^pixtral/.test(m) || /^mistral-(small|medium|large)-2/.test(m)) return true;
  if (/^grok-(2-vision|4|vision)/.test(m)) return true;
  return false;
}

// หา key ของแถว Active แถวแรกเพื่อใช้ fetch catalog (catalog เป็น account-agnostic)
function getAnyActiveIntelSphereKeyForCatalogFetch() {
  var sheet = SpreadsheetApp.openById(SHEET_ID).getSheetByName(INTELSPHERE_SHEET_NAME);
  if (!sheet) return null;
  var data = sheet.getDataRange().getValues();
  if (data.length < 2) return null;
  var headers = data[0];
  var colKey = headers.indexOf("API_Key");
  var colStatus = headers.indexOf("Status");
  if (colKey < 0 || colStatus < 0) return null;
  for (var i = 1; i < data.length; i++) {
    if (data[i][colStatus] === "Active" && data[i][colKey]) return data[i][colKey];
  }
  return null;
}

// Live catalog จาก GET /models, cache 6 ชม. — fallback เป็น PROVIDER_MODELS_FALLBACK เมื่อ fetch ล้มเหลว
function getIntelSphereModelCatalog() {
  var cache = CacheService.getScriptCache();
  var cached = cache.get("intelsphere_catalog");
  if (cached) return JSON.parse(cached);

  var catalog = {};
  var unknownModels = [];

  try {
    var anyKey = getAnyActiveIntelSphereKeyForCatalogFetch();
    if (!anyKey) throw new Error("no active key available to fetch catalog");

    var response = UrlFetchApp.fetch("https://gen.ai.kku.ac.th/api/v1/models", {
      method: "get",
      headers: { "Authorization": "Bearer " + anyKey },
      muteHttpExceptions: true
    });
    if (response.getResponseCode() !== 200) throw new Error("catalog fetch HTTP " + response.getResponseCode());

    var body = JSON.parse(response.getContentText());
    body.data.forEach(function(m) {
      // ยืนยันกับ live response 2026-07-03: model ID อยู่ที่ m.id; m.owned_by = ชื่อ provider แบบ display
      // ("Meta AI","Nova (AWS)") ที่ไม่ตรง internal key — จึงจำแนกด้วย prefix ของ m.id แทน
      var modelId = m.id;
      var provider = inferProviderFromModel(modelId);
      if (!provider) { unknownModels.push(modelId); return; }
      if (!catalog[provider]) catalog[provider] = [];
      catalog[provider].push(modelId);
    });

    if (unknownModels.length > 0) {
      console.warn("[IntelSphere] Unclassified model IDs: " + unknownModels.join(", "));
    }
    if (Object.keys(catalog).length === 0) throw new Error("catalog parsed but empty — check response shape assumption");

  } catch (e) {
    console.warn("[IntelSphere] Live catalog fetch failed (" + e.message + ") — using fallback snapshot");
    var props = PropertiesService.getScriptProperties();
    var snap = props.getProperty("INTELSPHERE_CATALOG_SNAPSHOT");
    catalog = snap ? JSON.parse(snap) : PROVIDER_MODELS_FALLBACK;
  }

  cache.put("intelsphere_catalog", JSON.stringify(catalog), 21600);
  return catalog;
}

// ตรวจ key กับ IntelSphere จริงก่อนบันทึก — คืน 'valid' | 'invalid' | 'unavailable'
// GET /models ใช้ไม่ได้ (endpoint สาธารณะ ตอบ 200 แม้ไม่มี auth — ยืนยัน 2026-07-03) ต้องยิง chat 1 token แทน
// 401 "reached daily limit" = key จริงแต่โควต้าวันนี้หมด → ถือว่า valid (พรุ่งนี้ใช้ได้)
//
// Probe models come from a chain (one flagship per active provider, checked against the live catalog),
// not one hardcoded ID: a single retired probe model (deepseek-v4-pro, 2026-11) made every key
// 'unavailable' and the sweep silently no-op'd for the whole sheet.
//
// 401 ใดก็ตามที่ไม่ใช่ลายเซ็นเพิกถอนจริง "Invalid API key" → ลองโมเดลถัดไป; หมด chain → 'unavailable'
// เพราะผลสองอย่างนี้ไม่สมมาตร: 'unavailable' = ไม่แตะสถานะ (เสียแค่รอบ sweep),
// ส่วน 'invalid' = เขียนทับ sheet และตัด key ออกจาก pool ทั้ง tier 1 และ tier 2
var INTELSPHERE_VALIDATE_MAX_PROBES = 3;

function intelSphereProbeModels_(catalog) {
  var out = [];
  for (var i = 0; i < INTELSPHERE_PROVIDER_PRIORITY.length; i++) {
    var p = INTELSPHERE_PROVIDER_PRIORITY[i];
    var live = (catalog && catalog[p]) || [];
    var flagship = PROVIDER_MODEL_MAP[p];
    var pick = (flagship && (live.length === 0 || live.indexOf(flagship) >= 0)) ? flagship : live[0];
    if (pick && out.indexOf(pick) < 0) out.push(pick);
  }
  return out;
}

// pure: (HTTP code, body text) → 'valid' | 'invalid' | 'next'
function classifyIntelSphereProbe_(code, bodyText) {
  if (code === 200) return 'valid';
  if (code !== 401) return 'next';
  var errText = String(bodyText || "");
  try { var j = JSON.parse(errText); if (j && j.error) errText = typeof j.error === "string" ? j.error : JSON.stringify(j.error); } catch (e) {}
  if (errText.indexOf("reached daily limit") >= 0) return 'valid';
  // ลายเซ็นเดียวที่ยืนยันว่า key ถูกเพิกถอน—gateway ตอบ {"error":"Invalid API key"} ตอนไม่ส่ง auth
  if (errText.indexOf("Invalid API key") >= 0) return 'invalid';
  return 'next';
}

function validateIntelSphereKeyLive(apiKey) {
  var models;
  try { models = intelSphereProbeModels_(getIntelSphereModelCatalog()); }
  catch (eCat) { models = intelSphereProbeModels_(PROVIDER_MODELS_FALLBACK); }
  models = models.slice(0, INTELSPHERE_VALIDATE_MAX_PROBES);

  for (var i = 0; i < models.length; i++) {
    try {
      var resp = UrlFetchApp.fetch(INTELSPHERE_ENDPOINT, {
        method: "post",
        contentType: "application/json",
        headers: { "Authorization": "Bearer " + apiKey },
        payload: JSON.stringify({ model: models[i], messages: [{ role: "user", content: "hi" }], max_tokens: 1 }),
        muteHttpExceptions: true
      });
      var verdict = classifyIntelSphereProbe_(resp.getResponseCode(), resp.getContentText());
      if (verdict !== 'next') return verdict;
    } catch (e3) { /* network error on this model → try next */ }
  }
  return 'unavailable';
}

// ── Daily key sweep: probe key ทุกใบใน IntelSphere_Keys ด้วย validateIntelSphereKeyLive ──
// Active → probe 'invalid' → mark Invalid (จับ key ถูกเพิกถอนก่อนชน traffic จริง)
// Invalid → probe 'valid' → คืน Active (แก้ false positive จาก 401 ตอน traffic)
// 'unavailable' = endpoint/catalog ขัดข้อง ไม่ใช่ตัว key → ไม่แตะสถานะ; สถานะ manual อื่นๆ ไม่ยุ่ง
function runIntelSphereKeySweep() {
  var sheet = SpreadsheetApp.openById(SHEET_ID).getSheetByName(INTELSPHERE_SHEET_NAME);
  if (!sheet) { console.warn("[keySweep] ไม่พบ sheet " + INTELSPHERE_SHEET_NAME); return { checked: 0, changed: 0 }; }

  var data = sheet.getDataRange().getValues();
  var headers = data[0];
  var colKey = headers.indexOf("API_Key");
  var colStatus = headers.indexOf("Status");
  var colDonor = headers.indexOf("Donor_Name");

  var checked = 0, changed = 0;
  for (var i = 1; i < data.length; i++) {
    var key = String(data[i][colKey] || "").trim();
    var status = data[i][colStatus];
    if (!key) continue;
    if (status !== "Active" && status !== "Invalid") continue;

    var verdict = validateIntelSphereKeyLive(key);
    checked++;
    if (verdict === 'unavailable') continue;

    var want = (verdict === 'valid') ? "Active" : "Invalid";
    if (want !== status) {
      sheet.getRange(i + 1, colStatus + 1).setValue(want);
      changed++;
      console.warn("[keySweep] row " + (i + 1) + " (" + (colDonor >= 0 ? data[i][colDonor] : "?") + "): " + status + " → " + want);
    }
  }
  SpreadsheetApp.flush();
  console.log("[keySweep] checked=" + checked + " changed=" + changed);
  return { checked: checked, changed: changed };
}

// ติดตั้ง time-driven trigger รันทุกวัน ~ตี 5 (idempotent) — เว้นตี 3-4 ให้ batch jobs เดิม
function installKeySweepTrigger() {
  var triggers = ScriptApp.getProjectTriggers();
  for (var i = 0; i < triggers.length; i++) {
    if (triggers[i].getHandlerFunction() === 'runIntelSphereKeySweep') ScriptApp.deleteTrigger(triggers[i]);
  }
  ScriptApp.newTrigger('runIntelSphereKeySweep').timeBased().everyDays(1).atHour(5).create();
  return 'installed';
}

// ── Daily unconditional quota reset (ไม่พึ่ง traffic) ──
// getActiveIntelSphereKey() ด้านล่างมี lazy reset ต่อแถวอยู่แล้ว แต่ทำงานเฉพาะตอนมีอะไรเรียกเข้ามา
// (chatbot หรือ agentQuery) — วันที่ไม่มี traffic เข้า GAS เลย (เช่น router tier 1 local-direct
// ข้าม GAS ไปเรียก provider ตรง) โควต้าจะไม่ reset จนกว่าจะมี call จริงเข้ามาก่อน
// ฟังก์ชันนี้ทำ reset แบบ unconditional จาก trigger รายวัน — เกณฑ์เดียวกับ lazy reset:
// แถว Active ที่ Last_Reset_Date ไม่ตรงวันนี้ (Asia/Bangkok) → เติม {Provider}_Remaining
// กลับเป็น INTELSPHERE_LIMITS แล้วเซ็ต Last_Reset_Date = วันนี้ แถวที่ reset ไปแล้ว (จาก cron
// หรือจาก traffic จริง) ถูกข้าม — เกณฑ์คือ Last_Reset_Date ไม่ใช่ว่าฟังก์ชันไหนเป็นคนรัน
// ── IntelSphere model auto-sync (§intelsphere-sync) ──
// ดึง /models → diff กับ snapshot เดิมใน PropertiesService → เซฟ snapshot ล่าสุด + อัปเดต cache
// รันจาก runIntelSphereDailyReset ก่อน daily quota reset — ล้มได้ไม่ block (ลองใหม่พรุ่งนี้)
function syncIntelSphereModels() {
  var anyKey = getAnyActiveIntelSphereKeyForCatalogFetch();
  if (!anyKey) {
    console.warn("[IntelSphereSync] ไม่มี active key สำหรับดึง models");
    return { ok: false, error: "no_active_key" };
  }

  var response;
  try {
    response = UrlFetchApp.fetch("https://gen.ai.kku.ac.th/api/v1/models", {
      method: "get",
      headers: { "Authorization": "Bearer " + anyKey },
      muteHttpExceptions: true
    });
  } catch (e) {
    console.warn("[IntelSphereSync] Network fail: " + e.message);
    return { ok: false, error: e.message };
  }

  if (response.getResponseCode() !== 200) {
    console.warn("[IntelSphereSync] HTTP " + response.getResponseCode());
    return { ok: false, error: "HTTP " + response.getResponseCode() };
  }

  var body = JSON.parse(response.getContentText());
  var liveList = body.data || [];
  var newCatalog = {};
  var allModelIds = [];

  liveList.forEach(function(m) {
    var modelId = String(m.id || "").trim();
    if (!modelId) return;
    allModelIds.push(modelId);
    var provider = inferProviderFromModel(modelId);
    if (!provider) return;
    if (!newCatalog[provider]) newCatalog[provider] = [];
    newCatalog[provider].push(modelId);
  });

  // อ่าน snapshot เดิมใน PropertiesService มาหา diff
  var props = PropertiesService.getScriptProperties();
  var prevSnapshotJson = props.getProperty("INTELSPHERE_CATALOG_SNAPSHOT");
  var prevCatalog = prevSnapshotJson ? JSON.parse(prevSnapshotJson) : {};

  var added = [];
  var removed = [];
  var prevAllIds = [];
  Object.keys(prevCatalog).forEach(function(p) {
    prevAllIds = prevAllIds.concat(prevCatalog[p]);
  });

  allModelIds.forEach(function(id) {
    if (prevAllIds.indexOf(id) < 0) added.push(id);
  });
  prevAllIds.forEach(function(id) {
    if (allModelIds.indexOf(id) < 0) removed.push(id);
  });

  // บันทึก snapshot ล่าสุด + อัปเดต cache ทันที
  props.setProperty("INTELSPHERE_CATALOG_SNAPSHOT", JSON.stringify(newCatalog));
  props.setProperty("INTELSPHERE_MODELS_LAST_SYNC", new Date().toISOString());
  CacheService.getScriptCache().put("intelsphere_catalog", JSON.stringify(newCatalog), 21600);

  if (added.length > 0 || removed.length > 0) {
    console.log("[IntelSphereSync] โมเดลเปลี่ยน! เพิ่ม: [" + added.join(", ") + "] | ตัดออก: [" + removed.join(", ") + "]");
    try {
      writeAdminLog("SYSTEM", "SYSTEM", "AI", "INTELSPHERE_MODEL_SYNC", "IntelSphere",
        "Sync models: +" + added.length + " / -" + removed.length,
        removed.join(","), added.join(","), "");
    } catch (logErr) {}
  } else {
    console.log("[IntelSphereSync] Models เหมือนเดิม ไม่มีการเปลี่ยนแปลง (รวม " + allModelIds.length + " ตัว)");
  }

  return { ok: true, count: allModelIds.length, added: added, removed: removed, catalog: newCatalog };
}

function runIntelSphereDailyReset() {
  // 1. Sync models ก่อน reset quota — ล้มแล้วไม่ block
  try { syncIntelSphereModels(); } catch (e) { console.warn("[IntelSphereReset] model sync fail: " + e.message); }
  // provider ใหม่ใน PRIORITY (เช่น ZAI) ได้คอลัมน์ {p}_Remaining อัตโนมัติ — cron รันเดี่ยว ไม่ race แบบ request path
  try { ensureIntelSphereProviderColumns(); } catch (e) { console.warn("[IntelSphereReset] column provision fail: " + e.message); }

  var sheet = SpreadsheetApp.openById(SHEET_ID).getSheetByName(INTELSPHERE_SHEET_NAME);
  if (!sheet) { console.warn("[intelSphereReset] ไม่พบ sheet " + INTELSPHERE_SHEET_NAME); return { checked: 0, reset: 0 }; }

  var data = sheet.getDataRange().getValues();
  var headers = data[0];
  var colStatus = headers.indexOf("Status");
  var colLastReset = headers.indexOf("Last_Reset_Date");
  if (colStatus < 0 || colLastReset < 0) {
    console.warn("[intelSphereReset] ไม่พบคอลัมน์ Status/Last_Reset_Date");
    return { checked: 0, reset: 0 };
  }

  var tz = "Asia/Bangkok"; // อย่าใช้ timezone ของ script (อาจเป็น UTC — reset ช้า 7 ชม.)
  var todayStr = Utilities.formatDate(new Date(), tz, "yyyy-MM-dd");

  var checked = 0, reset = 0;
  for (var i = 1; i < data.length; i++) {
    var row = data[i];
    if (row[colStatus] !== "Active") continue;
    checked++;

    var lastResetStr = row[colLastReset]
      ? Utilities.formatDate(new Date(row[colLastReset]), tz, "yyyy-MM-dd") : "";
    if (lastResetStr === todayStr) continue;

    (function(rowIndex) {
      aiSheetRetry_(function() {
        for (var p = 0; p < INTELSPHERE_PROVIDER_PRIORITY.length; p++) {
          var provider = INTELSPHERE_PROVIDER_PRIORITY[p];
          var rc = headers.indexOf(provider + "_Remaining");
          if (rc >= 0) sheet.getRange(rowIndex + 1, rc + 1).setValue(INTELSPHERE_LIMITS[provider]);
        }
        sheet.getRange(rowIndex + 1, colLastReset + 1).setValue(todayStr);
      });
    })(i);
    reset++;
  }
  if (reset) SpreadsheetApp.flush();
  console.log("[intelSphereReset] checked=" + checked + " reset=" + reset);
  return { checked: checked, reset: reset };
}

// ติดตั้ง time-driven trigger รันทุกวัน ~ตี 5 (idempotent) — คนละ handler จาก runIntelSphereKeySweep
// ที่ตั้งไว้ตี 5 เหมือนกัน ก็รันแยกกันได้ปกติ ไม่ชนกัน (คนละ trigger, คนละ execution)
function installIntelSphereResetTrigger() {
  var triggers = ScriptApp.getProjectTriggers();
  for (var i = 0; i < triggers.length; i++) {
    if (triggers[i].getHandlerFunction() === 'runIntelSphereDailyReset') ScriptApp.deleteTrigger(triggers[i]);
  }
  ScriptApp.newTrigger('runIntelSphereDailyReset').timeBased().everyDays(1).atHour(5).create();
  return 'installed';
}

// เลือก (key, provider) ที่ยังมีโควต้า — weighted-random ตาม remaining tokens
// (กับ key เดียวในระบบ พฤติกรรมเทียบเท่า top-down scan; รองรับหลาย key อัตโนมัติเมื่อมีผู้บริจาคเพิ่ม)
// reservedKeySet: ชุดของ API_Key ที่ห้ามใช้ (จองไว้ให้ public) — {} = ไม่มี reserve
function getActiveIntelSphereKey(requestedProvider, reservedKeySet) {
  reservedKeySet = reservedKeySet || {};
  var ss = SpreadsheetApp.openById(SHEET_ID);
  var sheet = ss.getSheetByName(INTELSPHERE_SHEET_NAME);
  if (!sheet) throw new Error("ไม่พบ sheet IntelSphere_Keys — ตรวจสอบชื่อ sheet");

  var data = sheet.getDataRange().getValues();
  var headers = data[0];
  var colKey = headers.indexOf("API_Key");
  var colStatus = headers.indexOf("Status");
  var colLastReset = headers.indexOf("Last_Reset_Date");

  var tz = "Asia/Bangkok"; // hardcoded — อย่าใช้ timezone ของ account เจ้าของ script (อาจเป็น UTC ทำให้ reset ช้า 7 ชม.)
  var todayStr = Utilities.formatDate(new Date(), tz, "yyyy-MM-dd");

  // 1. Per-row daily reset แล้วรวบรวมทุก (key, provider) pair ที่โควต้าเหลือเกิน floor
  var candidates = [];
  for (var i = 1; i < data.length; i++) {
    var row = data[i];
    if (row[colStatus] !== "Active") continue;

    var lastResetStr = row[colLastReset]
      ? Utilities.formatDate(new Date(row[colLastReset]), tz, "yyyy-MM-dd") : "";
    if (lastResetStr !== todayStr) {
      for (var r = 0; r < INTELSPHERE_PROVIDER_PRIORITY.length; r++) {
        var pr = INTELSPHERE_PROVIDER_PRIORITY[r];
        var rc = headers.indexOf(pr + "_Remaining");
        if (rc >= 0) sheet.getRange(i + 1, rc + 1).setValue(INTELSPHERE_LIMITS[pr]);
      }
      sheet.getRange(i + 1, colLastReset + 1).setValue(todayStr);
      SpreadsheetApp.flush();
      data = sheet.getDataRange().getValues();
      row = data[i];
    }

    var keyId = String(row[colKey] || "").trim();
    if (reservedKeySet[keyId]) continue; // จองไว้ให้ public — agentQuery ห้ามใช้

    for (var j = 0; j < INTELSPHERE_PROVIDER_PRIORITY.length; j++) {
      var provider = INTELSPHERE_PROVIDER_PRIORITY[j];
      var remCol = headers.indexOf(provider + "_Remaining");
      if (remCol < 0) continue; // header หาย/พิมพ์ผิด — provider นั้นหลุดจาก rotation เงียบๆ ตรวจตอน seed sheet
      var remaining = Number(row[remCol]);
      var floor = INTELSPHERE_LIMITS[provider] * INTELSPHERE_QUOTA_FLOOR;
      if (isNaN(remaining) || remaining <= floor) continue;
      candidates.push({
        key: row[colKey], provider: provider, rowIndex: i + 1,
        remaining: remaining, remainingCol: remCol + 1
      });
    }
  }
  // 1b. ข้าม (key, provider) ที่เพิ่งโดน 429 (cooldown ใน CacheService) — อ่านทีเดียวด้วย getAll
  // cache ล่ม → ไม่กรอง (ดีกว่าทำ request ล้ม)
  if (candidates.length > 0) {
    try {
      var coolKeys = candidates.map(intelSphere429CacheKey_);
      var cooling = CacheService.getScriptCache().getAll(coolKeys) || {};
      candidates = candidates.filter(function(c, idx) { return !cooling[coolKeys[idx]]; });
    } catch (eCache) { console.warn("[IntelSphere] 429 cooldown read failed: " + eCache.message); }
  }
  if (candidates.length === 0) return null; // ไม่มี key ที่ใช้ได้เลย

  // 2. เคารพ provider ที่นิสิตเลือกถ้ายังมีโควต้า ไม่งั้น draw จาก pool ทั้งหมด
  var pool = candidates;
  if (requestedProvider) {
    var preferred = candidates.filter(function(c) { return c.provider === requestedProvider; });
    if (preferred.length > 0) pool = preferred;
  }

  // 3. Weighted-random pick, weight = remaining tokens
  var total = pool.reduce(function(s, c) { return s + c.remaining; }, 0);
  var dart = Math.random() * total;
  for (var k = 0; k < pool.length; k++) {
    dart -= pool[k].remaining;
    if (dart <= 0) return pool[k];
  }
  return pool[pool.length - 1]; // float-rounding safety
}

// cache key ห้ามมี API key ดิบ → ใช้ md5
function intelSphere429CacheKey_(c) {
  var d = Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, String(c.key), Utilities.Charset.UTF_8);
  var hex = "";
  for (var i = 0; i < d.length; i++) hex += ("0" + (d[i] & 0xff).toString(16)).slice(-2);
  return "is429_" + hex + "_" + c.provider;
}

// error text ของ gateway: { error: "..." } หรือ { error: { message } } หรือ non-JSON
function intelSphereErrText_(response) {
  var raw = response.getContentText();
  try {
    var err = JSON.parse(raw).error;
    if (err && typeof err === "object") err = err.message;
    return String(err || raw);
  } catch (e) { return raw; }
}

function intelSphereRetryAfterSec_(response) {
  var h = (typeof response.getAllHeaders === "function") ? response.getAllHeaders() : {};
  for (var name in h) {
    if (name.toLowerCase() === "retry-after") {
      var n = parseInt(h[name], 10);
      if (n > 0) return Math.min(Math.max(n, 30), 300);
    }
  }
  return 60;
}

// ยิงคำถามไป IntelSphere พร้อม rotation: quota-exhausted → provider ถัดไป, invalid key → key ถัดไป
// imageUrls (optional): array ของ URL รูปสาธารณะ (lh3.googleusercontent.com จาก transformUrl)
//   มีรูป → ส่ง content เป็น array แบบ OpenAI multimodal; ไม่มี → ส่ง string เหมือนเดิม (ผู้เรียกเดิมไม่กระทบ)
//   ยังไม่ได้ยืนยันว่า gateway รองรับ content-array — ถ้า 400 จะ retry ซ้ำแบบ text-only อัตโนมัติ
//   แล้วคืน imagesSent:false เพื่อให้ frontend บอกนิสิตตรงๆ ว่า AI ไม่ได้เห็นรูป
// opts.strict (verify solvers): the answer must come from requestedModel itself — another key of the
//   same provider is fine, but no provider rotation, no flagship swap on "Invalid model", no legacy
//   Gemini pool. Throws instead, so the caller's own fallback chain decides and servedModel never lies.
function executeChatbotQuery(prompt, requestedModel, attempt, maxTokens, imageUrls, opts) {
  attempt = attempt || 1;
  opts = opts || {};
  var strict = !!opts.strict;
  if (attempt > INTELSPHERE_MAX_ATTEMPTS) throw new Error("ขออภัย ระบบ AI ไม่พร้อมใช้งานชั่วคราว กรุณาลองใหม่ในอีกสักครู่");
  // rotation ข้าม provider ได้หลายรอบ แต่ละรอบยิง UrlFetchApp จริง — ถ้างบ execution ใกล้หมด
  // ต้องหยุดเองก่อน ไม่งั้นโดน GAS ตัดที่ 6 นาที (execution ค้างเป็น Failed/Timed Out นิสิตไม่ได้คำตอบ)
  if (attempt > 1 && execBudgetExhausted_()) {
    throw new Error("ระบบ AI ใช้เวลานานเกินกำหนด กรุณาลองใหม่อีกครั้ง");
  }

  var requestedProvider = inferProviderFromModel(requestedModel);
  if (!requestedProvider) throw new Error("ไม่รู้จักโมเดลนี้ กรุณาเลือกโมเดลใหม่จากรายการ");
  if (requestedProvider === "Perplexity") throw new Error("โมเดลนี้ยังไม่พร้อมใช้งานในระบบ กรุณาเลือกโมเดลอื่น");

  var keyObj = getActiveIntelSphereKey(requestedProvider);

  if (strict && (!keyObj || keyObj.provider !== requestedProvider)) {
    throw new Error("strict: no " + requestedProvider + " quota for " + requestedModel);
  }

  if (!keyObj) {
    // Legacy fallback: ใช้ Gemini pool เดิมถ้า IntelSphere หมดทุก key
    if (typeof getAvailableAIKey === "function" && typeof callGeminiAI === "function") {
      // chatbot tier เดียวกับ askAIExpert → ปักหมุด flash-lite (RPD 500) ให้ตรงกัน
      var fallbackKey = getAvailableAIKey("Gemini", "gemini-3.5-flash-lite");
      if (!fallbackKey) throw new Error("โควต้า AI หมดแล้วสำหรับวันนี้ กรุณารอจนถึงเที่ยงคืนเพื่อรีเซ็ตโควต้า");
      // callGeminiAI รับ prompt เป็น string เท่านั้น → รูปหลุดแน่นอน ต้องบอก frontend
      return {
        content: callGeminiAI(prompt, fallbackKey, null), servedModel: "gemini (legacy pool)", switched: true,
        imagesSent: false
      };
    }
    throw new Error("โควต้า AI หมดแล้วสำหรับวันนี้ กรุณารอจนถึงเที่ยงคืนเพื่อรีเซ็ตโควต้า");
  }

  // ใช้โมเดลที่นิสิตเลือกเป๊ะๆ ถ้า rotation ยังอยู่ provider เดิม
  // ถ้า rotation ย้าย provider เราไม่รู้ว่านิสิตอยากได้โมเดลไหนของเจ้านั้น — ใช้ flagship
  var actualModel = (keyObj.provider === requestedProvider) ? requestedModel : PROVIDER_MODEL_MAP[keyObj.provider];
  var switched = (actualModel !== requestedModel);

  // รูปจะถูกส่งจริงก็ต่อเมื่อโมเดลที่ยิงจริงอยู่ใน whitelist vision เท่านั้น
  // rotation อาจสลับไป provider อื่น (actualModel เปลี่ยน) → โมเดลปลายทางอาจอ่านรูปไม่ได้
  // ยอมทิ้งรูปแล้วแจ้งนิสิต ดีกว่าให้ AI ตอบมั่นใจทั้งที่ไม่เคยเห็นรูป (โจทย์แพทย์ = อันตราย)
  var wantImages = !!(imageUrls && imageUrls.length);
  var sendImages = wantImages && isVisionModel(actualModel);
  // opts.requireImages (verify): never answer blind — throw so the caller's chain moves to a vision model
  if (opts.requireImages && wantImages && !sendImages) throw new Error("strict: " + actualModel + " cannot read images");

  var msgContent = prompt;
  if (sendImages) {
    msgContent = [{ type: "text", text: prompt }];
    imageUrls.forEach(function (u) { msgContent.push({ type: "image_url", image_url: { url: u } }); });
  }

  // maxTokens optional (default 8192 — รองรับ Thai Unicode overhead + reasoning/thinking tokens)
  var payload = { model: actualModel, messages: [{ role: "user", content: msgContent }], max_tokens: maxTokens || 8192, temperature: 0.3 };
  var options = {
    method: "post", contentType: "application/json",
    headers: { "Authorization": "Bearer " + keyObj.key },
    payload: JSON.stringify(payload), muteHttpExceptions: true
  };

  var response = UrlFetchApp.fetch(INTELSPHERE_ENDPOINT, options);
  var code = response.getResponseCode();

  if (code === 200) {
    var body;
    try { body = JSON.parse(response.getContentText()); }
    catch (parseErr) { throw new Error("เกิดข้อผิดพลาดในการอ่านคำตอบจาก AI API กรุณาลองใหม่อีกครั้ง"); }

    var ss = SpreadsheetApp.openById(SHEET_ID);
    var sheet = ss.getSheetByName(INTELSPHERE_SHEET_NAME);
    var headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
    sheet.getRange(keyObj.rowIndex, headers.indexOf("Last_Used") + 1).setValue(new Date());
    if (body.model_quota && typeof body.model_quota.daily_remaining_tokens === "number") {
      sheet.getRange(keyObj.rowIndex, keyObj.remainingCol).setValue(body.model_quota.daily_remaining_tokens);
    }

    // Guard: gateway คืน 200 แต่ body.choices หาย (เช่น llama-4-maverick+รูป) → retry text-only
    if (!body.choices || !body.choices[0]) {
      if (sendImages) {
        if (opts.requireImages) throw new Error("strict: no choices for image request on " + actualModel);
        console.warn("[IntelSphere] 200 without choices on multimodal — retrying text-only: " + actualModel);
        var textOnly = executeChatbotQuery(prompt, requestedModel, attempt, maxTokens, null, opts);
        textOnly.imagesSent = false;
        return textOnly;
      }
      throw new Error("เกิดข้อผิดพลาดในการอ่านคำตอบจาก AI API กรุณาลองใหม่อีกครั้ง");
    }

    // imagesSent เป็น "คำยืนยันเชิงบวก" ไม่ใช่ flag บอกความผิดพลาด
    // frontend เตือนนิสิตเมื่อ "ไม่มี" ค่านี้ → backend เวอร์ชันเก่าที่ไม่รู้จักรูปก็ยังเตือนถูก (fail-safe)
    var finishReason = (body.choices[0].finish_reason) || null;
    return { content: body.choices[0].message.content, servedModel: actualModel, switched: switched, imagesSent: sendImages, finishReason: finishReason };
  }

  if (code === 401) {
    var errText = intelSphereErrText_(response);

    var ss2 = SpreadsheetApp.openById(SHEET_ID);
    var sheet2 = ss2.getSheetByName(INTELSPHERE_SHEET_NAME);
    var headers2 = sheet2.getRange(1, 1, 1, sheet2.getLastColumn()).getValues()[0];

    if (errText.indexOf("reached daily limit") >= 0) {
      // Quota หมดของ provider นี้ — zero column แล้ว rotate ต่อ (ไม่แตะ Status)
      sheet2.getRange(keyObj.rowIndex, keyObj.remainingCol).setValue(0);
      SpreadsheetApp.flush();
      return executeChatbotQuery(prompt, requestedModel, attempt + 1, maxTokens, imageUrls, opts);
    }

    if (errText.indexOf("Invalid model") >= 0) {
      // Catalog drift — bust cache แล้ว retry ด้วย flagship ของ provider เดิม (ไม่แตะ donor key)
      CacheService.getScriptCache().remove("intelsphere_catalog");
      console.warn("[IntelSphere] Invalid model at request time: " + actualModel + " — catalog cache cleared");
      if (strict) throw new Error("strict: invalid model " + actualModel);
      if (actualModel !== PROVIDER_MODEL_MAP[keyObj.provider]) {
        return executeChatbotQuery(prompt, PROVIDER_MODEL_MAP[keyObj.provider], attempt + 1, maxTokens, imageUrls, opts);
      }
      throw new Error("เกิดข้อผิดพลาดในการตั้งค่าโมเดล AI กรุณาแจ้งทีม IT");
    }

    // ลายเซ็นเดียวที่ยืนยันว่า key ถูกเพิกถอนจริง—401 อื่นๆ ไม่แตะ Status (เสียแค่รอบนี้, ไม่ตัด key ดีออกจาก pool — เทียบ runIntelSphereKeySweep)
    if (errText.indexOf("Invalid API key") >= 0) {
      sheet2.getRange(keyObj.rowIndex, headers2.indexOf("Status") + 1).setValue("Invalid");
      SpreadsheetApp.flush();
    }
    return executeChatbotQuery(prompt, requestedModel, attempt + 1, maxTokens, imageUrls, opts);
  }

  if (code === 400) {
    // gateway อาจไม่รองรับ content-array (ยังไม่เคยยืนยัน) → ลองใหม่แบบ text-only ครั้งเดียว
    // ไม่นับ attempt เพิ่ม เพราะไม่ได้เปลี่ยน key/provider แค่ถอดรูปออก
    if (sendImages) {
      if (opts.requireImages) throw new Error("strict: gateway rejected image request on " + actualModel);
      console.warn("[IntelSphere] 400 with multimodal content — retrying text-only for model " + actualModel);
      var textOnly = executeChatbotQuery(prompt, requestedModel, attempt, maxTokens, null, opts);
      textOnly.imagesSent = false;
      return textOnly;
    }
    throw new Error("เกิดข้อผิดพลาดในการส่งคำขอ กรุณาลองใหม่อีกครั้ง");
  }

  if (code === 429) {
    var errText429 = intelSphereErrText_(response);
    var retrySec = intelSphereRetryAfterSec_(response);
    console.warn("[IntelSphere] 429 model=" + actualModel + " provider=" + keyObj.provider +
      " key=…" + String(keyObj.key).slice(-4) + " retryAfter=" + retrySec + "s body=" + errText429.slice(0, 300));
    if (errText429.indexOf("reached daily limit") >= 0) {
      SpreadsheetApp.openById(SHEET_ID).getSheetByName(INTELSPHERE_SHEET_NAME)
        .getRange(keyObj.rowIndex, keyObj.remainingCol).setValue(0);
      SpreadsheetApp.flush();
    } else {
      try { CacheService.getScriptCache().put(intelSphere429CacheKey_(keyObj), "1", retrySec); }
      catch (eCache) { console.warn("[IntelSphere] 429 cooldown write failed: " + eCache.message); }
    }
    try {
      return executeChatbotQuery(prompt, requestedModel, attempt + 1, maxTokens, imageUrls, opts);
    } catch (e429) {
      if (strict && e429.message.indexOf("strict: no ") === 0) {
        throw new Error("strict: HTTP 429 on " + actualModel + " (no other " + keyObj.provider + " key)");
      }
      throw e429;
    }
  }

  // 500/503/gateway — ไม่พยายาม JSON.parse body ที่อาจไม่ใช่ JSON
  throw new Error("เกิดข้อผิดพลาดจาก AI API (HTTP " + code + ") กรุณาลองใหม่อีกครั้ง");
}

// ==== agentQuery: เสิร์ฟ claude-kkuintelsphere-router (Claude Code fallback proxy) ====

var AGENT_QUERY_OWNER_SECRET_HASH_PROP = 'AGENT_QUERY_OWNER_SECRET_HASH';

// Non-expiring owner auth for agentQuery. Only the SHA-256 hash is stored in
// Script Properties — the plaintext secret lives only in the proxy owner's
// localhost config.local.json. Returns true iff the presented secret matches.
function verifyAgentQueryOwnerSecret(secret) {
  if (!secret) return false;
  var stored = PropertiesService.getScriptProperties().getProperty(AGENT_QUERY_OWNER_SECRET_HASH_PROP);
  if (!stored) return false;
  var got = hashPasswordInternal(String(secret));
  // constant-time-ish compare (avoid early-exit length/char leaks)
  if (got.length !== stored.length) return false;
  var diff = 0;
  for (var i = 0; i < got.length; i++) diff |= got.charCodeAt(i) ^ stored.charCodeAt(i);
  return diff === 0;
}

// One-off setup: run this once in the Apps Script editor. It mints a random
// secret, stores only its hash, and logs the plaintext ONCE — copy that into
// the proxy's config.local.json (gas.ownerSecret), then clear the execution log.
// Re-running rotates the secret (invalidates the old one).
function generateAgentQueryOwnerSecret() {
  var secret = Utilities.getUuid().replace(/-/g, '') + Utilities.getUuid().replace(/-/g, '');
  PropertiesService.getScriptProperties().setProperty(
    AGENT_QUERY_OWNER_SECRET_HASH_PROP, hashPasswordInternal(secret)
  );
  Logger.log('AGENT_QUERY OWNER SECRET (paste into config.local.json gas.ownerSecret; shown once):\n' + secret);
  return secret;
}

// Priority สำหรับ Agent Query: ดัน Gemini ขึ้นมาเป็นอันดับแรกสุดเพื่อให้ถูกใช้งานก่อนตัวอื่น
// Active providers only (2026-11-29) — dormant ones have no PROVIDER_MODEL_MAP entry, so pickAgentModel would return undefined for them.
var AGENT_QUERY_PROVIDER_PRIORITY = ["Deepseek", "Gemini", "xAI", "ZAI", "KKULocal"];
var AGENT_QUERY_MAX_OUTPUT_TOKENS = 8192; // Claude Code ส่ง max_tokens สูง (เช่น 32000) — clamp กัน 400 จาก provider ที่ cap ต่ำกว่า
// Context window โดยประมาณ (tokens) ของ flagship ต่อ provider — ตัวเลข conservative, ปรับเมื่อ KKU เปลี่ยนรุ่น
var AGENT_PROVIDER_CONTEXT = { "Claude": 200000, "Deepseek": 128000, "Gemini": 1000000, "Nova": 200000, "xAI": 256000, "ZAI": 128000, "Qwen": 131072, "OpenAI": 128000, "MiniMax": 128000, "MoonshotAI": 128000, "Meta": 128000, "Mistral": 128000, "KKULocal": 131072 };
// Overflow tier: เอา Gemini ออกจากกลุ่ม Overflow เพื่อไม่ให้ระบบมองว่าเป็นแค่ตัวสำรองท้ายแถว
var AGENT_QUERY_OVERFLOW_PROVIDERS = { "xAI": true, "ZAI": true, "Nova": true, "MiniMax": true };
// เจ้าที่ hand-write pseudo tool call เป็น plain text (เช่น "[terminal(command=...)]") แทนที่จะ emit
// structured tool_calls JSON — router (formatOpenAIToAnthropic) อ่านไม่ออก tool เลยเงียบไม่ยิง.
// ตัดออกจาก chain เฉพาะตอน request มี tools schema. Meta/llama-4-maverick เป็นเจ้าที่รู้ว่าทำแบบนี้.
// Mirror SUPPORTS_NATIVE_TOOLS ใน router localPool.ts — ไม่มีใน map = default รองรับ (true).
var AGENT_QUERY_TOOL_INCAPABLE_PROVIDERS = { "Meta": true };
// โมเดลเฉพาะ agentQuery ต่อ overflow provider — override PROVIDER_MODEL_MAP โดยไม่แตะ path ของ chatbot นิสิต
// Gemini: 3.5-flash → 3.6-flash 2026-07-26 (live catalog ยืนยันว่ารับทั้งคู่) — tier นี้ถือโควต้าเหลือมากสุด
// (~4.87M) แต่ serve 0 req; override ตัวนี้คือค่าที่ pickAgentModel ใช้จริง ไม่ใช่ PROVIDER_MODEL_MAP.Gemini
// 2026-12-10: gemini-4-argon ถูกถอน (403 billing 12-06 → 404 model_not_found) — IntelSphere เหลือแค่ 3.8-flash
var AGENT_QUERY_MODEL_OVERRIDE = { "Gemini": "gemini-3.8-flash", "xAI": "grok-4.7" };
// จอง key ไว้สำหรับผู้ใช้สาธารณะ — agentQuery (owner proxy) จะไม่ใช้ key ที่มีโควต้าคงเหลือรวมมากที่สุด N อันดับแรก
// (key = 1 API_Key ใช้ได้ทุก provider → reserve ทั้ง key ไม่ใช่แยก provider)
var AGENT_QUERY_KEY_RESERVE_COUNT = 1;
// จอง Gemini key ใน AI_Config ไว้ให้ผู้ใช้สาธารณะ (converter/นิสิต) เพิ่มจากที่จองใน IntelSphere_Keys —
// agentQuery จะไม่แตะ key ที่มีโควต้าคงเหลือรวมมากที่สุด N อันดับแรก; มี key เดียว = agentQuery ไม่ได้ Gemini tier (ตั้งใจ)
var AGENT_QUERY_GEMINI_KEY_RESERVE_COUNT = 1;

// รวมโควต้าคงเหลือรายวันต่อ provider (ทุก donor key ที่ Active) — ใช้จัดลำดับ chain แบบ load-balance
// นับเฉพาะ key ที่เกิน quota floor (เกณฑ์เดียวกับ getActiveIntelSphereKey) — ต่ำกว่า floor คือ serve ไม่ได้จริง
// reserveCount > 0 → ข้าม key ที่มี totalRemaining มากที่สุด N อันดับแรก (จองไว้ให้ public) — ใช้เฉพาะ agentQuery
// ข้อจำกัดที่ยอมรับ: อ่านค่าก่อน daily reset (reset เกิดใน getActiveIntelSphereKey ทีหลัง) —
// request แรกของวันอาจเรียงด้วยค่าค้างของเมื่อวาน แล้วหายเองใน request ถัดไป
function getIntelSphereQuotaTotals(reserveCount) {
  reserveCount = reserveCount || 0;
  var totals = {};
  var sheet = SpreadsheetApp.openById(SHEET_ID).getSheetByName(INTELSPHERE_SHEET_NAME);
  if (!sheet) return totals;
  var data = sheet.getDataRange().getValues();
  var headers = data[0];
  var colStatus = headers.indexOf("Status");
  var colKey = headers.indexOf("API_Key");
  // สร้าง list ของ (apiKey, rowIndex, {provider: remaining}) — ไว้คำนวณ reserve
  var keySnapshots = [];
  for (var i = 1; i < data.length; i++) {
    if (data[i][colStatus] !== "Active") continue;
    var snapshot = { apiKey: String(data[i][colKey] || "").trim(), totalRemaining: 0 };
    for (var j = 0; j < AGENT_QUERY_PROVIDER_PRIORITY.length; j++) {
      var p = AGENT_QUERY_PROVIDER_PRIORITY[j];
      var col = headers.indexOf(p + "_Remaining");
      if (col < 0) continue;
      var rem = Number(data[i][col]);
      var floor = INTELSPHERE_LIMITS[p] * INTELSPHERE_QUOTA_FLOOR;
      if (!isNaN(rem) && rem > floor) {
        snapshot.totalRemaining += rem;
        totals[p] = (totals[p] || 0) + rem;
      }
    }
    if (snapshot.apiKey) keySnapshots.push(snapshot);
  }
  // จอง: เรียง key ตาม totalRemaining มาก→น้อย แล้วหักเฉพาะ top-N ออก (reserveCount = AGENT_QUERY_KEY_RESERVE_COUNT)
  if (reserveCount > 0 && keySnapshots.length > 0) {
    keySnapshots.sort(function(a, b) { return b.totalRemaining - a.totalRemaining; });
    var reservedKeys = {};
    for (var r = 0; r < reserveCount && r < keySnapshots.length; r++) {
      reservedKeys[keySnapshots[r].apiKey] = true;
    }
    // สร้างชุดที่สองของ keySnapshots สำหรัับอ่านค่า remaining แบบรวม reserve ด้วย (key level)
    // อันนี้คือ "active non-reserved totals" — เอาไปให้ agentQuery orderProviders
    // แต่เรายังต้องรู้ reserve key ใน getActiveIntelSphereKey → เลย refactor แยกฟังก์ชัน
    var nrTotals = {};
    for (var i = 1; i < data.length; i++) {
      if (data[i][colStatus] !== "Active") continue;
      if (reservedKeys[String(data[i][colKey] || "").trim()]) continue;
      for (var j = 0; j < AGENT_QUERY_PROVIDER_PRIORITY.length; j++) {
        var ap = AGENT_QUERY_PROVIDER_PRIORITY[j];
        var acol = headers.indexOf(ap + "_Remaining");
        if (acol < 0) continue;
        var arem = Number(data[i][acol]);
        var afloor = INTELSPHERE_LIMITS[ap] * INTELSPHERE_QUOTA_FLOOR;
        if (!isNaN(arem) && arem > afloor) nrTotals[ap] = (nrTotals[ap] || 0) + arem;
      }
    }
    return { totals: nrTotals, reservedKeySet: reservedKeys };
  }
  return { totals: totals, reservedKeySet: {} };
}

// จัดลำดับ provider ต่อ request: (1) ตัด provider ที่ context window ไม่พอ (est input + output budget),
// (2) haiku-tier → เจ้าถูกก่อน เก็บ Claude ไว้ท้าย, sonnet/opus-tier → Claude ก่อน,
// (3) เจ้าที่ไม่ใช่ Claude เรียงตามโควต้าคงเหลือมาก→น้อย (กระจาย load ไม่ drain เจ้าเดียว)
// คืน [] ได้เมื่อ input ใหญ่เกินทุกเจ้า (est >~190k) — executeAgentQuery จะข้ามไป Gemini (1M window) เอง
function orderAgentProviders(request, quotaTotals) {
  var estTokens = Math.ceil(JSON.stringify(request.messages || []).length / 4)
                + Math.ceil(JSON.stringify(request.tools || []).length / 4);
  var need = estTokens + AGENT_QUERY_MAX_OUTPUT_TOKENS;
  // request ที่แนบ tools schema ต้องได้เจ้าที่ emit tool_calls JSON จริง — ตัด tool-incapable ออก
  var hasTools = Array.isArray(request.tools) && request.tools.length > 0;
  var eligible = AGENT_QUERY_PROVIDER_PRIORITY.filter(function(p) {
    if (hasTools && AGENT_QUERY_TOOL_INCAPABLE_PROVIDERS[p]) return false;
    // provider ที่ไม่มีใน map → ใช้ 128k conservative แทนการหลุด chain เงียบๆ (NaN filter)
    return need <= (AGENT_PROVIDER_CONTEXT[p] || 128000) * 0.95;
  });
  var hasClaude = eligible.indexOf("Claude") >= 0;
  var byQuota = function(a, b) { return (quotaTotals[b] || 0) - (quotaTotals[a] || 0); };
  // non-Claude แยกเป็น primary (Deepseek/Qwen/OpenAI) เรียงตามโควต้า แล้วต่อด้วย overflow (xAI/Nova/MiniMax) ท้ายสุด —
  // overflow มีโควต้าเยอะสุดแต่จงเป็น buffer ไม่ใช่ workhorse หลัก จึงไม่ปล่อยให้ quota-sort ดันขึ้นหน้า
  // Gemini ดึงออกมาอยู่หน้าสุดเสมอ (bypass byQuota) — มี 4.88M แต่ Deepseek 8.1M เรียงทับ ยังไม่เคยถูกเรียก
  var nonClaude = eligible.filter(function(p) { return p !== "Claude"; });
  var hasGemini = nonClaude.indexOf("Gemini") >= 0;
  var others = nonClaude.filter(function(p) { return p !== "Gemini"; });
  var primary  = others.filter(function(p) { return !AGENT_QUERY_OVERFLOW_PROVIDERS[p]; }).sort(byQuota);
  var overflow = others.filter(function(p) { return  AGENT_QUERY_OVERFLOW_PROVIDERS[p]; }).sort(byQuota);
  var rest = (hasGemini ? ["Gemini"] : []).concat(primary).concat(overflow);
  var order = /haiku/i.test(request.model || "")
    ? rest.concat(hasClaude ? ["Claude"] : [])
    : (hasClaude ? ["Claude"] : []).concat(rest);
  console.log("[agentQuery] est~" + estTokens + " tokens, model=" + (request.model || "?")
    + " → order: " + (order.join(" → ") || "(none fit — Gemini only)"));
  return order;
}
// Endpoint OpenAI-compat ของ Google — ใช้แทน callGeminiAI เพราะรับ payload พร้อม tools ได้ตรงๆ (agentic ขาด tools ไม่ได้)
var GEMINI_OPENAI_COMPAT_ENDPOINT = "https://generativelanguage.googleapis.com/v1beta/openai/chat/completions";

// เลือกโมเดลต่อ provider: Claude ใช้โมเดลที่ proxy ขอมาถ้ามีใน catalog (Claude Code ส่งชื่อรุ่นจริงเช่น claude-sonnet-5), ที่เหลือใช้ flagship
function pickAgentModel(provider, requestedModel) {
  if (provider === "Claude" && requestedModel) {
    var claudeModels = getIntelSphereModelCatalog()["Claude"] || [];
    if (claudeModels.indexOf(requestedModel) >= 0) return requestedModel;
  }
  return AGENT_QUERY_MODEL_OVERRIDE[provider] || PROVIDER_MODEL_MAP[provider];
}

// วิ่ง priority chain ตามลำดับจาก orderAgentProviders (per-request: context-fit + tier + quota balance)
// → personal Gemini pool → throw (terminal, ไม่ retry-loop)
function executeAgentQuery(request) {
  var skip = {};
  var attempts = 0;
  var qSnapshot = getIntelSphereQuotaTotals(AGENT_QUERY_KEY_RESERVE_COUNT);
  var order = orderAgentProviders(request, qSnapshot.totals);
  var reservedKeySet = qSnapshot.reservedKeySet;
  var maxAttempts = order.length * 2; // เผื่อหลาย donor key ต่อ provider

  while (attempts < maxAttempts) {
    attempts++;
    // งบเวลาไม่พอยิงรอบใหม่ → ตกไป Gemini tier ทันที (ยิงต่อ = โดนตัดกลางคัน ผู้ใช้ไม่ได้อะไรเลย)
    if (execBudgetExhausted_()) {
      console.warn("[agentQuery] งบ execution ใกล้หมด (" + execRemainingMs_() + "ms) — หยุด IntelSphere chain");
      break;
    }

    var keyObj = null, provider = null;
    for (var i = 0; i < order.length; i++) {
      var p = order[i];
      if (skip[p]) continue;
      var candidate = getActiveIntelSphereKey(p, reservedKeySet);
      // getActiveIntelSphereKey draw provider อื่นเมื่อ provider ที่ขอไม่มีโควต้า — ตีความเป็น "หมด" แล้วไล่ตัวถัดไปเอง
      if (candidate && candidate.provider === p) { keyObj = candidate; provider = p; break; }
      skip[p] = true;
    }
    if (!keyObj) break; // IntelSphere หมดทั้ง chain → Gemini ส่วนตัวด้านล่าง

    var payload = JSON.parse(JSON.stringify(request));
    payload.model = pickAgentModel(provider, request.model);
    delete payload.stream;
    if (!payload.max_tokens || payload.max_tokens > AGENT_QUERY_MAX_OUTPUT_TOKENS) {
      payload.max_tokens = AGENT_QUERY_MAX_OUTPUT_TOKENS;
    }

    // muteHttpExceptions กันแค่ HTTP error — transport ล้ม (DNS/TLS/host down) ยัง "throw" อยู่ดี
    // เช่น "ที่อยู่ไม่สามารถใช้ได้: https://gen.ai.kku.ac.th/api/v1/chat/completions" — throw นี้เดิมหลุด
    // ออกนอก while ทั้งก้อนไปโผล่ที่ catch ของ doPost → router ตอบ 400 โดยไม่ cascade เลย
    // ทุก provider ยิงโฮสต์เดียวกัน → transport ล้ม = ล้มทั้ง IntelSphere tier ไม่ใช่แค่ provider นี้
    // จึง break ไป Gemini tier (คนละโฮสต์) ทันที ไม่ใช่ skip แล้วไล่ยิงต่อจนชน execution cap 6 นาที
    var response;
    try {
      response = UrlFetchApp.fetch(INTELSPHERE_ENDPOINT, {
        method: "post", contentType: "application/json",
        headers: { "Authorization": "Bearer " + keyObj.key },
        payload: JSON.stringify(payload), muteHttpExceptions: true
      });
    } catch (fetchErr) {
      console.warn("[agentQuery] IntelSphere transport failure at " + provider
        + " — ข้ามทั้ง tier ไป Gemini: " + fetchErr.message);
      break;
    }
    var code = response.getResponseCode();

    if (code === 200) {
      // gateway อาจคืน 200 พร้อม body ที่ไม่ใช่ JSON (error page) — parse throw = จบทั้ง request
      // ถือเป็น provider failure แบบเดียวกับ 200-no-choices ด้านล่าง แล้ว cascade ต่อ
      var body;
      try { body = JSON.parse(response.getContentText()); }
      catch (parseErr) {
        console.warn("[agentQuery] " + provider + " HTTP 200 non-JSON body — skip provider: "
          + String(response.getContentText()).slice(0, 200));
        skip[provider] = true;
        continue;
      }
      // IntelSphere บางครั้งห่อ error ของ provider ต้นทาง (เช่น OpenRouter "No endpoints found for <model>")
      // ไว้ใน HTTP 200 — body เป็น error object ไม่มี choices. ถ้า return ตรงนี้ router จะ throw "no choices"
      // และ chain ไม่ cascade (quota ไม่ลด → orderAgentProviders ดัน provider เดิมขึ้นหน้าทุกครั้ง = ติด loop).
      // ถือเป็น provider failure: ข้าม provider นี้แล้ว cascade ต่อ.
      if (!body.choices || !body.choices.length) {
        console.warn("[agentQuery] " + provider + " HTTP 200 but no choices (upstream error 200-wrapped): "
          + String(response.getContentText()).slice(0, 200));
        skip[provider] = true;
        continue;
      }
      var sheet = SpreadsheetApp.openById(SHEET_ID).getSheetByName(INTELSPHERE_SHEET_NAME);
      var headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
      sheet.getRange(keyObj.rowIndex, headers.indexOf("Last_Used") + 1).setValue(new Date());
      if (body.model_quota && typeof body.model_quota.daily_remaining_tokens === "number") {
        sheet.getRange(keyObj.rowIndex, keyObj.remainingCol).setValue(body.model_quota.daily_remaining_tokens);
      }
      return { provider: "intelsphere:" + provider, completion: body };
    }

    if (code === 401) {
      var errText = "";
      try { errText = JSON.parse(response.getContentText()).error || response.getContentText(); }
      catch (e401) { errText = response.getContentText(); }
      var sheet2 = SpreadsheetApp.openById(SHEET_ID).getSheetByName(INTELSPHERE_SHEET_NAME);
      var headers2 = sheet2.getRange(1, 1, 1, sheet2.getLastColumn()).getValues()[0];

      if (errText.indexOf("reached daily limit") >= 0) {
        // โควต้า provider นี้ของ key นี้หมด — zero column แล้ววนใหม่ (donor key อื่นของ provider เดิมยังมีสิทธิ์)
        sheet2.getRange(keyObj.rowIndex, keyObj.remainingCol).setValue(0);
        SpreadsheetApp.flush();
        continue;
      }
      if (errText.indexOf("Invalid model") >= 0) {
        CacheService.getScriptCache().remove("intelsphere_catalog");
        console.warn("[agentQuery] Invalid model " + payload.model + " — catalog cache cleared, skipping " + provider);
        skip[provider] = true;
        continue;
      }
      // ลายเซ็นเดียวที่ยืนยันว่า key ถูกเพิกถอนจริง—401 อื่นๆ ไม่แตะ Status (เสียแค่รอบนี้, ไม่ตัด key ดีออกจาก pool — เทียบ runIntelSphereKeySweep)
      if (errText.indexOf("Invalid API key") >= 0) {
        sheet2.getRange(keyObj.rowIndex, headers2.indexOf("Status") + 1).setValue("Invalid");
        SpreadsheetApp.flush();
      }
      continue;
    }

    // 4xx/5xx อื่น — ปัญหาฝั่ง provider/payload ไม่ใช่ตัว key: ข้าม provider นี้ ไม่แตะสถานะ donor key
    console.warn("[agentQuery] " + provider + " HTTP " + code + ": " + String(response.getContentText()).slice(0, 200));
    skip[provider] = true;
  }

  // ---- Tier สุดท้าย: personal Gemini pool (AI_Config sheet เดิม — rotation/daily-reset ในตัว) ----
  // reserve: กัน key ที่เหลือโควต้ามากสุดไว้ให้ converter/นิสิต — owner ใช้เฉพาะส่วนที่เหลือ
  // ลูปมี bound: 429 (RPM cooldown / RPD zero ผ่าน handleGemini429_) → เลือก (key,model) ใหม่ที่ยังไม่ถูกกัน
  // แทนที่จะตกไปใช้ subscription ทันที (บั๊กเดิม: Claude Code ยิงถี่ → RPM 429 → subscription ทั้งที่โควต้าวันยังเหลือ)
  var avoidGeminiModels = {}; // โมเดลที่ 429/5xx ใน call นี้ → getAvailableAIKey ข้าม → cascade ไป priority ถัดไป (เช่น flash-lite RPD 500) แทนวน key เดิม
  for (var gi = 0; gi < 4; gi++) {
    if (execBudgetExhausted_()) {
      console.warn("[agentQuery] งบ execution ใกล้หมด (" + execRemainingMs_() + "ms) — หยุด Gemini tier");
      break;
    }
    var geminiKey = getAvailableAIKey("Gemini", null, AGENT_QUERY_GEMINI_KEY_RESERVE_COUNT, avoidGeminiModels);
    if (!geminiKey) {
      // แยก "pool ว่างจริง" ออกจาก "ยังมี key แต่ถูกจองไว้ให้ผู้ใช้สาธารณะ/ถูก cooldown" — ไม่งั้นอ่าน log แล้วแยกไม่ออก
      if (gi === 0) console.warn("[agentQuery] Gemini tier ว่าง — pool หมดจริง หรือเหลือแต่ key ที่จองไว้ให้สาธารณะ (reserve="
        + AGENT_QUERY_GEMINI_KEY_RESERVE_COUNT + ")");
      break;
    }
    var gPayload = JSON.parse(JSON.stringify(request));
    gPayload.model = geminiKey.model || "gemini-2.5-flash";
    delete gPayload.stream;
    // transport ล้ม throw เหมือน tier บน — แต่ที่นี่ loop bound อยู่แล้ว (4 รอบ) และมี key/model อื่นให้ไป
    // จึงข้ามเฉพาะโมเดลนี้แล้ววนต่อ ไม่ break ทิ้งทั้ง tier
    var gResp;
    try {
      gResp = UrlFetchApp.fetch(GEMINI_OPENAI_COMPAT_ENDPOINT, {
        method: "post", contentType: "application/json",
        headers: { "Authorization": "Bearer " + geminiKey.key },
        payload: JSON.stringify(gPayload), muteHttpExceptions: true
      });
    } catch (gFetchErr) {
      console.warn("[agentQuery] Gemini transport failure at " + gPayload.model + ": " + gFetchErr.message);
      avoidGeminiModels[gPayload.model] = true;
      continue;
    }
    var gCode = gResp.getResponseCode();
    if (gCode === 200) {
      var gBody;
      try { gBody = JSON.parse(gResp.getContentText()); }
      catch (gParseErr) {
        console.warn("[agentQuery] Gemini " + gPayload.model + " HTTP 200 non-JSON body: "
          + String(gResp.getContentText()).slice(0, 200));
        avoidGeminiModels[gPayload.model] = true;
        continue;
      }
      // same 200-wrapped-error guard as the IntelSphere tier — อย่า return error object เป็น completion
      if (!gBody.choices || !gBody.choices.length) {
        console.warn("[agentQuery] Gemini " + gPayload.model + " HTTP 200 but no choices (upstream error 200-wrapped): "
          + String(gResp.getContentText()).slice(0, 200));
        avoidGeminiModels[gPayload.model] = true; // cascade ไปโมเดล/ key ถัดไป แทนวนเดิม
        continue;
      }
      updateAIUsage(geminiKey, geminiKey.model);
      return { provider: "gemini:" + gPayload.model, completion: gBody };
    }
    if (gCode === 429) {
      // perDay → zero โควต้าวัน · perMinute/unknown → cooldown สั้น; getAvailableAIKey รอบถัดไปจะข้าม (key,model) นี้
      handleGemini429_(geminiKey, gPayload.model, gResp.getContentText(), gResp.getAllHeaders());
      avoidGeminiModels[gPayload.model] = true; // burst RPM: อย่าวน key เดิมของโมเดลนี้ต่อ — cascade ไปโมเดล quota เหลือเยอะ (flash-lite) ทันที
      continue;
    }
    console.warn("[agentQuery] Gemini HTTP " + gCode + ": " + String(gResp.getContentText()).slice(0, 200));
    if (gCode >= 500) { // transient ฝั่ง Google (503/500) — อย่าทิ้งทั้ง tier เพราะ error ครั้งเดียว; ข้ามโมเดลนี้แล้ว cascade ต่อ
      avoidGeminiModels[gPayload.model] = true;
      continue;
    }
    break; // 4xx อื่น (bad payload/auth — ไม่ใช่ quota/transient) — เลิกลอง Gemini tier
  }

  // Terminal failure — ตั้งใจให้ fail ทันที proxy ฝั่ง client จะแสดง error ชัดๆ ไม่ retry
  // marker "all tiers exhausted" ถูก match แบบ substring ที่ router (src/fallback.ts) — ห้ามแก้ข้อความส่วนนี้
  throw new Error("agentQuery: all tiers exhausted — IntelSphere (" + AGENT_QUERY_PROVIDER_PRIORITY.join(" → ") + ") + personal Gemini pool (reserve=" + AGENT_QUERY_GEMINI_KEY_RESERVE_COUNT + ")");
}

// อ่านสถานะโควต้ารายวันต่อ key (read-only, ไม่แตะ sheet) — เสิร์ฟ dashboard ของ claude-kkuintelsphere-router
// คืนทุกคอลัมน์ {Provider}_Remaining ที่มีใน sheet (future-proof เมื่อเพิ่ม provider) + key แบบ mask 4 ตัวท้าย
function getAgentPoolStatus() {
  var sheet = SpreadsheetApp.openById(SHEET_ID).getSheetByName(INTELSPHERE_SHEET_NAME);
  if (!sheet) throw new Error("ไม่พบ sheet " + INTELSPHERE_SHEET_NAME);
  var data = sheet.getDataRange().getValues();
  var headers = data[0];
  var colKey = headers.indexOf("API_Key");
  var colStatus = headers.indexOf("Status");
  var remainingCols = [];
  for (var h = 0; h < headers.length; h++) {
    if (/_Remaining$/.test(String(headers[h]))) {
      remainingCols.push({ provider: String(headers[h]).replace(/_Remaining$/, ""), col: h });
    }
  }
  var keys = [];
  for (var i = 1; i < data.length; i++) {
    var apiKey = String(data[i][colKey] || "").trim();
    if (!apiKey) continue;
    var remaining = {};
    for (var j = 0; j < remainingCols.length; j++) {
      var v = Number(data[i][remainingCols[j].col]);
      remaining[remainingCols[j].provider] = isNaN(v) ? null : v;
    }
    keys.push({ key: apiKey.slice(-4), status: String(data[i][colStatus] || ""), remaining: remaining });
  }
  return keys;
}

// One-off setup: สร้าง tab IntelSphere_Keys พร้อม headers A–Q (idempotent — เรียกซ้ำไม่ทำลายข้อมูล)
function setupIntelSphereSheet() {
  var ss = SpreadsheetApp.openById(SHEET_ID);
  var sheet = ss.getSheetByName(INTELSPHERE_SHEET_NAME);
  var created = false;

  if (!sheet) {
    sheet = ss.insertSheet(INTELSPHERE_SHEET_NAME);
    created = true;
  }

  var headers = [
    "Timestamp", "Donor_Name", "API_Key", "Status", "Last_Used", "Last_Reset_Date",
    "Deepseek_Remaining", "Gemini_Remaining", "Meta_Remaining", "Nova_Remaining",
    "xAI_Remaining", "Qwen_Remaining", "OpenAI_Remaining", "Claude_Remaining",
    "Mistral_Remaining", "MiniMax_Remaining", "MoonshotAI_Remaining", "KKULocal_Remaining", "Notes"
  ];

  // เขียน headers เฉพาะเมื่อแถว 1 ยังว่าง (ไม่ทับของเดิม)
  var firstCell = sheet.getRange(1, 1).getValue();
  var headersWritten = false;
  if (!firstCell) {
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    sheet.getRange(1, 1, 1, headers.length).setFontWeight("bold").setBackground("#e6f7ff");
    sheet.setFrozenRows(1);
    headersWritten = true;
  }

  // Startup column check (plan §2.5): ทุก {Provider}_Remaining header ต้อง resolve ได้
  var liveHeaders = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  var missing = [];
  for (var i = 0; i < INTELSPHERE_PROVIDER_PRIORITY.length; i++) {
    if (liveHeaders.indexOf(INTELSPHERE_PROVIDER_PRIORITY[i] + "_Remaining") < 0) {
      missing.push(INTELSPHERE_PROVIDER_PRIORITY[i] + "_Remaining");
    }
  }

  return ContentService.createTextOutput(JSON.stringify({
    result: 'success',
    sheetCreated: created,
    headersWritten: headersWritten,
    missingProviderColumns: missing
  })).setMimeType(ContentService.MimeType.JSON);
}

// One-off (รันมือจาก editor): เติมคอลัมน์ {Provider}_Remaining ที่ยังไม่มีใน IntelSphere_Keys (append-only ที่ getLastColumn()+1)
// แล้ว prefill INTELSPHERE_LIMITS[p] ให้แถว Status=Active — idempotent (ไม่มีคอลัมน์ขาด = ไม่เขียนอะไร)
function ensureIntelSphereProviderColumns() {
  var sheet = SpreadsheetApp.openById(SHEET_ID).getSheetByName(INTELSPHERE_SHEET_NAME);
  if (!sheet) return { result: 'error', message: 'sheet not found' };
  var headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0].map(String);
  var statusCol = headers.indexOf("Status");
  var lastRow = sheet.getLastRow();
  var statuses = (statusCol >= 0 && lastRow > 1)
    ? sheet.getRange(2, statusCol + 1, lastRow - 1, 1).getValues() : [];
  var added = [], prefilled = {};
  for (var i = 0; i < INTELSPHERE_PROVIDER_PRIORITY.length; i++) {
    var p = INTELSPHERE_PROVIDER_PRIORITY[i];
    var h = p + "_Remaining";
    if (headers.indexOf(h) >= 0) continue;
    var col = sheet.getLastColumn() + 1;
    sheet.getRange(1, col).setValue(h).setFontWeight("bold").setBackground("#e6f7ff");
    var vals = statuses.map(function(r) { return [String(r[0]) === "Active" ? INTELSPHERE_LIMITS[p] : ""]; });
    if (vals.length) sheet.getRange(2, col, vals.length, 1).setValues(vals);
    headers.push(h);
    added.push(h);
    prefilled[h] = vals.filter(function(v) { return v[0] !== ""; }).length;
  }
  SpreadsheetApp.flush();
  var out = { result: 'success', added: added, prefilledActiveRows: prefilled };
  Logger.log(JSON.stringify(out));
  return out;
}

// Seed/อัปเดต key หนึ่งใบใน IntelSphere_Keys — idempotent by API_Key, prefill remaining เต็มโควต้า, Status=Active
function seedIntelSphereKey(apiKey, donorName, notes) {
  if (!apiKey) {
    return ContentService.createTextOutput(JSON.stringify({
      result: 'error', message: 'apiKey required'
    })).setMimeType(ContentService.MimeType.JSON);
  }
  apiKey = String(apiKey).trim();

  // ตรวจ key กับ IntelSphere ก่อนบันทึก — กัน key ปลอม/พิมพ์ผิด/ถูกเพิกถอนเข้ามาปน pool
  var verdict = validateIntelSphereKeyLive(apiKey);
  if (verdict === 'invalid') {
    return ContentService.createTextOutput(JSON.stringify({
      result: 'error', message: 'API Key ไม่ถูกต้องหรือถูกเพิกถอนแล้ว กรุณาตรวจสอบ Key จาก gen.ai.kku.ac.th อีกครั้ง'
    })).setMimeType(ContentService.MimeType.JSON);
  }
  if (verdict !== 'valid') {
    return ContentService.createTextOutput(JSON.stringify({
      result: 'error', message: 'ไม่สามารถตรวจสอบ Key ได้ในขณะนี้ (ระบบ IntelSphere อาจขัดข้องชั่วคราว) กรุณาลองใหม่ภายหลัง'
    })).setMimeType(ContentService.MimeType.JSON);
  }

  var ss = SpreadsheetApp.openById(SHEET_ID);
  var sheet = ss.getSheetByName(INTELSPHERE_SHEET_NAME);
  if (!sheet) { setupIntelSphereSheet(); sheet = ss.getSheetByName(INTELSPHERE_SHEET_NAME); }

  var data = sheet.getDataRange().getValues();
  var headers = data[0];
  var colKey = headers.indexOf("API_Key");
  var tz = "Asia/Bangkok";
  var todayStr = Utilities.formatDate(new Date(), tz, "yyyy-MM-dd");

  // หาแถวเดิมที่มี key นี้อยู่แล้ว (idempotent)
  var rowIndex = -1;
  for (var i = 1; i < data.length; i++) {
    if (String(data[i][colKey]).trim() === String(apiKey).trim()) { rowIndex = i + 1; break; }
  }

  // สร้าง row object ตาม header order
  var rowValues = new Array(headers.length).fill("");
  function setCol(name, val) { var c = headers.indexOf(name); if (c >= 0) rowValues[c] = val; }
  setCol("Timestamp", new Date());
  setCol("Donor_Name", donorName || "");
  setCol("API_Key", apiKey);
  setCol("Status", "Active");
  setCol("Last_Reset_Date", todayStr);
  setCol("Notes", notes || "");
  for (var p = 0; p < INTELSPHERE_PROVIDER_PRIORITY.length; p++) {
    setCol(INTELSPHERE_PROVIDER_PRIORITY[p] + "_Remaining", INTELSPHERE_LIMITS[INTELSPHERE_PROVIDER_PRIORITY[p]]);
  }

  var appended = false;
  if (rowIndex > 0) {
    sheet.getRange(rowIndex, 1, 1, headers.length).setValues([rowValues]);
  } else {
    sheet.appendRow(rowValues);
    appended = true;
  }
  SpreadsheetApp.flush();
  CacheService.getScriptCache().remove("intelsphere_catalog"); // ให้ดึง live catalog ใหม่ด้วย key นี้
  CacheService.getScriptCache().remove("donor_credits"); // รายชื่อผู้บริจาคเปลี่ยน

  return ContentService.createTextOutput(JSON.stringify({
    result: 'success', appended: appended, updatedExisting: (rowIndex > 0),
    message: 'ขอบคุณสำหรับการบริจาค! Key ของคุณผ่านการตรวจสอบและพร้อมใช้งานแล้ว'
  })).setMimeType(ContentService.MimeType.JSON);
}

// Rate limit: 15 คำถาม/ชม. ต่อ session token (rolling window ผ่าน CacheService TTL)
function checkRateLimit(userToken) {
  var cache = CacheService.getScriptCache();
  var cacheKey = "rl_" + userToken;
  var count = parseInt(cache.get(cacheKey) || "0");
  if (count >= 15) return false;
  cache.put(cacheKey, String(count + 1), 3600);
  return true;
}

// Rate limit ทั่วไป: prefix แยกต่อ action, limit ต่อชั่วโมง (checkRateLimit เดิมคงไว้ — askAIExpert ใช้อยู่)
function checkActionRateLimit(prefix, token, limit) {
  var cache = CacheService.getScriptCache();
  var cacheKey = prefix + token;
  var count = parseInt(cache.get(cacheKey) || "0");
  if (count >= limit) return false;
  cache.put(cacheKey, String(count + 1), 3600);
  return true;
}

// รายชื่อผู้บริจาค key ที่ Active (ชื่ออย่างเดียว ไม่มี key) — cache 6 ชม., bust ตอน seed
function getDonorCredits() {
  var cache = CacheService.getScriptCache();
  var cached = cache.get("donor_credits");
  if (cached) return JSON.parse(cached);

  var donors = [];
  try {
    var sheet = SpreadsheetApp.openById(SHEET_ID).getSheetByName(INTELSPHERE_SHEET_NAME);
    if (sheet) {
      var data = sheet.getDataRange().getValues();
      var headers = data[0];
      var colName = headers.indexOf("Donor_Name");
      var colStatus = headers.indexOf("Status");
      for (var i = 1; i < data.length; i++) {
        var name = String(data[i][colName] || "").trim();
        if (data[i][colStatus] === "Active" && name && donors.indexOf(name) < 0) donors.push(name);
      }
    }
    cache.put("donor_credits", JSON.stringify(donors), 21600); // cache เฉพาะตอนอ่านสำเร็จ — error ชั่วคราวไม่ควรค้าง 6 ชม.
  } catch (e) {
    console.warn("[IntelSphere] getDonorCredits failed: " + e.message);
  }
  return donors;
}

// One-off setup: สร้าง tab AI_Feedback (idempotent — เรียกซ้ำไม่ทับข้อมูลเดิม)
