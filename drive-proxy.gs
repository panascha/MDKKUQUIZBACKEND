// ─────────────────────────────────────────────────────
// drive-proxy.gs — missing-exam T3: Drive proxy (lock-free, read-only)
// driveProbe: ตรวจลิงก์ Drive (ไฟล์/โฟลเดอร์) -> metadata / รายการ PDF
// drivePdfChunk: ส่ง PDF ทีละ chunk (Range) เป็น base64 ผ่าน Drive v3 REST ด้วย OAuth ของบัญชีที่ deploy
// Guard: ไม่ส่งไฟล์ที่บัญชี deploy เป็นเจ้าของ + ต้องอยู่ใต้โฟลเดอร์ราก SAMO (DRIVE_PROXY_ROOTS_) เท่านั้น
// Router (router-doPost.gs) ทำแค่ auth/dispatch; ไม่มี sheet write ไม่มี lock ในไฟล์นี้
// ─────────────────────────────────────────────────────

var DRIVE_PROXY_ID_RE_ = /^[A-Za-z0-9_-]{25,}$/;
var DRIVE_PROXY_KEY_RE_ = /^[A-Za-z0-9_-]{1,64}$/;
var DRIVE_PROXY_MAX_BYTES_ = 50 * 1024 * 1024;   // design guess; T0 may justify changing
var DRIVE_PROXY_CHUNK_BYTES_ = 4 * 1024 * 1024;  // ~5.6MB base64 per response
var DRIVE_PROXY_MAX_LIST_ = 100;
var DRIVE_PROXY_META_TTL_ = 600;
var DRIVE_PROXY_PREAUTH_PER_HOUR_ = 300;  // per token, flood guard before auth
var DRIVE_PROXY_PROBE_PER_HOUR_ = 30;     // per email
var DRIVE_PROXY_CHUNK_PER_HOUR_ = 160;    // per email (~12 max-size files)
var DRIVE_PROXY_WALK_DEPTH_ = 8;          // max ancestor levels checked against the roots
// โฟลเดอร์ปีบน SAMO Drive (ปี 1-6, COMPRE + NLE) — ชุดเดียวกับ DATABASE js/source-pdf.js SP_SAMO_FOLDERS
var DRIVE_PROXY_ROOTS_ = [
  '1SYkVxMQiOQxF81ySHq3ectxwtcwikA-M',
  '1C7H5To6oXZrw53mIQj0drDK7gCeCdDyA',
  '1FvZIcu0w4jI5hBVUHT_VNudG_-U3hBku',
  '1ENQSq7fguEJ3fUPtHKSo2fIxmjMqA3UY',
  '1k-PRazYVADoqaczolP89oaEbcdS61sMp',
  '1RwICYFbWe447nwrP56T8qHKlj3-mzfnY',
  '1X6ruVTj0q3k6-pFEf3IGUuUbQ9BhU3ME'
];

// ลิงก์/ID -> {ok, kind:'file'|'folder'|'unknown', id, resourceKey}
function parseDriveLink_(input) {
  if (input === null || input === undefined) return { ok: false };
  var s = String(input).trim();
  if (!s || s.length > 2048) return { ok: false };
  if (DRIVE_PROXY_ID_RE_.test(s)) return { ok: true, kind: 'unknown', id: s, resourceKey: '' };
  if (!/^https?:\/\/(drive|docs|drive\.usercontent)\.google\.com\//i.test(s)) return { ok: false };
  var kind = '', id = '', m;
  if ((m = /\/folders\/([A-Za-z0-9_-]+)/.exec(s))) { kind = 'folder'; id = m[1]; }
  else if ((m = /\/file\/(?:u\/\d+\/)?d\/([A-Za-z0-9_-]+)/.exec(s))) { kind = 'file'; id = m[1]; }
  else if ((m = /\/folderview\?(?:[^#]*&)?id=([A-Za-z0-9_-]+)/.exec(s))) { kind = 'folder'; id = m[1]; }
  else if ((m = /[?&]id=([A-Za-z0-9_-]+)/.exec(s))) { kind = 'unknown'; id = m[1]; }
  else return { ok: false };
  if (!DRIVE_PROXY_ID_RE_.test(id)) return { ok: false };
  var rk = /[?&]resourcekey=([^&#]+)/i.exec(s);
  return { ok: true, kind: kind, id: id, resourceKey: (rk && DRIVE_PROXY_KEY_RE_.test(rk[1])) ? rk[1] : '' };
}

function driveProxyFetch_(id, url, resourceKey, extraHeaders) {
  var headers = { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() };
  if (resourceKey) headers['X-Goog-Drive-Resource-Keys'] = id + '/' + resourceKey;
  if (extraHeaders) for (var k in extraHeaders) headers[k] = extraHeaders[k];
  return UrlFetchApp.fetch(url, { headers: headers, muteHttpExceptions: true });
}

// -> {ok:true, meta:{id,name,mimeType,size,ownedByMe,parents}} | {ok:false, message}
function driveProxyMeta_(id, resourceKey) {
  var r = driveProxyFetch_(id, 'https://www.googleapis.com/drive/v3/files/' + id +
    '?fields=id,name,mimeType,size,ownedByMe,trashed,parents&supportsAllDrives=true', resourceKey);
  var code = r.getResponseCode();
  if (code === 403 || code === 404) return { ok: false, message: 'drive_no_access' };
  if (code !== 200) return { ok: false, message: 'drive_error' };
  var j;
  try { j = JSON.parse(r.getContentText()); } catch (e) { return { ok: false, message: 'drive_error' }; }
  if (j.trashed) return { ok: false, message: 'drive_no_access' };
  return { ok: true, meta: { id: j.id || id, name: j.name || '', mimeType: j.mimeType || '',
    size: Number(j.size) || 0, ownedByMe: j.ownedByMe === true, parents: j.parents || [] } };
}

// 'yes' | 'no' | 'err' — id อยู่ใต้ DRIVE_PROXY_ROOTS_ ภายใน DRIVE_PROXY_WALK_DEPTH_ ชั้นหรือไม่ (cache ผล yes/no ต่อ id)
function driveProxyAllowed_(id, parents) {
  if (DRIVE_PROXY_ROOTS_.indexOf(id) >= 0) return 'yes';
  var cache = CacheService.getScriptCache();
  var hit = cache.get('dp_par_' + id);
  if (hit === '1') return 'yes';
  if (hit === '0') return 'no';
  var isRoot = function (p) { return DRIVE_PROXY_ROOTS_.indexOf(p) >= 0; };
  var res = 'no', cur = parents || [];
  for (var depth = 0; depth < DRIVE_PROXY_WALK_DEPTH_ && cur.length; depth++) {
    if (cur.some(isRoot)) { res = 'yes'; break; }
    if (depth + 1 >= DRIVE_PROXY_WALK_DEPTH_) break; // ชั้นถัดไปเกิน cap
    var r = driveProxyFetch_(cur[0], 'https://www.googleapis.com/drive/v3/files/' + cur[0] +
      '?fields=parents&supportsAllDrives=true', '');
    var code = r.getResponseCode();
    if (code === 403 || code === 404) break;
    if (code !== 200) return 'err';
    try { cur = JSON.parse(r.getContentText()).parents || []; } catch (e) { return 'err'; }
  }
  cache.put('dp_par_' + id, res === 'yes' ? '1' : '0', DRIVE_PROXY_META_TTL_);
  return res;
}

function driveProxyCheckPdf_(meta) {
  if (meta.mimeType !== 'application/pdf') return 'not_pdf';
  if (meta.ownedByMe === true) return 'private_file';
  if (meta.size > DRIVE_PROXY_MAX_BYTES_) return 'too_large';
  return '';
}

// รายการ PDF + โฟลเดอร์ย่อยชั้นเดียว (ข้ามไฟล์ที่บัญชี deploy เป็นเจ้าของ) — lister ของตัวเองเพราะ kbListDriveChildren_ ไม่มี size
function driveProxyList_(folderId) {
  var files = [], folders = [], truncated = false, pageToken = null;
  do {
    var opts = {
      q: "'" + folderId + "' in parents and trashed=false and (mimeType='application/pdf' or mimeType='application/vnd.google-apps.folder')",
      fields: 'nextPageToken,files(id,name,mimeType,size,ownedByMe)', pageSize: 200,
      supportsAllDrives: true, includeItemsFromAllDrives: true, orderBy: 'name'
    };
    if (pageToken) opts.pageToken = pageToken;
    var res = Drive.Files.list(opts);
    var items = res.files || [];
    for (var i = 0; i < items.length; i++) {
      var it = items[i];
      if (it.ownedByMe === true) continue;
      if (files.length + folders.length >= DRIVE_PROXY_MAX_LIST_) { truncated = true; break; }
      if (it.mimeType === 'application/vnd.google-apps.folder') folders.push({ id: it.id, name: it.name });
      else files.push({ id: it.id, name: it.name, size: Number(it.size) || 0, mimeType: it.mimeType });
    }
    pageToken = truncated ? null : res.nextPageToken;
  } while (pageToken);
  return { files: files, folders: folders, truncated: truncated };
}

function driveProbeCore_(link) {
  var p = parseDriveLink_(link);
  if (!p.ok) return { result: 'error', message: 'bad_link' };
  var m = driveProxyMeta_(p.id, p.resourceKey);
  if (!m.ok) return { result: 'error', message: m.message };
  var al = driveProxyAllowed_(p.id, m.meta.parents);
  if (al === 'err') return { result: 'error', message: 'drive_error' };
  if (al === 'no') return { result: 'error', message: 'not_allowed_source' };
  var out = { result: 'success', kind: 'file', files: [], folders: [], truncated: false,
    resourceKey: p.resourceKey, maxBytes: DRIVE_PROXY_MAX_BYTES_, chunkBytes: DRIVE_PROXY_CHUNK_BYTES_ };
  if (m.meta.mimeType === 'application/vnd.google-apps.folder') { // เชื่อ mime มากกว่า kind จาก URL
    if (m.meta.ownedByMe === true) return { result: 'error', message: 'private_file' };
    var l = driveProxyList_(p.id);
    out.kind = 'folder'; out.files = l.files; out.folders = l.folders; out.truncated = l.truncated;
    return out;
  }
  var err = driveProxyCheckPdf_(m.meta);
  if (err) return { result: 'error', message: err };
  out.files = [{ id: p.id, name: m.meta.name, size: m.meta.size, mimeType: m.meta.mimeType }];
  return out;
}

function drivePdfChunkCore_(fileId, offset, length, resourceKey) {
  var id = String(fileId || '');
  var rk = resourceKey ? String(resourceKey) : '';
  if (!DRIVE_PROXY_ID_RE_.test(id) || (rk && !DRIVE_PROXY_KEY_RE_.test(rk))) return { result: 'error', message: 'bad_link' };
  var off = (offset === null || offset === undefined || offset === '') ? NaN : Number(offset);
  if (!isFinite(off) || off < 0 || Math.floor(off) !== off) return { result: 'error', message: 'bad_range' };
  var len = (length === null || length === undefined || length === '') ? NaN : Number(length);
  if (isNaN(len)) len = DRIVE_PROXY_CHUNK_BYTES_;
  else if (len < 1) return { result: 'error', message: 'bad_range' };
  else len = Math.min(Math.floor(len), DRIVE_PROXY_CHUNK_BYTES_);
  var cache = CacheService.getScriptCache();
  var size, cached = cache.get('dp_meta_' + id);
  if (cached) size = JSON.parse(cached).size;
  else { // miss: meta + guard ครบก่อน cache — cache hit จึงแปลว่าผ่าน guard แล้ว
    var m = driveProxyMeta_(id, rk);
    if (!m.ok) return { result: 'error', message: m.message };
    var al = driveProxyAllowed_(id, m.meta.parents);
    if (al === 'err') return { result: 'error', message: 'drive_error' };
    if (al === 'no') return { result: 'error', message: 'not_allowed_source' };
    var err = driveProxyCheckPdf_(m.meta);
    if (err) return { result: 'error', message: err };
    size = m.meta.size;
    cache.put('dp_meta_' + id, JSON.stringify({ size: size }), DRIVE_PROXY_META_TTL_);
  }
  if (off >= size) return { result: 'error', message: 'bad_range' };
  var end = Math.min(off + len, size) - 1;
  var r = driveProxyFetch_(id, 'https://www.googleapis.com/drive/v3/files/' + id + '?alt=media&supportsAllDrives=true',
    rk, { Range: 'bytes=' + off + '-' + end });
  var code = r.getResponseCode(), bytes;
  if (code === 206) bytes = r.getContent();
  else if (code === 200) bytes = r.getContent().slice(off, end + 1); // server ignored Range
  else if (code === 416) return { result: 'error', message: 'bad_range' };
  else if (code === 403 || code === 404) return { result: 'error', message: 'drive_no_access' };
  else return { result: 'error', message: 'drive_error' };
  if (bytes.length !== end - off + 1) return { result: 'error', message: 'drive_error' };
  return { result: 'success', b64: Utilities.base64Encode(bytes), offset: off, length: bytes.length,
    totalSize: size, done: end + 1 >= size };
}

// -> {user} | {error:'session_expired'|'rate_limited'}; session token เท่านั้น (อีเมลมาจาก session ไม่ใช่จาก client)
function driveProxyAuth_(data, prefix, perHour) {
  var tok = data && data.sessionToken;
  if (!checkActionRateLimit('rl_dpx_', tok || 'anon', DRIVE_PROXY_PREAUTH_PER_HOUR_)) return { error: 'rate_limited' };
  if (!tok) return { error: 'session_expired' };
  var user = verifyAnySession(tok);
  if (!user) return { error: 'session_expired' };
  if (!checkActionRateLimit(prefix, user.email, perHour)) return { error: 'rate_limited' };
  return { user: user };
}

function driveProxyOut_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
