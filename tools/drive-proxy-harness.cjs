// Stub harness: drive-proxy.gs (real source, stubbed GAS services). No live Drive/GAS call.
// Run: node tools/drive-proxy-harness.cjs   (from MDKKUQUIZBACKEND/)
const fs = require('fs');
const path = require('path');
const vm = require('vm');
const root = path.join(__dirname, '..');
const proxySrc = fs.readFileSync(path.join(root, 'drive-proxy.gs'), 'utf8');
const router = fs.readFileSync(path.join(root, 'router-doPost.gs'), 'utf8');
const rlSrc = fs.readFileSync(path.join(root, 'intelsphere.gs'), 'utf8').match(/function checkActionRateLimit[\s\S]*?\n}/)[0];

let fail = 0;
const t = (name, cond, extra) => { if (!cond) fail++; console.log((cond ? 'PASS ' : 'FAIL ') + name + (cond || extra === undefined ? '' : ' (' + extra + ')')); };
const id = (c) => String(c).repeat(33).slice(0, 33);
const PDF = 'application/pdf', FOLDER = 'application/vnd.google-apps.folder';

// env: world = {id: {name,mimeType,size,ownedByMe,trashed,parents,bytes}}, lists = {folderId: [items]}
function mkEnv(opts) {
  opts = opts || {};
  const world = opts.world || {}, lists = opts.lists || {};
  const calls = [], store = {};
  const cache = { get: k => (k in store ? store[k] : null), put: (k, v) => { store[k] = v; } };
  const resp = (code, body, bytes) => ({ getResponseCode: () => code, getContentText: () => body || '', getContent: () => bytes });
  const ctx = vm.createContext({
    ScriptApp: { getOAuthToken: () => 'TOKEN' },
    CacheService: { getScriptCache: () => cache },
    ContentService: { createTextOutput: s => ({ setMimeType: () => JSON.parse(s) }), MimeType: { JSON: 'json' } },
    Utilities: { base64Encode: b => Buffer.from(Array.from(b).map(x => x & 255)).toString('base64') },
    verifyAnySession: t => ((opts.tokens || {})[t] || null),
    UrlFetchApp: {
      fetch: (url, o) => {
        calls.push({ url, headers: o.headers });
        const m = /files\/([A-Za-z0-9_-]+)\?(.*)$/.exec(url);
        const f = world[m[1]];
        if (!f) return resp(404, '{}');
        if (opts.fetchStatus && opts.fetchStatus(m[1], url)) return resp(opts.fetchStatus(m[1], url), '{}');
        if (m[2].indexOf('alt=media') === 0) {
          const rg = /^bytes=(\d+)-(\d+)$/.exec((o.headers || {}).Range || '');
          const mode = opts.rangeMode || 'honor';
          if (mode === '416') return resp(416, '');
          if (mode === 'ignore') return resp(200, '', Array.from(f.bytes));
          let part = f.bytes.slice(+rg[1], +rg[2] + 1);
          if (mode === 'short') part = part.slice(0, part.length - 1);
          return resp(206, '', Array.from(part));
        }
        if (m[2].indexOf('fields=parents') === 0) return resp(200, JSON.stringify({ parents: f.parents || [] }));
        return resp(200, JSON.stringify({ id: m[1], name: f.name, mimeType: f.mimeType, size: f.size === undefined ? undefined : String(f.size), ownedByMe: f.ownedByMe, trashed: f.trashed, parents: f.parents }));
      }
    },
    Drive: {
      Files: {
        list: o => {
          const fid = /'([^']+)' in parents/.exec(o.q)[1];
          const all = (lists[fid] || []);
          const page = opts.listPage || 200;
          const start = o.pageToken ? Number(o.pageToken) : 0;
          return { files: all.slice(start, start + page), nextPageToken: start + page < all.length ? String(start + page) : undefined };
        }
      }
    }
  });
  vm.runInContext(rlSrc + '\n' + proxySrc, ctx);
  return { ctx, calls, store, run: code => vm.runInContext(code, ctx), call: (fn, ...a) => ctx[fn](...a) };
}
const ROOT = vm.runInNewContext(proxySrc + ';DRIVE_PROXY_ROOTS_')[0];
const inRoot = (extra) => Object.assign({ parents: [ROOT] }, extra);

// ---- router text (Acceptance 5)
{
  const a = router.indexOf("action === 'driveProbe'"), b = router.indexOf('// IMAGE UPLOAD GROUP'), c = router.indexOf('// LOCALIZED LOCK GROUP');
  const blk = router.slice(a, b);
  t('router: driveProbe block before IMAGE UPLOAD GROUP', a > 0 && b > a);
  t('router: blocks sit before LOCALIZED LOCK GROUP', b < c);
  t('router: both actions present in slice', blk.indexOf("action === 'drivePdfChunk'") > 0);
  t('router: no tryLock/LockService in slice', !/tryLock|LockService/.test(blk));
}

// ---- parseDriveLink_ table
{
  const e = mkEnv(), I = id('a'), P = (x) => JSON.parse(JSON.stringify(e.call('parseDriveLink_', x)));
  const has = (r, k, i, rk) => r.ok && r.kind === k && r.id === i && r.resourceKey === (rk || '');
  t('parse: /file/d/<id>/view', has(P(`https://drive.google.com/file/d/${I}/view?usp=sharing`), 'file', I));
  t('parse: open?id=', has(P(`https://drive.google.com/open?id=${I}`), 'unknown', I));
  t('parse: uc?export=download&id=', has(P(`https://drive.google.com/uc?export=download&id=${I}`), 'unknown', I));
  t('parse: /drive/folders/', has(P(`https://drive.google.com/drive/folders/${I}`), 'folder', I));
  t('parse: /drive/u/1/folders/ + resourcekey', has(P(`https://drive.google.com/drive/u/1/folders/${I}?resourcekey=abc`), 'folder', I, 'abc'));
  t('parse: folderview?id=', has(P(`https://drive.google.com/folderview?id=${I}`), 'folder', I));
  t('parse: bare 33-char id', has(P(I), 'unknown', I));
  t('parse: docs document -> not ok', P(`https://docs.google.com/document/d/${I}/edit`).ok === false);
  t('parse: foreign host -> not ok', P(`https://evil.example/file/d/${I}`).ok === false);
  t('parse: garbage/empty/3000-char -> not ok', !P('not a link').ok && !P('').ok && !P('a'.repeat(3000)).ok && !P(null).ok);
  t('parse: short id (<25) -> not ok', !P('abc123').ok && !P('https://drive.google.com/file/d/abc123/view').ok);
}

// ---- probe outcomes (Acceptance 7) + allowlist
{
  const I = (c) => id(c);
  const world = {
    [I('p')]: inRoot({ name: 'a.pdf', mimeType: PDF, size: 1000, ownedByMe: false }),
    [I('t')]: inRoot({ name: 'a.txt', mimeType: 'text/plain', size: 10 }),
    [I('b')]: inRoot({ name: 'big.pdf', mimeType: PDF, size: 50 * 1024 * 1024 + 1 }),
    [I('o')]: inRoot({ name: 'own.pdf', mimeType: PDF, size: 10, ownedByMe: true }),
    [I('g')]: inRoot({ name: 'gone.pdf', mimeType: PDF, size: 10, trashed: true }),
    [I('f')]: inRoot({ name: 'folder', mimeType: FOLDER }),
    [I('F')]: inRoot({ name: 'ownfolder', mimeType: FOLDER, ownedByMe: true }),
    [I('x')]: { name: 'outside.pdf', mimeType: PDF, size: 10, parents: [I('y')] },
    [I('y')]: { name: 'outfolder', mimeType: FOLDER, parents: ['z'.repeat(33)] },
    ['z'.repeat(33)]: { name: 'top', mimeType: FOLDER, parents: [] }
  };
  const items = [];
  for (let i = 0; i < 150; i++) items.push({ id: 'L' + String(i).padStart(32, '0'), name: 'n' + i, mimeType: PDF, size: '5', ownedByMe: false });
  const lists = {
    [I('f')]: [
      { id: I('1'), name: 'x.pdf', mimeType: PDF, size: '42', ownedByMe: false },
      { id: I('2'), name: 'mine.pdf', mimeType: PDF, size: '7', ownedByMe: true },
      { id: I('3'), name: 'sub', mimeType: FOLDER },
      { id: I('4'), name: 'y.pdf', mimeType: PDF, size: '9' }
    ],
    [ROOT]: items
  };
  world[ROOT] = { name: 'root', mimeType: FOLDER, parents: [] };
  const e = mkEnv({ world, lists, listPage: 3 });
  const P = (l) => JSON.parse(JSON.stringify(e.call('driveProbeCore_', l)));
  const r = P(I('p'));
  t('probe: pdf ok', r.result === 'success' && r.kind === 'file' && r.files.length === 1 && r.files[0].size === 1000 && r.maxBytes === 52428800 && r.chunkBytes === 4194304);
  t('probe: non-pdf -> not_pdf', P(I('t')).message === 'not_pdf');
  t('probe: over cap -> too_large', P(I('b')).message === 'too_large');
  t('probe: 404 -> drive_no_access', P(id('9')).message === 'drive_no_access');
  t('probe: trashed -> drive_no_access', P(I('g')).message === 'drive_no_access');
  t('probe: 403 -> drive_no_access', mkEnv({ world, fetchStatus: () => 403 }).call('driveProbeCore_', I('p')).message === 'drive_no_access');
  t('probe: 500 -> drive_error', mkEnv({ world, fetchStatus: () => 500 }).call('driveProbeCore_', I('p')).message === 'drive_error');
  t('probe: ownedByMe file -> private_file', P(I('o')).message === 'private_file');
  t('probe: ownedByMe folder -> private_file', P(I('F')).message === 'private_file');
  t('probe: bad link -> bad_link', P('nope').message === 'bad_link');
  const fl = P(`https://drive.google.com/drive/folders/${I('f')}`);
  t('probe: folder lists pdfs+subfolders, 2 pages, skips owned', fl.kind === 'folder' && fl.files.length === 2 && fl.folders.length === 1 && fl.files[1].id === I('4') && fl.files[0].size === 42 && !fl.truncated);
  const tr = P(ROOT);
  t('probe: root folder 150 items truncates at 100', tr.result === 'success' && tr.files.length + tr.folders.length === 100 && tr.truncated === true);
  // allowlist
  t('allow: file outside roots -> not_allowed_source', P(I('x')).message === 'not_allowed_source');
  t('allow: folder outside roots -> not_allowed_source', P(I('y')).message === 'not_allowed_source');
  t('allow: root id itself is allowed', P(ROOT).result === 'success');
}

// ---- allowlist: chain depth + cache
{
  const build = (rootLevel) => { // ROOT appears at ancestor level `rootLevel` (1 = direct parent)
    const w = {}; const ids = [];
    for (let i = 1; i < rootLevel; i++) ids.push(id(String.fromCharCode(96 + i)) + 'L' + i);
    ids.forEach((cid, i) => { w[cid] = { name: 'd', mimeType: FOLDER, parents: [ids[i + 1] || ROOT] }; });
    const fid = id('Q');
    w[fid] = { name: 'q.pdf', mimeType: PDF, size: 10, parents: [ids[0] || ROOT] };
    return { w, fid };
  };
  const d8 = build(8), d9 = build(9), d3 = build(3);
  t('depth: root at level 8 allowed', mkEnv({ world: d8.w }).call('driveProbeCore_', d8.fid).result === 'success');
  t('depth: root at level 9 rejected (cap)', mkEnv({ world: d9.w }).call('driveProbeCore_', d9.fid).message === 'not_allowed_source');
  const e = mkEnv({ world: d3.w });
  const walk = () => e.calls.filter(c => c.url.indexOf('fields=parents') > 0).length;
  const r1 = e.call('driveProbeCore_', d3.fid), w1 = walk();
  const r2 = e.call('driveProbeCore_', d3.fid), w2 = walk();
  t('cache: chain of 3 ok, 2 ancestor fetches first time', r1.result === 'success' && w1 === 2, w1);
  t('cache: second probe does zero extra parent fetches', r2.result === 'success' && w2 === w1, w2);
  const eNo = mkEnv({ world: d9.w });
  eNo.call('driveProbeCore_', d9.fid); const n1 = eNo.calls.length;
  eNo.call('driveProbeCore_', d9.fid);
  t('cache: negative result cached too (only meta refetched)', eNo.calls.length - n1 === 1, eNo.calls.length - n1);
  const eErr = mkEnv({ world: d3.w, fetchStatus: (i, u) => (u.indexOf('fields=parents') > 0 ? 500 : 0) });
  t('walk: 500 on ancestor -> drive_error', eErr.call('driveProbeCore_', d3.fid).message === 'drive_error');
  t('walk: error not cached', !Object.keys(eErr.store).some(k => k.indexOf('dp_par_') === 0));
  // chunk path enforces allowlist too
  const out = mkEnv({ world: { [id('x')]: { name: 'o.pdf', mimeType: PDF, size: 10, parents: [id('y')], bytes: Buffer.alloc(10) }, [id('y')]: { mimeType: FOLDER, parents: [] } } });
  t('allow: chunk of outside file -> not_allowed_source, no media fetch', out.call('drivePdfChunkCore_', id('x'), 0, 10).message === 'not_allowed_source' && !out.calls.some(c => c.url.indexOf('alt=media') > 0));
}

// ---- chunk outcomes (Acceptance 8)
{
  const SIZE = 9 * 1024 * 1024, big = Buffer.alloc(SIZE);
  for (let i = 0; i < SIZE; i += 4093) big[i] = (i / 4093) & 255; // deterministic non-uniform fill
  big[SIZE - 1] = 77;
  const BIG = id('B'), SM = id('S');
  const small = Buffer.from(Array.from({ length: 1000 }, (_, i) => i & 255));
  const mk = (mode) => mkEnv({ rangeMode: mode, world: { [BIG]: inRoot({ name: 'b.pdf', mimeType: PDF, size: SIZE, bytes: big }), [SM]: inRoot({ name: 's.pdf', mimeType: PDF, size: 1000, bytes: small }) } });
  const e = mk();
  const C = (...a) => JSON.parse(JSON.stringify(e.call('drivePdfChunkCore_', ...a)));
  const parts = []; let off = 0, guard = 0, lens = [], last, rangeOk = true, bearerOk = true;
  while (guard++ < 10) {
    const r = C(BIG, off, 5 * 1024 * 1024); // asks 5MB -> clamped to 4MB
    if (r.result !== 'success') { last = r; break; }
    const mc = e.calls.filter(c => c.url.indexOf('alt=media') > 0).pop();
    rangeOk = rangeOk && mc.headers.Range === `bytes=${off}-${Math.min(off + 4194304, SIZE) - 1}`;
    bearerOk = bearerOk && mc.headers.Authorization === 'Bearer TOKEN';
    parts.push(Buffer.from(r.b64, 'base64')); lens.push(r.length); off += r.length; last = r;
    if (r.done) break;
  }
  t('chunk: Range header exact + Bearer present', rangeOk && bearerOk);
  t('chunk: 5MB request clamped to 4194304; last chunk shorter', lens.join() === '4194304,4194304,1048576' && last.done === true && last.totalSize === SIZE, lens.join());
  t('chunk: 9MB reassembled equals original', Buffer.concat(parts).equals(big));
  t('chunk: offset>=totalSize -> bad_range', C(BIG, SIZE, 10).message === 'bad_range');
  t('chunk: bad offset/length -> bad_range', C(BIG, -1, 10).message === 'bad_range' && C(BIG, 1.5, 10).message === 'bad_range' && C(BIG, undefined, 10).message === 'bad_range' && C(BIG, 0, 0).message === 'bad_range');
  t('chunk: bad id / resourceKey -> bad_link', C('short', 0, 10).message === 'bad_link' && C(BIG, 0, 10, 'bad key!').message === 'bad_link');
  t('chunk: missing length defaults to chunk max', C(BIG, 0).length === 4194304);
  const s200 = mk('ignore').call('drivePdfChunkCore_', SM, 100, 50);
  t('chunk: 200 response to Range request sliced correctly', s200.result === 'success' && Buffer.from(s200.b64, 'base64').equals(small.slice(100, 150)));
  t('chunk: 416 -> bad_range', mk('416').call('drivePdfChunkCore_', SM, 0, 50).message === 'bad_range');
  t('chunk: short body -> drive_error', mk('short').call('drivePdfChunkCore_', SM, 0, 50).message === 'drive_error');
  const ec = mk(); ec.call('drivePdfChunkCore_', SM, 0, 100); const n1 = ec.calls.length; ec.call('drivePdfChunkCore_', SM, 100, 100);
  t('chunk: meta cache hit -> 1 UrlFetch on second chunk (first = 2)', n1 === 2 && ec.calls.length - n1 === 1, n1 + '/' + (ec.calls.length - n1));
  t('chunk: owned pdf -> private_file, non-pdf -> not_pdf', mkEnv({ world: { [SM]: inRoot({ mimeType: PDF, size: 10, ownedByMe: true }) } }).call('drivePdfChunkCore_', SM, 0, 5).message === 'private_file'
    && mkEnv({ world: { [SM]: inRoot({ mimeType: 'text/plain', size: 10 }) } }).call('drivePdfChunkCore_', SM, 0, 5).message === 'not_pdf');
  const rk = mk(); rk.call('drivePdfChunkCore_', SM, 0, 5, 'abc');
  t('chunk: resource key header sent', rk.calls.every(c => c.headers['X-Goog-Drive-Resource-Keys'] === SM + '/abc'));
}

// ---- auth (Acceptance 9)
{
  const tokens = { T1: { email: 'a@kkumail.com' }, T2: { email: 'a@kkumail.com' }, T3: { email: 'b@kkumail.com' } };
  const e = mkEnv({ tokens });
  const A = (d, p, n) => JSON.parse(JSON.stringify(e.call('driveProxyAuth_', d, p, n)));
  t('auth: missing token -> session_expired', A({}, 'rl_dprobe_', 30).error === 'session_expired');
  t('auth: invalid token -> session_expired', A({ sessionToken: 'BAD' }, 'rl_dprobe_', 30).error === 'session_expired');
  t('auth: valid token -> user from session', A({ sessionToken: 'T1', email: 'evil@x' }, 'rl_dprobe_', 30).user.email === 'a@kkumail.com');
  const ep = mkEnv({ tokens });
  let ok = 0; for (let i = 0; i < 40; i++) { const r = ep.call('driveProxyAuth_', { sessionToken: i % 2 ? 'T1' : 'T2' }, 'rl_dprobe_', ep.ctx.DRIVE_PROXY_PROBE_PER_HOUR_); if (r.user) ok++; }
  t('auth: probe 30/hr per email across 2 tokens', ok === 30, ok);
  t('auth: other email unaffected', !!ep.call('driveProxyAuth_', { sessionToken: 'T3' }, 'rl_dprobe_', 30).user);
  const ec = mkEnv({ tokens });
  ok = 0; for (let i = 0; i < 200; i++) { const r = ec.call('driveProxyAuth_', { sessionToken: i % 2 ? 'T1' : 'T2' }, 'rl_dpchunk_', ec.ctx.DRIVE_PROXY_CHUNK_PER_HOUR_); if (r.user) ok++; }
  t('auth: chunk 160/hr per email across 2 tokens', ok === 160, ok);
  const ef = mkEnv({ tokens });
  let expired = 0, limited = 0;
  for (let i = 0; i < 310; i++) { const r = ef.call('driveProxyAuth_', { sessionToken: 'BAD' }, 'rl_dprobe_', 30); if (r.error === 'session_expired') expired++; else if (r.error === 'rate_limited') limited++; }
  t('auth: pre-auth flood limit 300 per token', expired === 300 && limited === 10, expired + '/' + limited);
  const en = mkEnv({ tokens }); let nExp = 0;
  for (let i = 0; i < 305; i++) if (en.call('driveProxyAuth_', {}, 'rl_dprobe_', 30).error === 'session_expired') nExp++;
  t('auth: tokenless calls share anon bucket (300)', nExp === 300, nExp);
  // no secret in error output
  const errs = [];
  const ee = mkEnv({ world: { [id('s')]: inRoot({ mimeType: PDF, size: 5 }) }, fetchStatus: () => 500 });
  errs.push(ee.call('driveProbeCore_', id('s')), ee.call('drivePdfChunkCore_', id('s'), 0, 5), ee.call('driveProxyOut_', { result: 'error', message: 'session_expired' }));
  errs.push(JSON.parse(JSON.stringify(A({ sessionToken: 'BAD' }, 'rl_dprobe_', 30))));
  t('error JSON never contains Bearer/TOKEN', !/Bearer|TOKEN/.test(JSON.stringify(errs)));
}

console.log(fail ? 'FAILED ' + fail : 'all assertions passed');
process.exitCode = fail ? 1 : 0;
