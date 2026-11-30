/* =========================================
   Question Verification — 2-Model Debate + Arbiter (admin-tier, lock-free LLM)
   =========================================
   Flow:
   1. Solve with Solver A then Solver B. Each runs a fallback chain: requested model → one IntelSphere
      fallback → Google AI Studio (AI_Config) model. Every IntelSphere call is strict (no silent provider
      rotation), so solver.model is always the model that actually answered.
   2. Solver B never reuses Solver A's served model (no false consensus); fallbacks prefer another provider.
   3. Auto-approve only when both match AND match DB answer; else escalate to the judge, whose chain
      excludes both solvers' served models.
   4. Image questions (q.imageUrls, from the saved sheet row — never from the client): chains keep only
      vision-capable candidates; images are delivered strictly (IntelSphere throws instead of answering
      blind; AI Studio gets fetched data URIs). Transport per VERIFY_IMAGE_TRANSPORT.
   Auth: verifyAdmin OR verifySessionToken (admin) / verifyAnySession (student, verify-student.gs)
   Lock: none around LLM calls.
*/

// Candidate model id: plain id = IntelSphere; "aistudio:<id>" = personal Google AI Studio pool (AI_Config/AI_Models).
var VERIFY_AISTUDIO_PREFIX = 'aistudio:';
var VERIFY_DEFAULTS = { solverA: 'deepseek-v4.1-flash-maas', solverB: 'gemini-4-argon', judge: 'aistudio:gemini-3.5-flash' };
var VERIFY_FALLBACKS = {
  solverA: ['glm-5.2-maas', 'qwen3.8-27b', 'grok-4.7'],
  solverB: ['grok-4.7', 'gemini-3.8-flash', 'glm-5.2-maas']
};
// Q3 (2026-11-29): once the IntelSphere part of a chain is exhausted, cross into AI_Config.
var VERIFY_CROSS_POOL = ['aistudio:gemini-3.5-flash', 'aistudio:gemini-3.5-flash-lite'];
var VERIFY_JUDGE_FALLBACKS = ['aistudio:gemini-3.5-flash', 'gemini-3.8-flash', 'aistudio:gemini-3.5-flash-lite'];
var VERIFY_AISTUDIO_JUDGES = ['aistudio:gemini-3.5-flash', 'aistudio:gemini-3.5-flash-lite'];
var VERIFY_SOLVER_INTELSPHERE_MAX = 2; // requested + 1 IntelSphere fallback, then 1 AI Studio → ≤3 calls per solver
var VERIFY_JUDGE_MAX = 2;
// Q4: students may pick, but only from this list (∩ live catalog). Small gemma models are excluded on purpose.
var VERIFY_STUDENT_MODEL_WHITELIST = ['deepseek-v4.1-flash-maas', 'gemini-4-argon', 'gemini-3.8-flash', 'grok-4.7', 'glm-5.2-maas', 'qwen3.8-27b'];

// How IntelSphere candidates receive images: 'https' (lh3 image_url) | 'data' (base64 data: URI) | 'none'
// (IntelSphere treated as non-vision; only aistudio:* reads images). Set from the gateway probe result.
// AI Studio always gets data URIs.
var VERIFY_IMAGE_TRANSPORT = 'https';
var VERIFY_MAX_IMAGES = 4;

function isAIStudioCandidate_(m) { return String(m || '').indexOf(VERIFY_AISTUDIO_PREFIX) === 0; }

function verifyCandidateVision_(m) {
  return isAIStudioCandidate_(m) ? true : (VERIFY_IMAGE_TRANSPORT !== 'none' && isVisionModel(m));
}

// {id: 'A เริ่มต้น · อ่านรูปได้'} — short Thai role/capability label for every option id
function verifyModelHints_(ids, defaults) {
  var out = {};
  ids.forEach(function (id) {
    var parts = [];
    if (id === defaults.solverA) parts.push('A เริ่มต้น');
    if (id === defaults.solverB) parts.push('B เริ่มต้น');
    if (id === defaults.judge) parts.push('ผู้ตัดสินเริ่มต้น');
    parts.push(verifyCandidateVision_(id) ? 'อ่านรูปได้' : 'ไม่อ่านรูป');
    out[id] = parts.join(' · ');
  });
  return out;
}

function verifyCandidateProvider_(m) {
  return isAIStudioCandidate_(m) ? 'AIStudio' : (inferProviderFromModel(m) || '?');
}

function verifyUniq_(arr) {
  var out = [];
  for (var i = 0; i < arr.length; i++) if (arr[i] && out.indexOf(arr[i]) < 0) out.push(arr[i]);
  return out;
}

// Live IntelSphere model ids of ACTIVE providers only.
function verifyLiveModels_(catalog) {
  var out = [];
  for (var i = 0; i < INTELSPHERE_PROVIDER_PRIORITY.length; i++) {
    var list = (catalog && catalog[INTELSPHERE_PROVIDER_PRIORITY[i]]) || [];
    for (var j = 0; j < list.length; j++) out.push(list[j]);
  }
  return out;
}

// What a client may pick. Students: whitelist ∩ live. Judge may additionally be an AI Studio model.
function verifyModelOptions_(catalog, isStudent) {
  var live = verifyLiveModels_(catalog);
  var solvers = isStudent ? VERIFY_STUDENT_MODEL_WHITELIST.filter(function (m) { return live.indexOf(m) >= 0; }) : live;
  var judges = VERIFY_AISTUDIO_JUDGES.concat(solvers);
  var ids = verifyUniq_(solvers.concat(judges));
  return {
    solvers: solvers, judges: judges, defaults: VERIFY_DEFAULTS,
    hints: verifyModelHints_(ids, VERIFY_DEFAULTS),
    vision: ids.filter(verifyCandidateVision_)
  };
}

// Untrusted client pick → {solverA, solverB, judge}. Anything off-list silently becomes the default;
// the payload's requested/served fields show the user what actually ran.
function resolveVerifyModels_(req, isStudent, catalog) {
  req = req || {};
  var opts = verifyModelOptions_(catalog, isStudent);
  function pick(v, allowed, dflt) { v = String(v || ''); return allowed.indexOf(v) >= 0 ? v : dflt; }
  var a = pick(req.solverA, opts.solvers, VERIFY_DEFAULTS.solverA);
  var b = pick(req.solverB, opts.solvers, VERIFY_DEFAULTS.solverB);
  if (b === a) b = (a === VERIFY_DEFAULTS.solverB) ? VERIFY_DEFAULTS.solverA : VERIFY_DEFAULTS.solverB;
  var j = pick(req.judge, opts.judges, VERIFY_DEFAULTS.judge);
  return { solverA: a, solverB: b, judge: j };
}

// Ordered candidates for one solver. otherServed = Solver A's served model (only for B): never reused,
// and B's fallbacks prefer a provider different from A's.
// needVision (image question): intel candidates and judges are limited to vision-capable models.
function buildSolverChain_(requested, fallbacks, otherServed, needVision) {
  var avoidProvider = otherServed ? verifyCandidateProvider_(otherServed) : null;
  var fb = fallbacks.filter(function (m) { return m !== requested; });
  if (avoidProvider) {
    fb = fb.filter(function (m) { return verifyCandidateProvider_(m) !== avoidProvider; })
      .concat(fb.filter(function (m) { return verifyCandidateProvider_(m) === avoidProvider; }));
  }
  var intel = verifyUniq_([requested].concat(fb)).filter(function (m) { return !isAIStudioCandidate_(m) && m !== otherServed; });
  if (needVision) intel = intel.filter(verifyCandidateVision_);
  var cross = VERIFY_CROSS_POOL.filter(function (m) { return m !== otherServed; });
  return intel.slice(0, VERIFY_SOLVER_INTELSPHERE_MAX).concat(cross.slice(0, 1));
}

function buildJudgeChain_(requested, solverServed, needVision) {
  var c = verifyUniq_([requested].concat(VERIFY_JUDGE_FALLBACKS))
    .filter(function (m) { return solverServed.indexOf(m) < 0; });
  if (needVision) c = c.filter(verifyCandidateVision_);
  return c.slice(0, VERIFY_JUDGE_MAX);
}

// Sheet `img` field (`///`-joined) → {urls:[canonical lh3 urls]} or {reason}. Only Drive-hosted raster
// images are verifiable; require_img / PDF / preview / non-Drive urls / too many → reason.
function verifyParseImages_(imgField) {
  var parts = String(imgField == null ? '' : imgField).split('///')
    .map(function (s) { return s.trim(); }).filter(function (s) { return s; });
  if (!parts.length) return { urls: [] };
  var low = parts.map(function (s) { return s.toLowerCase(); });
  if (low.some(function (s) { return s.indexOf('require_img') >= 0; })) return { reason: 'require_img' };
  if (low.some(function (s) { return s.indexOf('.pdf') >= 0 || s.indexOf('/preview') >= 0; })) return { reason: 'pdf' };
  var urls = [];
  for (var i = 0; i < parts.length; i++) {
    var m = parts[i].match(/\/d\/([A-Za-z0-9_-]+)/) || parts[i].match(/[?&]id=([A-Za-z0-9_-]+)/);
    if (!m) return { reason: 'unsupported_image' };
    urls.push('https://lh3.googleusercontent.com/d/' + m[1] + '=w1000');
  }
  if (urls.length > VERIFY_MAX_IMAGES) return { reason: 'too_many_images' };
  return { urls: urls };
}

// data: URIs of q.imageUrls (memoized on q). Throws (no url in message) so a blind answer is impossible.
function verifyImageData_(q) {
  if (q._imgData) return q._imgData;
  q._imgData = q.imageUrls.map(function (u) {
    var r = UrlFetchApp.fetch(u, { muteHttpExceptions: true });
    var blob = r.getResponseCode() === 200 ? r.getBlob() : null;
    var mime = blob ? String(blob.getContentType() || '') : '';
    if (!blob || mime.indexOf('image/') !== 0) throw new Error('image fetch failed');
    return 'data:' + mime + ';base64,' + Utilities.base64Encode(blob.getBytes());
  });
  return q._imgData;
}

// Images to hand to one candidate (null = none).
function verifyImagesFor_(q, candidate) {
  if (!q || !q.imageUrls || !q.imageUrls.length) return null;
  if (isAIStudioCandidate_(candidate)) return verifyImageData_(q);
  return VERIFY_IMAGE_TRANSPORT === 'data' ? verifyImageData_(q) : q.imageUrls;
}

// One call on exactly one model. Returns raw text; throws on any failure so the chain moves on.
// q (optional): carries imageUrls; image questions are delivered strictly or the candidate fails.
function callVerifyModel_(prompt, candidate, q) {
  if (isAIStudioCandidate_(candidate)) {
    var model = candidate.slice(VERIFY_AISTUDIO_PREFIX.length);
    var keyInfo = getAvailableAIKey('Gemini', model);
    if (!keyInfo || keyInfo.model !== model) throw new Error('no AI Studio quota for ' + model);
    keyInfo.fallbackModels = []; // pin: callGeminiAI must not answer with a different model
    return callGeminiAI(prompt, keyInfo, verifyImagesFor_(q, candidate));
  }
  var imgs = verifyImagesFor_(q, candidate);
  var raw = executeChatbotQuery(prompt, candidate, 1, null, imgs, { strict: true, requireImages: !!imgs });
  if (raw.servedModel !== candidate) throw new Error('served ' + raw.servedModel + ' instead of ' + candidate);
  if (imgs && raw.imagesSent !== true) throw new Error('images not delivered to ' + candidate);
  return raw.content;
}

// Try candidates in order; errors[] collects {model, error} per failed candidate.
function runVerifyChain_(chain, attemptFn, errors) {
  for (var i = 0; i < chain.length; i++) {
    if (i > 0 && execBudgetExhausted_()) { errors.push({ model: chain[i], error: 'time budget exhausted' }); break; }
    try { return attemptFn(chain[i]); }
    catch (e) { errors.push({ model: chain[i], error: e.message || String(e) }); }
  }
  return null;
}

function verifySolverOut_(s) {
  return { model: s.model, requested: s.requested, fallbackUsed: s.model !== s.requested, choice: s.choice, rationale: s.rationale };
}

// base (qid/requested/solverErrors) + flow fields + fallbackUsed (any served model ≠ requested)
function verifyEntry_(base, fields) {
  var out = {};
  for (var k in base) out[k] = base[k];
  for (var f in fields) if (fields[f] !== undefined) out[f] = fields[f];
  var fb = (fields.solvers || []).some(function (s) { return s.fallbackUsed; });
  if (fields.judgeUsed && fields.judgeModel !== base.requested.judge) fb = true;
  out.fallbackUsed = fb;
  // Admin: images exist but could not be delivered (require_img/pdf/non-Drive/>4/qid not found).
  // Verdict is text-only — flag it and never report consensus-verified (admin must review).
  if (base.imageSkipped) {
    out.textOnly = true;
    if (out.confidence === 'consensus-verified') out.confidence = 'needs-review';
  }
  return out;
}

/**
 * Orchestrator: verify a batch of questions
 * @param {Array} questions — [{qid, questionText, choices:[...], correctAnswer: N}]
 * @param {Object} adminUser — {email, role} from verifySession/verifyAdmin
 * @param {Object} models — resolved {solverA, solverB, judge} (resolveVerifyModels_); defaults when omitted
 * @returns {Object} {result, verified: [...], errors: [...]}
 */
function verifyQuestionBatch(questions, adminUser, models) {
  if (!Array.isArray(questions) || questions.length === 0) {
    return { result: 'error', message: 'questions array required' };
  }
  models = models || VERIFY_DEFAULTS;
  var verified = [];
  var errors = [];

  for (var i = 0; i < questions.length; i++) {
    var q = questions[i];
    // งบ execution ใกล้หมด — ข้อนี้ต้องยิง LLM อย่างน้อย 2 ครั้ง เริ่มไปก็โดน GAS ตัดกลางคัน
    // ใช้ continue ไม่ใช่ break เพื่อให้ทุกข้อที่เหลือมี entry ใน errors[] (frontend อ่าน errors[0].error)
    if (execRemainingMs_() < 30000) {
      errors.push({ qid: q.qid, error: 'งบเวลาประมวลผลใกล้หมด — ข้อนี้ยังไม่ได้ตรวจ กรุณาลองใหม่อีกครั้ง' });
      continue;
    }
    try {
      var solverErrors = [];
      var needVision = !!(q.imageUrls && q.imageUrls.length);
      if (needVision) {
        [models.solverA, models.solverB].forEach(function (m) {
          if (!verifyCandidateVision_(m)) solverErrors.push({ model: m, error: 'ไม่รองรับรูปภาพ — ใช้โมเดลสำรอง' });
        });
      }
      var solveA = runVerifyChain_(buildSolverChain_(models.solverA, VERIFY_FALLBACKS.solverA, null, needVision),
        function (m) { return solveWithModel_(q, m, models.solverA); }, solverErrors);
      var solveB = runVerifyChain_(buildSolverChain_(models.solverB, VERIFY_FALLBACKS.solverB, solveA ? solveA.model : null, needVision),
        function (m) { return solveWithModel_(q, m, models.solverB); }, solverErrors);

      if (!solveA && !solveB) {
        throw new Error('ทั้งสองโมเดลตอบไม่สำเร็จ — ' + solverErrors.map(function (x) {
          return x.model + ': ' + x.error;
        }).join(' | '));
      }

      var base = {
        qid: q.qid,
        requested: { solverA: models.solverA, solverB: models.solverB, judge: models.judge },
        solverErrors: solverErrors,
        imageCount: needVision ? q.imageUrls.length : 0,
        imageSkipped: q.imageSkipped
      };

      // เหลือโมเดลเดียว = ไม่มีสัญญาณ consensus เลย ห้ามส่งเข้า judge
      // (buildJudgePrompt_ ออกแบบมาสำหรับสองความเห็น จะตัดสินมั่นใจเกินจริงจากความเห็นเดียว)
      if (!solveA || !solveB) {
        var only = solveA || solveB;
        verified.push(verifyEntry_(base, {
          verifiedAnswer: only.choice,
          confidence: 'single-model',
          models: [only.model],
          judgeUsed: false,
          solvers: [verifySolverOut_(only)],
          rationale: only.rationale || ''
        }));
        continue;
      }

      var dbAnswer = Number(q.correctAnswer);
      var solvers = [verifySolverOut_(solveA), verifySolverOut_(solveB)];
      var servedPair = [solveA.model, solveB.model];

      // 2) Auto-approve path: both match AND agree with DB
      if (solveA.choice === solveB.choice && solveA.choice === dbAnswer) {
        verified.push(verifyEntry_(base, {
          verifiedAnswer: solveA.choice,
          confidence: 'consensus-verified',
          models: servedPair,
          judgeUsed: false,
          solvers: solvers,
          rationale: solveA.rationale || ''
        }));
        continue;
      }

      // 3) Escalate to judge — chain excludes both solvers' served models (independent arbiter)
      var judgeErrors = [];
      var judgeRes = runVerifyChain_(buildJudgeChain_(models.judge, servedPair, needVision),
        function (m) { return judgeDisagreement_(q, solveA, solveB, m); }, judgeErrors);
      var judgeError = judgeRes ? null
        : (judgeErrors.map(function (x) { return x.model + ': ' + x.error; }).join(' | ') || 'no independent judge available');

      if (!judgeRes) {
        // A===B ≠ DB + judge ล่ม → เชื่อ solver consensus (ทั้งคู่เห็นตรงกัน) ไม่ fallback ไป DB ที่โมเดลปฏิเสธ
        // frontend: confidence นี้ขึ้น badge เหลือง + เปิดปุ่ม Apply (admin ยังต้องกดยืนยัน)
        if (solveA.choice === solveB.choice && solveA.choice !== dbAnswer) {
          verified.push(verifyEntry_(base, {
            verifiedAnswer: solveA.choice,
            confidence: 'solver-consensus-unjudged',
            judgeError: judgeError,
            models: servedPair,
            judgeModel: models.judge,
            judgeUsed: false,
            solvers: solvers,
            rationale: solveA.rationale || solveB.rationale || ''
          }));
          continue;
        }
        // A≠B + judge ล่ม = ยังไม่ verified. verifiedAnswer คืนเฉลยเดิมใน DB ไว้เป็น
        // placeholder ให้ frontend เรนเดอร์ได้เท่านั้น ห้ามตีความว่าผ่านการตรวจ
        // (frontend ต้องอ่าน confidence นี้แล้วขึ้น badge เตือน + ซ่อนปุ่ม Apply)
        verified.push(verifyEntry_(base, {
          verifiedAnswer: dbAnswer,
          confidence: 'judge-failed-fallback',
          judgeError: judgeError,
          models: servedPair,
          judgeModel: models.judge,
          judgeUsed: false,
          solvers: solvers,
          rationale: ''   // ไหลเข้า data('mv').explanation — ห้ามใส่ข้อความที่ยังไม่ผ่านการตัดสิน
        }));
        continue;
      }

      verified.push(verifyEntry_(base, {
        verifiedAnswer: judgeRes.verifiedAnswer,
        // confidence = สถานะ flow (frontend อ่านเพื่อเลือก badge); ความมั่นใจของ arbiter อยู่ที่ judgeConfidence
        confidence: 'debate-resolved',
        judgeConfidence: judgeRes.confidence,
        models: servedPair,
        judgeModel: judgeRes.model,
        judgeUsed: true,
        judgeErrors: judgeErrors.length ? judgeErrors : undefined,
        solvers: solvers,
        distractors: judgeRes.distractors || {},
        rationale: judgeRes.correctRationale || ''
      }));
    } catch (err) {
      errors.push({ qid: q.qid, error: err.message || String(err) });
    }
  }

  return { result: 'success', verified: verified, errors: errors };
}

/**
 * Parse LLM JSON tolerantly — strip ```json fences, grab first {...},
 * and if truncated, still pull verifiedAnswer/choice via regex.
 * Mirrors parseGlossaryJson / geminiFetchOnce_ expectJson recovery.
 * @returns {Object|null}
 */
function parseVerifyJson_(raw) {
  if (raw == null) return null;
  var text = String(raw).replace(/```json/gi, '').replace(/```/g, '').trim();
  // Drop leading prose before first { (some models preamble then JSON)
  var start = text.indexOf('{');
  var end = text.lastIndexOf('}');
  if (start >= 0 && end > start) {
    try { return JSON.parse(text.slice(start, end + 1)); } catch (e) { /* fall through */ }
  }
  // Truncated JSON — recover the fields we must have for a decision
  var out = null;
  var mAns = text.match(/"verifiedAnswer"\s*:\s*(\d+)/);
  var mChoice = text.match(/"choice"\s*:\s*(\d+|"[A-Za-z]"|"\d+")/);
  var mRat = text.match(/"correctRationale"\s*:\s*"((?:[^"\\]|\\.)*)"/) ||
             text.match(/"rationale"\s*:\s*"((?:[^"\\]|\\.)*)"/);
  var mConf = text.match(/"confidence"\s*:\s*"(high|moderate)"/i);
  if (mAns || mChoice) {
    out = {};
    if (mAns) out.verifiedAnswer = Number(mAns[1]);
    if (mChoice) {
      var c = mChoice[1];
      out.choice = (c.charAt(0) === '"') ? c.slice(1, -1) : Number(c);
    }
    if (mRat) {
      try { out.correctRationale = out.rationale = JSON.parse('"' + mRat[1] + '"'); }
      catch (e2) { out.correctRationale = out.rationale = mRat[1]; }
    }
    if (mConf) out.confidence = mConf[1].toLowerCase();
    out.distractors = {};
  }
  return out;
}

/**
 * Call one solver candidate (strict — answered by exactly this model or throws)
 * @returns {Object} {model: served, requested, choice: N, rationale: "..."}
 */
function solveWithModel_(q, model, requested) {
  var prompt = buildVerifyPrompt_(q);
  var content = callVerifyModel_(prompt, model, q);
  var parsed = parseVerifyJson_(content);
  if (!parsed) {
    throw new Error('Solver ' + model + ' returned non-JSON: ' + String(content || '').slice(0, 200));
  }
  var idx = normalizeChoiceIndex_(parsed.choice, q.choices.length);
  if (idx === null) {
    throw new Error('Solver ' + model + ' returned invalid choice: ' + parsed.choice);
  }
  return { model: model, requested: requested || model, choice: idx, rationale: String(parsed.rationale || '') };
}

/**
 * แปลงค่า choice ที่โมเดลคืนมาให้เป็น index 0-based
 * รับได้: number, ตัวเลขในรูป string ("2"), ตัวอักษร A/B/C
 * หมายเหตุ: ค่าที่อยู่ในช่วงอยู่แล้วจะไม่ถูกแตะ — เลข 1 แบบ 0-based กับแบบ 1-based
 * แยกจากกันไม่ได้ ถ้าเดาแล้วลบ 1 จะทำให้คำตอบที่ถูกอยู่แล้วกลายเป็นผิด
 * กรณีเดียวที่ยืนยันได้ว่าเป็น 1-based คือค่าเท่ากับจำนวนตัวเลือกพอดี (เกินช่วงบนไป 1)
 * @returns {number|null} index 0-based หรือ null ถ้าตีความไม่ได้
 */
function normalizeChoiceIndex_(raw, len) {
  var n = null;
  var fromLetter = false;
  if (typeof raw === 'number') {
    n = raw;
  } else if (typeof raw === 'string') {
    var t = raw.trim();
    if (/^[0-9]+$/.test(t)) {
      n = Number(t);
    } else if (/^[A-Za-z]$/.test(t)) {
      n = t.toUpperCase().charCodeAt(0) - 65; // A -> 0, B -> 1, C -> 2
      fromLetter = true;
    }
  }
  if (n === null || isNaN(n) || n !== Math.floor(n)) return null;
  if (n >= 0 && n < len) return n;
  // ตัวอักษรไม่มีปัญหา 0-based/1-based — 'E' ของข้อ 4 ตัวเลือกคือเกินช่วงจริง ไม่ใช่ off-by-one
  if (!fromLetter && n === len && len > 0) return n - 1; // 1-based ชัดเจน (4 ตัวเลือก แล้วตอบ 4)
  return null;
}

/**
 * Judge disagreement on one candidate model (AI Studio pool or strict IntelSphere)
 * @returns {Object} {model, verifiedAnswer: N, correctRationale: "...", distractors: {...}, confidence: "high"|"moderate"}
 */
function judgeDisagreement_(q, solveA, solveB, judgeModel) {
  var prompt = buildJudgePrompt_(q, solveA, solveB);
  var raw = callVerifyModel_(prompt, judgeModel, q);
  var parsed = parseVerifyJson_(raw);
  if (!parsed) {
    throw new Error('Judge returned non-JSON: ' + String(raw || '').slice(0, 200));
  }
  // รับ number หรือ string ("4"/"E") — ผ่าน normalize เดียวกับ solver
  var ans = normalizeChoiceIndex_(
    (typeof parsed.verifiedAnswer !== 'undefined') ? parsed.verifiedAnswer : parsed.choice,
    q.choices.length
  );
  if (ans === null) {
    throw new Error('Judge returned invalid verifiedAnswer: ' + parsed.verifiedAnswer);
  }
  return {
    model: judgeModel,
    verifiedAnswer: ans,
    correctRationale: parsed.correctRationale || parsed.rationale || '',
    distractors: parsed.distractors || {},
    confidence: parsed.confidence || 'moderate'
  };
}

function verifyImageNote_(q) {
  return 'The question includes ' + q.imageUrls.length + ' attached image(s); use them to answer.';
}

/**
 * Admin path only: attach images from the saved sheet row by qid. Client-supplied imageUrls /
 * imageSkipped are always discarded. Unresolvable images (or qid missing / not in sheet -> 'not_found')
 * leave the question text-only with imageSkipped=reason; verifyEntry_ then flags textOnly + caps confidence.
 */
function verifyAttachImagesAdmin_(questions) {
  if (!Array.isArray(questions)) return;
  var rows = null;
  questions.forEach(function (q) {
    if (!q || typeof q !== 'object') return;
    delete q.imageUrls; delete q.imageSkipped;
    if (!q.qid) { q.imageSkipped = 'not_found'; return; }
    if (rows === null) {
      try { rows = getAllQuestionsCached(null, null) || []; }
      catch (e) { rows = []; console.warn('verifyAttachImagesAdmin_: ' + (e.message || e)); }
    }
    var row = null;
    for (var i = 0; i < rows.length; i++) if (String(rows[i][0]) === String(q.qid)) { row = rows[i]; break; }
    if (!row) { q.imageSkipped = 'not_found'; return; }
    var p = verifyParseImages_(row[2]);
    if (p.urls && p.urls.length) q.imageUrls = p.urls;
    else if (p.reason) q.imageSkipped = p.reason;
  });
}

/** Build solver prompt (clinical reasoning style) */
function buildVerifyPrompt_(q) {
  var lines = [
    'You are a Medical Education Expert. Analyze this question and choose the single best answer.',
    '',
    'Question: ' + q.questionText
  ];
  if (q.imageUrls && q.imageUrls.length) lines.push(verifyImageNote_(q));
  lines.push('Choices:');
  for (var i = 0; i < q.choices.length; i++) {
    lines.push(i + ') ' + q.choices[i]);
  }
  // Inject reported-discrepancy context from edit-modal flow (askMultiAIForEditModal)
  var hasReported = (q.suggestedAnswer !== undefined && q.suggestedAnswer !== null && q.suggestedAnswer !== '') ||
                    (q.reportDetail && String(q.reportDetail).trim() !== '');
  if (hasReported) {
    lines.push('');
    lines.push('Reported Discrepancy:');
    if (q.suggestedAnswer !== undefined && q.suggestedAnswer !== null && q.suggestedAnswer !== '') {
      lines.push('- DB answer: ' + q.correctAnswer + ' — Student suggested: ' + q.suggestedAnswer);
    }
    if (q.reportDetail && String(q.reportDetail).trim() !== '') {
      lines.push('- Student report detail: ' + q.reportDetail);
    }
    lines.push('Explicitly compare the DB answer against the student\'s suggested correction. If the student is correct, pick the student\'s choice and cite why the DB is wrong.');
  }
  lines.push('');
  lines.push('Provide:');
  lines.push('1. Your answer (choice number, 0-based).');
  lines.push('2. Clinical rationale (pathophysiology, differential, guidelines) — max 5 sentences.');
  lines.push('');
  lines.push('Write all rationales in Thai mixed with English medical terminology in a single continuous paragraph (no bullet points or newlines).');
  lines.push('CRITICAL: Return ONLY raw JSON. No markdown fences. No prose. Schema: {"choice":N,"rationale":"..."}');
  return lines.join('\n');
}

/** Build judge prompt (arbiter transcript) */
function buildJudgePrompt_(q, solveA, solveB) {
  var lines = [
    'You are a Clinical Arbiter. Two models solved the same medical question and disagreed.',
    '',
    'Question: ' + q.questionText
  ];
  if (q.imageUrls && q.imageUrls.length) lines.push(verifyImageNote_(q));
  lines = lines.concat([
    'Choices: ' + JSON.stringify(q.choices),
    '',
    'Model A (' + solveA.model + ') chose ' + solveA.choice + ': "' + solveA.rationale + '"',
    'Model B (' + solveB.model + ') chose ' + solveB.choice + ': "' + solveB.rationale + '"'
  ]);
  // Inject reported-discrepancy context so judge weighs student's correction
  var hasReported = (q.suggestedAnswer !== undefined && q.suggestedAnswer !== null && q.suggestedAnswer !== '') ||
                    (q.reportDetail && String(q.reportDetail).trim() !== '');
  if (hasReported) {
    lines.push('');
    lines.push('Reported Discrepancy:');
    if (q.suggestedAnswer !== undefined && q.suggestedAnswer !== null && q.suggestedAnswer !== '') {
      lines.push('- DB answer: ' + q.correctAnswer + ' — Student suggested: ' + q.suggestedAnswer);
    }
    if (q.reportDetail && String(q.reportDetail).trim() !== '') {
      lines.push('- Student report detail: ' + q.reportDetail);
    }
    lines.push('Explicitly compare the DB answer against the student\'s suggested correction. If the student is correct, pick the student\'s choice and cite why the DB is wrong.');
  }
  lines.push('');
  lines.push('Which answer is clinically correct? Provide:');
  lines.push('1. Verified answer (choice number, 0-based).');
  lines.push('2. Why the correct answer is right (causal mechanism) — max 4 sentences.');
  lines.push('3. Why each wrong choice is a distractor — one short sentence each.');
  lines.push('4. Confidence: "high" (clear guideline) or "moderate" (clinical judgment call).');
  lines.push('');
  lines.push('Write all rationales in Thai mixed with English medical terminology in a single continuous paragraph (no bullet points or newlines).');
  lines.push('CRITICAL OUTPUT RULES:');
  lines.push('- Return ONLY a raw JSON object. No markdown. No ``` fences. No prose before/after.');
  lines.push('- Keep correctRationale under 600 characters and each distractor under 200 characters.');
  lines.push('- verifiedAnswer MUST be a bare number (e.g. 4), never a string.');
  lines.push('Schema:');
  lines.push('{"verifiedAnswer":N,"correctRationale":"...","distractors":{"0":"...","1":"..."},"confidence":"high"|"moderate"}');
  return lines.join('\n');
}
