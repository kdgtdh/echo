/**
 * 회의노트 처리 서버 (Google Apps Script)
 * - 앱(또는 아이폰 단축어)이 녹음 파일을 올리면 구글 드라이브 '회의노트' 폴더에 저장
 * - 1분마다 자동으로 받아쓰기 → 정리를 진행 (폰 화면을 꺼도 됨)
 * - 앱이 결과를 받아감
 *
 * 설치: 아래 GEMINI_KEY 에 키를 붙여넣고 → setup 실행 → 배포(웹 앱)
 */
const GEMINI_KEY = '여기에_Gemini_키_붙여넣기';
const MODEL = 'gemini-flash-latest';

const INLINE_LIMIT = 14 * 1024 * 1024; // 이보다 큰 녹음은 Gemini 파일 업로드 방식으로 보냄
const ACTIVE = ['queued', 'transcribing', 'summarizing'];
const WIN = 300; // 긴 녹음은 5분 구간씩 나눠서 받아씀 (한 번에 길게 받으면 답이 끊기거나 지어내는 일이 많아서)
const P = PropertiesService.getScriptProperties();

/* ===== 처음 한 번 실행 ===== */
function setup() {
  if (!GEMINI_KEY || GEMINI_KEY.indexOf('여기에') === 0) throw new Error('맨 위 GEMINI_KEY 에 Gemini 키를 먼저 붙여넣고 저장해 주세요.');
  if (!P.getProperty('FOLDER_ID')) P.setProperty('FOLDER_ID', DriveApp.createFolder('회의노트').getId());
  if (!P.getProperty('TOKEN')) P.setProperty('TOKEN', Utilities.getUuid().replace(/-/g, '').slice(0, 16));
  ScriptApp.getProjectTriggers().forEach(t => { if (t.getHandlerFunction() === 'processQueue') ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('processQueue').timeBased().everyMinutes(1).create();
  gemini_([{ text: '{"ok":true} 를 그대로 JSON으로 답해.' }]); // 키 확인
  Logger.log('설치 완료! 앱 설정과 단축어에 넣을 서버 비밀번호: ' + P.getProperty('TOKEN'));
}

/* ===== 앱 요청 받기 ===== */
function doGet() {
  return ContentService.createTextOutput('회의노트 서버가 작동 중이에요.');
}
function doPost(e) {
  let req;
  const len = (e && e.postData && e.postData.contents || '').length;
  try { req = JSON.parse(e.postData.contents); } catch (err) { console.log('요청 읽기 실패 len=' + len + ' type=' + (e.postData && e.postData.type)); return out_({ ok: false, error: '요청을 읽지 못했어요.' }); }
  const tokenOk = !!req && req.token === P.getProperty('TOKEN');
  // 실행 기록에서 원인을 볼 수 있게 요약만 남김 (비밀번호·녹음 내용은 남기지 않음)
  if (req && req.action !== 'list' && req.action !== 'get') console.log(JSON.stringify({ action: req.action, source: req.source || '', tokenOk: tokenOk, tokenLen: String(req.token || '').length, keys: Object.keys(req).join(','), dataLen: String(req.data || '').length, mime: req.mime || '', bodyLen: len }));
  if (!tokenOk) return out_({ ok: false, error: '서버 비밀번호가 맞지 않아요. 앱 설정을 확인해 주세요.' });
  try {
    switch (req.action) {
      case 'ping': return out_({ ok: true });
      case 'upload': return out_(upload_(req));
      case 'list': return out_({ ok: true, items: list_() });
      case 'get': return out_(get_(req.id));
      case 'retry': return out_(retry_(req));
      case 'delete': return out_(delete_(req.id));
      // 앱이 보낸 지시문을 Gemini에 그대로 전달 (질문하기 등 — 앞으로 AI 기능을 더해도 서버는 안 고쳐도 됨)
      case 'ai': return out_({ ok: true, result: gemini_([{ text: String(req.prompt || '') }]) });
    }
    return out_({ ok: false, error: '알 수 없는 요청이에요.' });
  } catch (err) {
    console.log('doPost 오류: ' + (req && req.action) + ' ' + String(err && err.message || err));
    return out_({ ok: false, error: String(err && err.message || err) });
  }
}
function out_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }

function upload_(r) {
  const id = String(r.id || ('sc' + Date.now())).replace(/[^\w-]/g, '');
  const part = Math.max(0, Number(r.part) || 0), parts = Math.max(1, Number(r.parts) || 1);
  const mime = normMime_(r.mime, r.filename);
  const b64 = String(r.data || '').replace(/^data:[^,]*,/, '').replace(/\s/g, '');
  if (!b64) throw new Error('녹음 파일이 비어 있어요.');
  const bytes = Utilities.base64Decode(b64);
  const file = folder_().createFile(Utilities.newBlob(bytes, mime, id + '_' + (part + 1) + '.' + ext_(mime)));
  // 앱이 조각을 동시에 올리므로, 회의 기록을 고치는 부분은 한 번에 하나씩
  if (!Number(r.duration)) { const d = mp4Duration_(bytes); if (d) r.duration = d; } // 단축어로 올린 녹음은 길이를 파일에서 읽음
  const res = withLock_(() => uploadJob_(r, id, part, parts, mime, file, bytes.length));
  if (res.queued) kick_(); // 다 올라왔으면 1분 타이머를 기다리지 않고 바로 시작
  return { ok: true, id: id, received: res.got, parts: parts };
}
function uploadJob_(r, id, part, parts, mime, file, size) {
  let job = readJob_(id);
  if (!job) {
    const created = Number(r.createdAt) || Date.now();
    job = { id: id, title: '', titleAuto: true, attendees: '', createdAt: created, parts: [], expectedParts: parts,
      status: 'receiving', utterances: [], summary: null, speakerNames: {}, attempts: 0, notBefore: 0, error: '' };
  }
  let title = String(r.title || '').trim().replace(/\.(m4a|mp3|wav|aac|mp4|caf|webm)$/i, '');
  if (title) { job.title = title; job.titleAuto = r.titleAuto !== false && !!r.titleAuto; }
  if (r.source === 'shortcut') job.titleAuto = true;
  if (!job.title) { job.title = '회의 ' + Utilities.formatDate(new Date(job.createdAt), 'Asia/Seoul', 'M/d HH:mm'); job.titleAuto = true; }
  if (r.attendees) job.attendees = String(r.attendees);
  applyTemplates_(job, r);
  const old = job.parts[part];
  if (old && old.fileId) { try { DriveApp.getFileById(old.fileId).setTrashed(true); } catch (e) {} }
  job.expectedParts = parts;
  job.parts[part] = { fileId: file.getId(), mime: mime, duration: Number(r.duration) || 0, size: size };
  const got = job.parts.filter(Boolean).length;
  const queued = got >= parts;
  if (queued) Object.assign(job, { status: 'queued', step: 0, utterances: [], summary: null, error: '', attempts: 0, notBefore: 0 });
  saveJob_(job, true);
  return { got: got, queued: queued };
}

function list_() {
  const idx = readJson_('index.json') || {};
  return Object.keys(idx).map(k => idx[k]).sort((a, b) => b.createdAt - a.createdAt);
}
function get_(id) {
  const job = readJob_(id);
  if (!job) return { ok: false, error: '서버에 이 회의가 없어요.' };
  job.links = job.parts.filter(Boolean).map(p => 'https://drive.google.com/file/d/' + p.fileId + '/view');
  return { ok: true, job: job };
}
function retry_(r) {
  const job = readJob_(r.id);
  if (!job) return { ok: false, error: '서버에 이 회의가 없어요.' };
  if (r.speakerNames) job.speakerNames = r.speakerNames;
  applyTemplates_(job, r);
  if (r.title) { job.title = String(r.title); job.titleAuto = false; }
  if (job.parts.filter(Boolean).length < job.expectedParts) return { ok: false, error: '녹음 파일이 다 올라오지 않았어요. 앱에서 다시 올려 주세요.' };
  // 앱에서 받아쓰기를 고쳤으면 고친 내용으로 다시 정리
  if (Array.isArray(r.utterances) && r.utterances.length) job.utterances = r.utterances.map(u => ({ speaker: String(u.speaker || ''), time: Number(u.time) || 0, text: String(u.text || '') }));
  if (r.onlySummary) job.polished = true; // 이미 다듬었거나 사용자가 고친 받아쓰기는 다시 다듬지 않음
  const onlySummary = r.onlySummary && job.utterances && job.utterances.length;
  Object.assign(job, { status: onlySummary ? 'summarizing' : 'queued', step: 0, error: '', attempts: 0, notBefore: 0 });
  if (!onlySummary) { job.utterances = []; job.summary = null; }
  saveJob_(job);
  kick_();
  return { ok: true };
}
function delete_(id) {
  const job = readJob_(id);
  if (job) {
    job.parts.filter(Boolean).forEach(p => { try { DriveApp.getFileById(p.fileId).setTrashed(true); } catch (e) {} });
    const name = 'job_' + String(id).replace(/[^\w-]/g, '') + '.json';
    const it = folder_().getFilesByName(name);
    while (it.hasNext()) it.next().setTrashed(true);
    forgetFile_(name);
  }
  withLock_(() => { const idx = readJson_('index.json') || {}; delete idx[id]; writeJson_('index.json', idx); });
  return { ok: true };
}

/* ===== 받아쓰기·정리 (1분 타이머 + 올리자마자 바로 시작) ===== */
// 올리기가 끝나면 몇 초 뒤 한 번만 도는 실행을 예약 → 1분 타이머를 기다리지 않음
function kick_() {
  try {
    if (ScriptApp.getProjectTriggers().some(t => t.getHandlerFunction() === 'kickQueue')) return; // 이미 예약됨
    ScriptApp.newTrigger('kickQueue').timeBased().after(1000).create();
  } catch (e) {} // 예약이 안 되면 1분 타이머가 대신 처리
}
function kickQueue() {
  ScriptApp.getProjectTriggers().forEach(t => { if (t.getHandlerFunction() === 'kickQueue') ScriptApp.deleteTrigger(t); });
  processQueue();
}
function processQueue() {
  if (P.getProperty('PENDING') !== '1') return;
  // 1분 타이머와 '바로 시작' 실행이 겹쳐도 하나만 돌게 (잠금 안에서 확인하고 표시)
  const claimed = withLock_(() => {
    const running = Number(P.getProperty('RUNNING') || 0);
    if (running && Date.now() - running < 7 * 60 * 1000) return false; // 앞 실행이 아직 도는 중
    P.setProperty('RUNNING', String(Date.now()));
    return true;
  });
  if (!claimed) return;
  const start = Date.now();
  let more = false;
  try {
    for (;;) {
      const idx = readJson_('index.json') || {};
      const ids = Object.keys(idx).filter(k => ACTIVE.indexOf(idx[k].status) >= 0 && !(idx[k].notBefore > Date.now()))
        .sort((a, b) => idx[a].createdAt - idx[b].createdAt);
      if (!ids.length) {
        if (!Object.keys(idx).some(k => ACTIVE.indexOf(idx[k].status) >= 0)) P.setProperty('PENDING', '0');
        return;
      }
      // 한 번 실행은 최대 6분: 받아쓰기는 2분 30초 안쪽에서만 시작, 금방 끝나는 정리는 4분 안쪽이면 바로 이어서
      const limit = idx[ids[0]].status === 'summarizing' ? 240 : 150;
      if (Date.now() - start >= limit * 1000) { more = true; return; }
      const job = readJob_(ids[0]);
      if (!job) { withLock_(() => { const x = readJson_('index.json') || {}; delete x[ids[0]]; writeJson_('index.json', x); }); continue; }
      step_(job);
    }
  } finally {
    P.deleteProperty('RUNNING');
    if (more) kick_(); // 남은 일은 다음 1분을 기다리지 않고 바로 이어서
  }
}

function step_(job) {
  job.attempts = (job.attempts || 0) + 1;
  if (job.attempts > 4) return fail_(job, job.lastError || '여러 번 시도했지만 처리하지 못했어요. 앱에서 다시 정리를 눌러 주세요.');
  saveJob_(job); // 시도 횟수를 먼저 저장 (중간에 멈춰도 무한 반복 안 되게)
  try {
    if (job.status === 'queued') { job.status = 'transcribing'; job.step = 0; job.win = 0; job.utterances = []; job.polished = false; }
    if (job.status === 'transcribing') {
      const parts = job.parts.filter(Boolean);
      const i = job.step || 0;
      let offset = 0;
      for (let k = 0; k < i; k++) offset += parts[k].duration || 0;
      const known = [];
      job.utterances.forEach(u => { if (known.indexOf(u.speaker) < 0) known.push(u.speaker); });
      // 이 조각이 5분보다 길면 5분 구간씩 나눠서 받아씀 (같은 파일에서 시간 구간을 지정)
      const dur = parts[i].duration || 0;
      const nWin = dur > WIN + 30 ? Math.ceil(dur / WIN) : 1;
      const w = Math.min(job.win || 0, nWin - 1);
      const from = w * WIN, to = Math.min(dur, (w + 1) * WIN);
      let prompt = transcribePrompt_(job, known);
      if (nWin > 1) prompt += '\n\n중요: 이 녹음 전체 길이는 약 ' + fmtTime_(dur) + '야. 이번에는 녹음의 ' + fmtTime_(from) + '부터 ' + fmtTime_(to) +
        '까지 구간만 받아적어. 그 앞뒤 구간은 적지 마. time은 녹음 맨 처음(0:00)부터 잰 시점으로 적어. 이 구간에 말소리가 없으면 utterances를 빈 배열로 답해.';
      const res = gemini_([audioPart_(parts[i]), { text: prompt }], { fast: true });
      const list = Array.isArray(res.utterances) ? res.utterances : (Array.isArray(res) ? res : []);
      const recent = job.utterances.slice(-4).map(u => u.text);
      list.forEach(u => {
        const text = String(u.text || '').trim();
        if (!text) return;
        const t = parseTime_(u.time);
        if (nWin > 1) {
          if (t < from - 3 || t >= to + 2) return;   // 다른 구간 말은 버림 (그 구간 차례에 받아씀)
          if (recent.indexOf(text) >= 0) return;      // 구간 경계에서 겹친 말
        }
        job.utterances.push({ speaker: String(u.speaker || '참석자').trim(), time: offset + t, text: text });
      });
      // 길이를 모르는 파일은 마지막 말 시점으로 대신함
      if (!parts[i].duration && job.utterances.length) parts[i].duration = Math.max(0, job.utterances[job.utterances.length - 1].time - offset) + 5;
      job.attempts = 0;
      if (w + 1 < nWin) { job.win = w + 1; return saveJob_(job); }
      job.win = 0; job.step = i + 1;
      if (job.step >= parts.length) {
        if (!job.utterances.length) { const e = new Error('녹음에서 말소리를 찾지 못했어요.'); e.permanent = true; throw e; }
        job.status = 'summarizing';
      }
      return saveJob_(job);
    }
    if (job.status === 'summarizing') {
      // 정리 전에 받아쓰기 다듬기 한 번 (구간 경계 실수·용어 철자·숫자 표기·화자 이름). 실패해도 정리는 계속
      if (job.tplP && !job.polished && job.utterances.length) {
        try { applyPolish_(job.utterances, gemini_([{ text: render_(job.tplP, { lines: polishLines_(job.utterances) }) }], { fast: true })); } catch (e) {}
        job.polished = true; saveJob_(job);
      }
      const s = gemini_([{ text: summaryPrompt_(job) }]);
      job.summary = s;
      if (job.titleAuto && s && s.title) job.title = String(s.title).slice(0, 40);
      Object.assign(job, { status: 'done', attempts: 0, error: '', lastError: '' });
      return saveJob_(job);
    }
  } catch (err) {
    job.lastError = String(err && err.message || err);
    if (err && err.status === 429) { job.attempts = Math.max(0, job.attempts - 1); job.notBefore = Date.now() + 90 * 1000; return saveJob_(job); }
    if ((err && err.permanent) || job.attempts >= 3) return fail_(job, job.lastError);
    job.notBefore = Date.now() + 60 * 1000;
    saveJob_(job);
  }
}
function fail_(job, msg) { Object.assign(job, { status: 'error', error: msg, attempts: 0 }); saveJob_(job); }

/* ===== Gemini ===== */
function audioPart_(p) {
  const file = DriveApp.getFileById(p.fileId);
  if (file.getSize() <= INLINE_LIMIT) return { inline_data: { mime_type: p.mime, data: Utilities.base64Encode(file.getBlob().getBytes()) } };
  // 큰 파일: Gemini 파일 업로드 (48시간 보관되므로 재사용)
  if (p.geminiUri && Date.now() - (p.geminiAt || 0) < 40 * 3600 * 1000) return { file_data: { mime_type: p.mime, file_uri: p.geminiUri } };
  const bytes = file.getBlob().getBytes();
  const start = fetch_('https://generativelanguage.googleapis.com/upload/v1beta/files', {
    method: 'post', contentType: 'application/json',
    headers: { 'x-goog-api-key': GEMINI_KEY, 'X-Goog-Upload-Protocol': 'resumable', 'X-Goog-Upload-Command': 'start',
      'X-Goog-Upload-Header-Content-Length': String(bytes.length), 'X-Goog-Upload-Header-Content-Type': p.mime },
    payload: JSON.stringify({ file: { display_name: file.getName() } })
  });
  checkHttp_(start);
  const h = start.getAllHeaders(); let upUrl = '';
  Object.keys(h).forEach(k => { if (k.toLowerCase() === 'x-goog-upload-url') upUrl = h[k]; });
  if (!upUrl) throw new Error('Gemini 파일 업로드 주소를 받지 못했어요.');
  const up = fetch_(upUrl, { method: 'post', contentType: p.mime, headers: { 'X-Goog-Upload-Offset': '0', 'X-Goog-Upload-Command': 'upload, finalize' }, payload: bytes });
  checkHttp_(up);
  let f = JSON.parse(up.getContentText()).file;
  for (let i = 0; i < 30 && f.state === 'PROCESSING'; i++) {
    Utilities.sleep(3000);
    const g = fetch_('https://generativelanguage.googleapis.com/v1beta/' + f.name, { headers: { 'x-goog-api-key': GEMINI_KEY } });
    checkHttp_(g); f = JSON.parse(g.getContentText());
  }
  if (f.state !== 'ACTIVE') throw new Error('Gemini가 녹음 파일을 처리하지 못했어요. (' + f.state + ')');
  p.geminiUri = f.uri; p.geminiAt = Date.now();
  return { file_data: { mime_type: f.mimeType || p.mime, file_uri: f.uri } };
}

// 회의 중 거친 말·욕설 때문에 막히지 않게 안전 필터를 끔 (앱과 같게)
const SAFETY = ['HARM_CATEGORY_HARASSMENT', 'HARM_CATEGORY_HATE_SPEECH', 'HARM_CATEGORY_SEXUALLY_EXPLICIT', 'HARM_CATEGORY_DANGEROUS_CONTENT'].map(c => ({ category: c, threshold: 'BLOCK_NONE' }));
// 기본 모델이 바쁘거나(429·5xx), 없거나(404), 거부하면 이 모델들로 차례로 다시 시도 (앱과 같게)
const FALLBACK_MODELS = ['gemini-2.5-flash', 'gemini-flash-lite-latest'];
function gemini_(parts, opt) {
  const models = [MODEL].concat(FALLBACK_MODELS.filter(m => m !== MODEL));
  let last;
  for (let i = 0; i < models.length; i++) {
    try { return opt && opt.fast ? geminiFast_(parts, models[i]) : geminiOnce_(parts, models[i]); }
    catch (e) { last = e; if (!(e.blocked || e.badJson || e.status === 404 || e.status === 429 || e.status >= 500)) throw e; }
  }
  throw last;
}
// 받아쓰기는 들리는 대로 적기만 하면 되니 AI의 '생각' 단계를 꺼서 빠르게.
// 모델마다 끄는 방법이 달라서 차례로 시도하고, 통한 방법을 기억해 둠
const THINK_OFF = [{ thinkingBudget: 0 }, { thinkingLevel: 'minimal' }, { thinkingLevel: 'low' }];
function geminiFast_(parts, model) {
  const key = 'THINK_' + model;
  const known = P.getProperty(key);
  if (known === 'none') return geminiOnce_(parts, model);
  const order = known != null ? [Number(known)] : THINK_OFF.map((_, i) => i);
  for (let k = 0; k < order.length; k++) {
    try { const res = geminiOnce_(parts, model, THINK_OFF[order[k]]); if (known == null) P.setProperty(key, String(order[k])); return res; }
    catch (e) {
      if (!(e.status === 400 && /think/i.test(e.message))) throw e; // 이 방법을 모르는 모델이면 다음 방법
      if (known != null) { P.deleteProperty(key); return geminiFast_(parts, model); } // 모델이 바뀌었으면 다시 찾기
    }
  }
  P.setProperty(key, 'none');
  return geminiOnce_(parts, model);
}
function geminiOnce_(parts, model, thinking) {
  const gen = { temperature: 0, maxOutputTokens: 65536, responseMimeType: 'application/json' };
  if (thinking) gen.thinkingConfig = thinking;
  const r = fetch_('https://generativelanguage.googleapis.com/v1beta/models/' + encodeURIComponent(model) + ':generateContent', {
    method: 'post', contentType: 'application/json', headers: { 'x-goog-api-key': GEMINI_KEY },
    payload: JSON.stringify({ contents: [{ role: 'user', parts: parts }], safetySettings: SAFETY, generationConfig: gen })
  });
  checkHttp_(r);
  const data = JSON.parse(r.getContentText());
  const cand = data.candidates && data.candidates[0];
  const empty = !(cand && cand.content && cand.content.parts && cand.content.parts.length);
  const blockedBy = (data.promptFeedback && data.promptFeedback.blockReason) || (cand && empty && /SAFETY|PROHIBITED|BLOCKLIST|RECITATION|SPII|OTHER/.test(cand.finishReason || '') ? cand.finishReason : '');
  if (!cand || blockedBy) {
    // 다시 해도 같은 결과라 바로 오류로 표시 → 앱에서 '이 폰에서 다시 처리(4분씩)'로 거부된 구간만 건너뛸 수 있음
    const e = new Error('AI가 답을 주지 않았어요.' + (blockedBy ? ' (' + blockedBy + ')' : ''));
    e.blocked = true; e.permanent = true; throw e;
  }
  const text = ((cand.content && cand.content.parts) || []).filter(x => !x.thought && x.text).map(x => x.text).join('');
  if (cand.finishReason === 'MAX_TOKENS') { const sv = salvageUtts_(text); if (sv) return sv; const e = new Error('녹음이 너무 길어서 한 번에 다 받아적지 못했어요. 20분 단위로 나눠서 녹음해 주세요.'); e.badJson = true; throw e; }
  try { return parseJson_(text); } catch (e) { const sv = salvageUtts_(text); if (sv) return sv; e.badJson = true; throw e; }
}
// AI 답이 중간에 깨졌을 때 멀쩡한 말 항목만 골라 살림 (같은 말 반복은 버림)
function salvageUtts_(text) {
  const re = /\{\s*"speaker"\s*:\s*"((?:[^"\\]|\\.)*)"\s*,\s*"time"\s*:\s*"((?:[^"\\]|\\.)*)"\s*,\s*"text"\s*:\s*"((?:[^"\\]|\\.)*)"\s*\}/g;
  const un = x => { try { return JSON.parse('"' + x + '"'); } catch (e) { return x; } };
  const res = []; let m, rep = 0;
  while ((m = re.exec(String(text || '')))) {
    const u = { speaker: un(m[1]), time: un(m[2]), text: un(m[3]) }, pv = res[res.length - 1];
    if (pv && pv.text === u.text) { if (++rep >= 2) continue; } else rep = 0;
    res.push(u);
  }
  return res.length ? { utterances: res } : null;
}
function fetch_(url, opt) {
  opt.muteHttpExceptions = true;
  try { return UrlFetchApp.fetch(url, Object.assign({ timeoutSeconds: 330 }, opt)); }
  catch (e) {
    if (/timeoutSeconds|attribute|Invalid argument/i.test(String(e.message))) return UrlFetchApp.fetch(url, opt);
    throw e;
  }
}
function checkHttp_(r) {
  const code = r.getResponseCode();
  if (code >= 200 && code < 300) return;
  let msg = ''; try { msg = JSON.parse(r.getContentText()).error.message; } catch (e) { msg = r.getContentText().slice(0, 200); }
  let text = '오류 (' + code + '): ' + msg;
  if (code === 429) text = '무료 사용량을 잠깐 넘었어요. 잠시 뒤 자동으로 다시 시도해요.';
  else if (code === 400 && /API key|API_KEY/i.test(msg)) text = 'Gemini 키가 맞지 않아요. Apps Script 맨 위 GEMINI_KEY 를 확인해 주세요.';
  else if (code === 401 || code === 403) text = 'Gemini 키 권한 문제예요. (' + msg + ')';
  else if (code === 404) text = '모델 이름을 찾을 수 없어요. (' + msg + ')';
  else if (code >= 500) text = '구글 서버가 잠시 바빠요. 자동으로 다시 시도해요.';
  const e = new Error(text); e.status = code; e.permanent = [400, 401, 403, 404].indexOf(code) >= 0;
  if (code === 400 && /think/i.test(msg)) e.message = 'thinking: ' + msg; // 생각 끄기 설정을 모르는 모델 → 다른 방법으로
  throw e;
}
function parseJson_(text) {
  let t = String(text || '').trim().replace(/^```(?:json)?/i, '').replace(/```$/, '').trim();
  try { return JSON.parse(t); } catch (e) {
    const a = t.indexOf('{'), b = t.lastIndexOf('}');
    if (a >= 0 && b > a) { try { return JSON.parse(t.slice(a, b + 1)); } catch (e2) {} }
    throw new Error('AI 답을 읽지 못했어요.');
  }
}

/* ===== 프롬프트 ===== */
// 받아쓰기·정리 지시문은 앱이 보내 줌 → 앞으로 지시문을 바꿀 때 서버 코드는 안 고쳐도 됨
// (단축어로 올린 파일은 앱이 마지막으로 보낸 지시문을 씀)
function applyTemplates_(job, r) {
  if (r.tplT) { job.tplT = String(r.tplT); try { P.setProperty('TPL_T', job.tplT); } catch (e) {} }
  if (r.tplS) { job.tplS = String(r.tplS); try { P.setProperty('TPL_S', job.tplS); } catch (e) {} }
  if (r.tplP) { job.tplP = String(r.tplP); try { P.setProperty('TPL_P', job.tplP); } catch (e) {} }
  if (!job.tplT) job.tplT = P.getProperty('TPL_T') || '';
  if (!job.tplS) job.tplS = P.getProperty('TPL_S') || '';
  if (!job.tplP) job.tplP = P.getProperty('TPL_P') || '';
}
function render_(tpl, v) {
  return tpl.replace(/\{\{#(\w+)\}\}([\s\S]*?)\{\{\/\1\}\}/g, (m, k, body) => v[k] ? body : '')
    .replace(/\{\{(\w+)\}\}/g, (m, k) => v[k] != null ? String(v[k]) : '');
}
// 앞 구간 마지막 몇 마디 (구간 경계에서 끊긴 문장·같은 사람을 이어서 알아보게)
function prevText_(utts) {
  return (utts || []).filter(u => u && u.text).slice(-3).map(u => u.speaker + ': ' + u.text).join(' / ').slice(0, 400);
}
function transcribePrompt_(job, known) {
  if (job.tplT) return render_(job.tplT, { attendees: job.attendees || '', known: known.join(', '), prev: prevText_(job.utterances) });
  return '이 녹음은 한국어 회의(또는 통화)야. 들리는 말을 빠짐없이 그대로 받아적어 줘.\n규칙:\n' +
    '- 말하는 사람을 목소리로 구분해서 나눠 줘. 이름을 모르면 "참석자1", "참석자2" 처럼 적어.\n' +
    (job.attendees ? '- 참석자 명단: ' + job.attendees + '. 대화 내용(호칭, 자기소개 등)으로 누구인지 확실히 알 수 있을 때만 이 이름을 쓰고, 확실하지 않으면 "참석자N"으로 적어.\n' : '') +
    (known.length ? '- 앞 구간에서 쓴 화자 이름: ' + known.join(', ') + '. 같은 사람이면 같은 이름을 그대로 써.\n' : '') +
    '- 요약하거나 고치지 말고 들리는 대로 적어. "음", "어" 같은 군말만 빼.\n- 잘 안 들리는 부분은 [안 들림]으로 적어.\n' +
    '- time 은 그 말이 시작된 시점(이 녹음 시작 기준, "분:초").\n- 사람이 바뀔 때마다 새 항목으로 나눠.\n' +
    '다음 JSON 형식으로만 답해:\n{"utterances":[{"speaker":"참석자1","time":"0:05","text":"..."}]}';
}
function summaryPrompt_(job) {
  const names = job.speakerNames || {};
  const tr = job.utterances.map(u => (names[u.speaker] || u.speaker) + ' (' + fmtTime_(u.time) + '): ' + u.text).join('\n');
  if (job.tplS) return render_(job.tplS, { title: job.titleAuto ? '' : job.title, attendees: job.attendees || '', transcript: tr });
  return '아래는 한국어 회의 받아쓰기야.' + (job.titleAuto ? '' : ' 회의 제목: ' + job.title) + (job.attendees ? ' / 참석자: ' + job.attendees : '') + '\n' +
    '제조업체(반응기·탱크 등 설비 제작) 직원이 업무 기록용으로 보는 정리야. 실제로 나온 내용만 쓰고, 없는 내용은 지어내지 마.\n' +
    '다음 JSON 형식으로만 답해:\n' +
    '{"title":"내용을 대표하는 짧은 제목 (20자 이내)","summary":["핵심 내용을 3~7개 문장으로"],"decisions":["정해진 것. 없으면 빈 배열"],' +
    '"todos":[{"task":"할 일","owner":"담당자(모르면 빈 문자열)","due":"기한(모르면 빈 문자열)"}],"numbers":["언급된 금액·수량·치수·날짜 등 숫자 정보. 없으면 빈 배열"]}\n\n받아쓰기:\n' + tr;
}

function polishLines_(utts) { return utts.map((u, i) => i + '|' + u.speaker + '|' + fmtTime_(u.time) + '|' + u.text).join('\n'); }
// AI가 고친 내용을 조심해서 적용 (앱과 같은 규칙): 줄 번호가 맞고, 길이가 너무 달라지지 않고, [통화] 표시가 그대로인 것만
function applyPolish_(utts, res) {
  if (!res || typeof res !== 'object') return 0;
  let n = 0;
  (Array.isArray(res.fixes) ? res.fixes : []).forEach(f => {
    const i = Number(f && f.i), t = String((f && f.text) || '').trim();
    if (!(i >= 0 && i < utts.length && i % 1 === 0) || !t) return;
    const old = utts[i].text;
    if (t === old || t.length < old.length * 0.5 || t.length > old.length * 1.6 + 10) return;
    if (/^\[통화\]/.test(old) !== /^\[통화\]/.test(t)) return;
    utts[i].text = t; n++;
  });
  const names = {}; utts.forEach(u => { names[u.speaker] = true; });
  const sp = res.speakers && typeof res.speakers === 'object' ? res.speakers : {};
  Object.keys(sp).forEach(a => {
    const b = String(sp[a]);
    if (a !== b && names[a] && names[b]) { utts.forEach(u => { if (u.speaker === a) u.speaker = b; }); n++; }
  });
  return n;
}

/* ===== 저장 ===== */
// 드라이브에서 이름으로 찾기는 느려서, 한 번 찾은 파일은 ID를 기억해 두고 바로 엶
let _folder = null;
function folder_() { return _folder || (_folder = DriveApp.getFolderById(P.getProperty('FOLDER_ID'))); }
function fileOf_(name) {
  const key = 'FID_' + name, id = P.getProperty(key);
  if (id) { try { const f = DriveApp.getFileById(id); if (!f.isTrashed()) return f; } catch (e) {} P.deleteProperty(key); }
  const it = folder_().getFilesByName(name);
  if (!it.hasNext()) return null;
  const f = it.next();
  try { P.setProperty(key, f.getId()); } catch (e) {}
  return f;
}
function forgetFile_(name) { try { P.deleteProperty('FID_' + name); } catch (e) {} }
function readJson_(name) {
  const f = fileOf_(name);
  return f ? JSON.parse(f.getBlob().getDataAsString('UTF-8')) : null;
}
function writeJson_(name, obj) {
  const f = fileOf_(name), s = JSON.stringify(obj);
  if (f) f.setContent(s);
  else { const n = folder_().createFile(name, s, 'application/json'); try { P.setProperty('FID_' + name, n.getId()); } catch (e) {} }
}
function readJob_(id) { return readJson_('job_' + String(id).replace(/[^\w-]/g, '') + '.json'); }
function saveJob_(job, locked) {
  job.updatedAt = Date.now();
  writeJson_('job_' + job.id + '.json', job);
  const upd = () => {
    const idx = readJson_('index.json') || {};
    idx[job.id] = { id: job.id, title: job.title, status: job.status, createdAt: job.createdAt, updatedAt: job.updatedAt,
      duration: job.parts.filter(Boolean).reduce((a, p) => a + (p.duration || 0), 0), error: job.error || '',
      notBefore: job.notBefore || 0, step: job.step || 0, parts: job.expectedParts };
    writeJson_('index.json', idx);
  };
  if (locked) upd(); else withLock_(upd); // 이미 잠금 안이면 다시 잠그지 않음
  if (ACTIVE.indexOf(job.status) >= 0) P.setProperty('PENDING', '1');
}
function withLock_(fn) {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try { return fn(); } finally { lock.releaseLock(); }
}

/* ===== 도우미 ===== */
function normMime_(mime, name) {
  const t = String(mime || '').toLowerCase(), x = String(name || '').split('.').pop().toLowerCase();
  if (/mp4|m4a/.test(t) || x === 'm4a' || x === 'mp4') return 'audio/mp4';
  if (/webm/.test(t) || x === 'webm') return 'audio/webm';
  if (/mpeg|mp3/.test(t) || x === 'mp3') return 'audio/mp3';
  if (/wav/.test(t) || x === 'wav') return 'audio/wav';
  if (/aac/.test(t) || x === 'aac') return 'audio/aac';
  if (/ogg/.test(t)) return 'audio/ogg';
  return 'audio/mp4';
}
function ext_(mime) { return { 'audio/webm': 'webm', 'audio/mp3': 'mp3', 'audio/wav': 'wav', 'audio/aac': 'aac', 'audio/ogg': 'ogg' }[mime] || 'm4a'; }
function parseTime_(s) {
  if (typeof s === 'number') return s;
  const p = String(s || '0').split(':').map(Number);
  if (p.some(isNaN)) return 0;
  return p.reduce((a, b) => a * 60 + b, 0);
}
// m4a(mp4) 파일 머리의 mvhd에서 길이(초)를 읽음. 못 읽으면 0
function mp4Duration_(bytes) {
  try {
    const n = bytes.length, u = i => bytes[i] & 255;
    const u32 = i => ((u(i) << 24) >>> 0) + (u(i + 1) << 16) + (u(i + 2) << 8) + u(i + 3);
    const find = (s, e, name) => {
      for (let i = s; i + 8 <= e;) {
        let size = u32(i); const type = String.fromCharCode(u(i + 4), u(i + 5), u(i + 6), u(i + 7));
        if (size === 1) size = u32(i + 12) + u32(i + 8) * 4294967296; else if (size === 0) size = e - i;
        if (size < 8) return -1;
        if (type === name) return i;
        i += size;
      }
      return -1;
    };
    const moov = find(0, n, 'moov'); if (moov < 0) return 0;
    const mv = find(moov + 8, moov + u32(moov), 'mvhd'); if (mv < 0) return 0;
    const ver = u(mv + 8);
    const ts = ver === 1 ? u32(mv + 28) : u32(mv + 20);
    const du = ver === 1 ? u32(mv + 32) * 4294967296 + u32(mv + 36) : u32(mv + 24);
    return ts ? Math.round(du / ts) : 0;
  } catch (e) { return 0; }
}
function fmtTime_(sec) { sec = Math.max(0, Math.round(sec)); return Math.floor(sec / 60) + ':' + String(sec % 60).padStart(2, '0'); }
