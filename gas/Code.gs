/**
 * マイライフ＋予約サイトの保存先（Googleスプレッドシート + Apps Script）
 * 1. 下の SECRET を自分だけの合言葉に変える（マイライフで最初に入れる合言葉）
 * 2. OpenAI の APIキーは、左の歯車「プロジェクトの設定」→「スクリプト プロパティ」に
 *    プロパティ名 OPENAI_API_KEY で保存する（コードには書かない）
 * 3. デプロイ → 新しいデプロイ → 種類「ウェブアプリ」、実行ユーザー「自分」、アクセス「全員」
 */
const SECRET = 'ここを自分だけの合言葉に変える';
const OPENAI_MODEL = 'gpt-6-luna';         // AIコーチに使うモデル（変えたいときはここ）
const OPENAI_STT_MODEL = 'gpt-transcribe'; // 文字起こしに使うモデル
const TZ = 'Asia/Tokyo';
const MIN = 60000;

function sheet_(name, header) {
  const ss = SpreadsheetApp.getActive();
  let s = ss.getSheetByName(name);
  if (!s) { s = ss.insertSheet(name); if (header) s.appendRow(header); }
  return s;
}
const bookSheet_ = () => sheet_('予約', ['受付日時', '開始(ms)', '終了(ms)', '日時', 'お名前', '連絡先', '用件', '状態']);
const confSheet_ = () => sheet_('設定');

function conf_() {
  const v = confSheet_().getRange('A1').getValue();
  return v ? JSON.parse(v) : null;
}
function bookings_() {
  const s = bookSheet_(), n = s.getLastRow();
  if (n < 2) return [];
  return s.getRange(2, 1, n - 1, 8).getValues().map(r => ({
    start: Number(r[1]), end: Number(r[2]), when: r[3], name: r[4], contact: r[5], memo: r[6], status: r[7]
  })).filter(b => b.start && b.status !== 'キャンセル');
}
function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
function page_(title, body) {
  return HtmlService.createHtmlOutput(
    '<meta name="viewport" content="width=device-width,initial-scale=1">' +
    '<div style="font-family:sans-serif;max-width:640px;margin:32px auto;padding:0 16px;line-height:1.7">' +
    '<h2>' + title + '</h2>' + body + '</div>').setTitle(title);
}
const esc_ = s => String(s == null ? '' : s).replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
const fmt_ = (ms, f) => Utilities.formatDate(new Date(ms), TZ, f);
const WD = '日月火水木金土';
const label_ = ms => fmt_(ms, 'M/d') + '(' + WD[new Date(Number(fmt_(ms, 'yyyy')), Number(fmt_(ms, 'M')) - 1, Number(fmt_(ms, 'd'))).getDay()] + ') ' + fmt_(ms, 'HH:mm');
const code_ = (ms, len) => 'YK-' + fmt_(ms, 'yyyyMMddHHmm') + '-' + len;
function requestText_(c, b) {
  return '【予約リクエスト】\n' + (c.title || '予約') + '（' + c.len + '分）\n日時: ' + label_(b.start) + '〜' + fmt_(b.end, 'HH:mm') +
    '\nお名前: ' + b.name + '\n用件: ' + (b.memo || 'なし') + '\n連絡先: ' + (b.contact || 'なし') + '\n予約コード: ' + code_(b.start, c.len);
}
const hm_ = s => { const p = String(s).split(':'); return Number(p[0]) * 60 + Number(p[1]); };

/** 日本時間で、その枠が受付ルールに合っているか */
function slotOk_(c, start, dur) {
  dur = dur || c.len;
  const step = Math.min(c.len, 30);
  const now = Date.now();
  if (start < now + c.notice * 3600000) return false;
  if (start > Math.min(now + (c.horizon + 1) * 86400000, c.until || Infinity)) return false;
  const day = new Date(Number(fmt_(start, 'yyyy')), Number(fmt_(start, 'M')) - 1, Number(fmt_(start, 'd'))).getDay();
  if (c.days.indexOf(day) < 0) return false;
  const m = hm_(fmt_(start, 'HH:mm')), from = hm_(c.from), to = hm_(c.to);
  return m >= from && m + dur <= to && (m - from) % step === 0;
}

function doGet(e) {
  const p = (e && e.parameter) || {};
  if (p.action === 'sync') {
    if (p.key !== SECRET) return page_('合言葉が違います', '<p>マイライフの「予約サイト連携」の合言葉を確認してください。</p>');
    const d64 = String(p.data || '');
    const raw = Utilities.newBlob(Utilities.base64DecodeWebSafe(d64 + '==='.slice((d64.length + 3) % 4))).getDataAsString();
    const c = JSON.parse(raw);
    c.busy = (c.busy || []).map(b => [b[0] * MIN, b[1] * MIN]);
    c.updated = Date.now();
    confSheet_().getRange('A1').setValue(JSON.stringify(c));
    return page_('空き枠を更新しました', '<p>予約サイトに最新の空き枠が反映されました。このタブは閉じて大丈夫です。</p>');
  }
  if (p.action === 'admin') {
    if (p.key !== SECRET) return page_('合言葉が違います', '');
    const c = conf_() || { title: '予約', len: 30 };
    const up = bookings_().filter(b => b.end > Date.now()).sort((a, b) => a.start - b.start);
    const txt = up.map(b => requestText_(c, b)).join('\n\n');
    return page_('これからの予約（' + up.length + '件）',
      (up.length ? '<ul>' + up.map(b => '<li><b>' + esc_(label_(b.start)) + '</b> ' + esc_(b.name) + ' さん ' + esc_(b.memo || '') + '</li>').join('') + '</ul>' : '<p>まだ予約はありません。</p>') +
      '<p>下の文章を全部コピーして、マイライフの「届いたリクエストを取り込む」に貼り付けると、まとめて予定に入ります。</p>' +
      '<textarea style="width:100%;height:240px;font-size:14px" onclick="this.select()">' + esc_(txt) + '</textarea>');
  }
  if (p.action === 'book') return json_(book_(p));
  const c = conf_();
  if (!c) return json_({ ok: false, error: 'not_configured' });
  const busy = c.busy.concat(bookings_().map(b => [b.start, b.end]));
  return json_({ ok: true, name: c.name, title: c.title, len: c.len, days: c.days, from: c.from, to: c.to,
    notice: c.notice, horizon: c.horizon, until: c.until || null, busy: busy, updated: c.updated });
}

function book_(p) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const c = conf_();
    if (!c) return { ok: false, error: 'not_configured' };
    const dur = Math.round(Number(p.dur) || c.len);
    if (dur < Math.min(c.len, 30) || dur > 24 * 60) return { ok: false, error: 'invalid' };
    const start = Number(p.start), end = start + dur * MIN;
    const name = String(p.name || '').trim().slice(0, 50);
    const contact = String(p.contact || '').trim().slice(0, 100);
    const memo = String(p.memo || '').trim().slice(0, 300);
    if (!name) return { ok: false, error: 'name' };
    if (!start || !slotOk_(c, start, dur)) return { ok: false, error: 'invalid' };
    const busy = c.busy.concat(bookings_().map(b => [b.start, b.end]));
    if (busy.some(b => b[0] < end && b[1] > start)) return { ok: false, error: 'taken' };
    bookSheet_().appendRow([new Date(), start, end, label_(start) + '〜' + fmt_(end, 'HH:mm'), name, contact, memo, '確定']);
    const b = { start: start, end: end, name: name, contact: contact, memo: memo };
    try {
      MailApp.sendEmail(Session.getEffectiveUser().getEmail(), '【予約が入りました】' + label_(start) + ' ' + name + 'さん',
        requestText_(c, b) + '\n\nこの文章をマイライフの「届いたリクエストを取り込む」に貼り付けると予定に入ります。');
    } catch (err) {}
    return { ok: true, code: code_(start, dur), when: label_(start) + '〜' + fmt_(end, 'HH:mm') };
  } finally {
    lock.releaseLock();
  }
}

/* ---------- マイライフ用（POST） ---------- */
const dataSheet_ = () => sheet_('データ');
function loadPlan_() {
  const s = dataSheet_(), n = s.getLastRow();
  if (n < 1) return null;
  const txt = s.getRange(1, 1, n, 1).getValues().map(r => r[0]).join('');
  return txt ? JSON.parse(txt) : null;
}
function savePlan_(plan) {
  const txt = JSON.stringify(plan), s = dataSheet_(), parts = [];
  for (let i = 0; i < txt.length; i += 40000) parts.push([txt.slice(i, i + 40000)]);
  s.getRange('A:A').clearContent();
  if (parts.length) s.getRange(1, 1, parts.length, 1).setNumberFormat('@').setValues(parts);
}
function upcoming_() {
  const from = Date.now() - 86400000;
  return bookings_().filter(b => b.end > from).map(b => ({ start: b.start, end: b.end, name: b.name, contact: b.contact, memo: b.memo }));
}
function cancel_(start) {
  const s = bookSheet_(), n = s.getLastRow();
  if (n < 2) return { ok: false, error: 'not_found' };
  const v = s.getRange(2, 2, n - 1, 1).getValues();
  for (let i = 0; i < v.length; i++) if (Number(v[i][0]) === start) { s.getRange(i + 2, 8).setValue('キャンセル'); return { ok: true }; }
  return { ok: false, error: 'not_found' };
}
function openaiKey_() { return PropertiesService.getScriptProperties().getProperty('OPENAI_API_KEY'); }
function ai_(req) {
  const key = openaiKey_();
  if (!key) return { ok: false, error: 'no_openai_key' };
  const body = { model: OPENAI_MODEL, instructions: String(req.instructions || '').slice(0, 60000), input: req.input, tools: req.tools || [], max_output_tokens: 2000 };
  if (req.previous_response_id) body.previous_response_id = String(req.previous_response_id);
  const r = UrlFetchApp.fetch('https://api.openai.com/v1/responses', {
    method: 'post', contentType: 'application/json', headers: { Authorization: 'Bearer ' + key },
    payload: JSON.stringify(body), muteHttpExceptions: true
  });
  const j = JSON.parse(r.getContentText() || '{}');
  if (r.getResponseCode() >= 300) return { ok: false, error: 'openai', message: (j.error && j.error.message) || ('HTTP ' + r.getResponseCode()) };
  let text = '';
  const calls = [];
  (j.output || []).forEach(o => {
    if (o.type === 'message') (o.content || []).forEach(c => { if (c.type === 'output_text') text += c.text; });
    if (o.type === 'function_call') calls.push({ call_id: o.call_id, name: o.name, arguments: o.arguments });
  });
  return { ok: true, id: j.id, text: text, calls: calls };
}
function stt_(audio, mime) {
  const key = openaiKey_();
  if (!key) return { ok: false, error: 'no_openai_key' };
  const ext = /mp4|m4a/.test(mime) ? 'm4a' : /ogg/.test(mime) ? 'ogg' : 'webm';
  const blob = Utilities.newBlob(Utilities.base64Decode(audio), String(mime || 'audio/webm').split(';')[0], 'voice.' + ext);
  const r = UrlFetchApp.fetch('https://api.openai.com/v1/audio/transcriptions', {
    method: 'post', headers: { Authorization: 'Bearer ' + key },
    payload: { file: blob, model: OPENAI_STT_MODEL, language: 'ja' }, muteHttpExceptions: true
  });
  const j = JSON.parse(r.getContentText() || '{}');
  if (r.getResponseCode() >= 300) return { ok: false, error: 'openai', message: (j.error && j.error.message) || ('HTTP ' + r.getResponseCode()) };
  return { ok: true, text: j.text || '' };
}
// アプリの改善リクエストを GitHub の Issue に登録（スクリプトプロパティ GITHUB_TOKEN が必要）
const GITHUB_REPO = 'sugar-1015/mylife';
function issue_(text) {
  const tok = PropertiesService.getScriptProperties().getProperty('GITHUB_TOKEN');
  if (!tok) return { ok: false, error: 'no_github_token' };
  text = String(text || '').slice(0, 2000);
  const r = UrlFetchApp.fetch('https://api.github.com/repos/' + GITHUB_REPO + '/issues', {
    method: 'post', contentType: 'application/json',
    headers: { Authorization: 'Bearer ' + tok, Accept: 'application/vnd.github+json' },
    payload: JSON.stringify({ title: '改善リクエスト: ' + text.replace(/\s+/g, ' ').slice(0, 60), body: text + '\n\n（マイライフのAIコーチから登録）' }),
    muteHttpExceptions: true
  });
  const j = JSON.parse(r.getContentText() || '{}');
  if (r.getResponseCode() >= 300) return { ok: false, error: 'github', message: j.message || ('HTTP ' + r.getResponseCode()) };
  return { ok: true, number: j.number, url: j.html_url };
}
function doPost(e) {
  let b;
  try { b = JSON.parse(e.postData.contents); } catch (x) { return json_({ ok: false, error: 'bad_request' }); }
  if (!b || b.key !== SECRET) return json_({ ok: false, error: 'key' });
  try {
    switch (b.action) {
      case 'load': return json_({ ok: true, plan: loadPlan_(), bookings: upcoming_() });
      case 'bookings': return json_({ ok: true, bookings: upcoming_() });
      case 'save': {
        const lock = LockService.getScriptLock(); lock.waitLock(15000);
        try {
          if (b.plan) savePlan_(b.plan);
          if (b.avail) { const c = b.avail; c.updated = Date.now(); confSheet_().getRange('A1').setValue(JSON.stringify(c)); }
        } finally { lock.releaseLock(); }
        return json_({ ok: true, saved: Date.now() });
      }
      case 'cancel': return json_(cancel_(Number(b.start)));
      case 'ai': return json_(ai_(b.req || {}));
      case 'issue': return json_(issue_(b.text));
      case 'stt': return json_(stt_(String(b.audio || ''), String(b.mime || '')));
      default: return json_({ ok: false, error: 'action' });
    }
  } catch (err) {
    return json_({ ok: false, error: 'server', message: String(err && err.message || err) });
  }
}
