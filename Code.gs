// AMS(Rock) バンド募集掲示板の保存先（Google Apps Script）
// 使い方は README.md を見てください。
// --- 共通ロジック（index.html と Code.gs で同じ内容） ---
const PARTS = ['Vo', 'GtVo', 'Gt', 'Ba', 'BaVo', 'Key', 'Dr', 'other'];
function cut(v, n) { return String(v == null ? '' : v).trim().slice(0, n); }
function fail(m) { const e = new Error(m); e.user = true; throw e; }
function view(p) {
  const o = Object.assign({}, p, { slots: p.slots.map(s => ({ id: s.id, part: s.part, who: s.who, own: !!s.own })) });
  delete o.pass;
  return o;
}
// db = {last, posts}。書き換えたら true を返す
function apply(db, q, now, hash) {
  if (q.op === 'list') return false;
  const id = String(q.id || ''), key = cut(q.key, 60);
  if (!/^[a-z0-9]{8,40}$/.test(id)) fail('データが正しくありません');
  let p = db.posts.find(x => x.id === id);
  const h = hash(id + ':' + key);
  const owner = () => { if (p.pass !== h) fail('合言葉が違います'); };
  if (q.op === 'save') {
    const isNew = !p;
    if (isNew && q.edit) fail('この募集は削除されています');
    if (isNew) {
      if (key.length < 4) fail('合言葉は4文字以上にしてください');
      if (db.posts.length >= 500) fail('募集がいっぱいです。古い募集を削除してください');
      p = { id: id, no: 0, pass: h, closed: false, created: now, slots: [] };
    } else {
      owner();
      if (!q.edit) return false; // 通信やり直しによる二重投稿を防ぐ
    }
    const f = { name: cut(q.name, 30), artist: cut(q.artist, 60), song: cut(q.song, 80), comment: cut(q.comment, 500), contact: cut(q.contact, 100) };
    if (!f.name || !f.artist || !f.song) fail('名前・アーティスト・曲名を入れてください');
    const joined = p.slots.filter(s => s.who && !s.own), slots = [];
    PARTS.forEach((part, i) => {
      const w = (q.parts && q.parts[part]) || {};
      if (w.own) slots.push({ id: 'o' + i, part: part, who: f.name, own: true });
      joined.filter(s => s.part === part).forEach(s => slots.push(s));
      const n = Math.max(0, Math.min(5, Math.floor(Number(w.open)) || 0));
      for (let k = 0; k < n; k++) slots.push({ id: 's' + i + '_' + now.toString(36) + k, part: part, who: '' });
    });
    if (!slots.some(s => !s.own)) fail('募集するパートを1つ以上選んでください');
    Object.assign(p, f, { slots: slots });
    if (isNew) { p.no = ++db.last; db.posts.push(p); }
    return true;
  }
  if (!p) fail('この募集は削除されています');
  if (q.op === 'join') {
    const s = p.slots.find(x => x.id === q.slot), who = cut(q.who, 30);
    if (!who) fail('名前を入れてください');
    if (s && s.who && s.key === h) return false;
    if (p.closed) fail('この募集は締め切られました');
    if (!s || s.who) fail('このパートは先に埋まりました');
    s.who = who; s.key = h;
    return true;
  }
  if (q.op === 'leave') {
    const s = p.slots.find(x => x.id === q.slot);
    if (!s || !s.who || s.own) fail('この参加はすでに取り消されています');
    if (s.key !== h && p.pass !== h) fail('合言葉が違います');
    s.who = ''; delete s.key;
    return true;
  }
  if (q.op === 'close') { owner(); p.closed = !!q.closed; return true; }
  if (q.op === 'delete') { owner(); db.posts = db.posts.filter(x => x !== p); return true; }
  fail('不明な操作です');
}
// --- 共通ロジックここまで ---
const HEAD = ['No.', '状態', 'アーティスト', '曲', '募集者', 'メンバー', 'コメント', 'データ（編集しない）'];

function sheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let s = ss.getSheetByName('募集');
  if (!s) { s = ss.insertSheet('募集'); s.appendRow(HEAD); s.setFrozenRows(1); }
  return s;
}
function hash_(t) {
  return Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, t, Utilities.Charset.UTF_8));
}
function load_() {
  const s = sheet_(), n = s.getLastRow() - 1;
  const posts = n > 0 ? s.getRange(2, 8, n, 1).getValues().filter(r => r[0]).map(r => JSON.parse(r[0])) : [];
  const saved = Number(PropertiesService.getScriptProperties().getProperty('last')) || 0;
  return { last: posts.reduce((m, p) => Math.max(m, p.no), saved), posts: posts };
}
function store_(db) {
  const s = sheet_(), old = s.getLastRow() - 1;
  // 先頭の ' は、入力が数式として実行されるのを防ぐため
  const rows = db.posts.map(p => [p.no, p.closed ? '締切' : p.slots.some(x => !x.who) ? '募集中' : 'メンバー成立', p.artist, p.song, p.name,
    p.slots.map(x => x.part + '：' + (x.who || '募集中')).join(' / '), p.comment, JSON.stringify(p)].map(v => "'" + v));
  if (rows.length) s.getRange(2, 1, rows.length, 8).setValues(rows);
  if (old > rows.length) s.getRange(2 + rows.length, 1, old - rows.length, 8).clearContent();
  PropertiesService.getScriptProperties().setProperty('last', String(db.last));
}
function doPost(e) {
  let out;
  const lock = LockService.getScriptLock();
  try {
    const q = JSON.parse(e.postData.contents);
    lock.waitLock(20000);
    const db = load_();
    if (apply(db, q, Date.now(), hash_)) { store_(db); SpreadsheetApp.flush(); }
    out = { ok: true, posts: db.posts.map(view) };
  } catch (err) {
    console.error(err);
    out = { ok: false, error: err.user ? err.message : '保存先でエラーが起きました。少し待ってからやり直してください' };
  } finally { lock.releaseLock(); }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}
function doGet() { return ContentService.createTextOutput('OK：このURLを index.html の API_URL に貼ってください'); }
