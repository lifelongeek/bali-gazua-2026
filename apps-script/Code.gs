/**
 * 사누르 다이빙 4인방 · 발리 2026 — 동기화 서버 (Google Apps Script)
 *
 * 설치: Google 시트 → 확장 프로그램 → Apps Script → 이 코드 붙여넣기 → setup 실행
 *       → 배포 → 새 배포 → 웹 앱 (실행: 나, 액세스: 모든 사용자) → 웹 앱 URL 복사
 *
 * 데이터: Drive "Bali2026 여행 사이트 데이터" 폴더의 data.json (원본)
 *         시트의 일정/비용/메모/사진 탭 (사람이 보기 위한 사본, 동기화 때마다 갱신)
 * 사진:   같은 폴더의 photos 하위 폴더, "링크가 있는 모든 사용자 보기"로 공유
 * 앨범:   Google 포토 공유 앨범의 목록(주소·올린 사람·파일 이름)만 album-cache.json에 30분 단위로 저장
 *         (사진·영상 파일 자체는 Google 포토에 그대로 둠)
 */
const P = PropertiesService.getScriptProperties();

function setup() {
  let folderId = P.getProperty('FOLDER_ID');
  if (!folderId) {
    folderId = DriveApp.createFolder('Bali2026 여행 사이트 데이터').getId();
    P.setProperty('FOLDER_ID', folderId);
  }
  const folder = DriveApp.getFolderById(folderId);
  if (!P.getProperty('PHOTO_FOLDER_ID')) P.setProperty('PHOTO_FOLDER_ID', folder.createFolder('photos').getId());
  if (!P.getProperty('DATA_FILE_ID')) P.setProperty('DATA_FILE_ID', folder.createFile('data.json', '{}', 'application/json').getId());
  if (!P.getProperty('TRIP_CODE')) P.setProperty('TRIP_CODE', Math.random().toString(36).slice(2, 10));
  Logger.log('설치 완료. 여행 코드: ' + P.getProperty('TRIP_CODE'));
  Logger.log('데이터 폴더: ' + folder.getUrl());
}

function out_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
function checkCode_(code) {
  if (!P.getProperty('DATA_FILE_ID')) throw new Error('setup을 먼저 실행하세요');
  if (String(code || '') !== P.getProperty('TRIP_CODE')) throw new Error('여행 코드가 올바르지 않습니다');
}
function read_() {
  const s = DriveApp.getFileById(P.getProperty('DATA_FILE_ID')).getBlob().getDataAsString('UTF-8');
  const d = JSON.parse(s || '{}');
  return d && d.rev ? d : null;
}
function write_(d) {
  DriveApp.getFileById(P.getProperty('DATA_FILE_ID')).setContent(JSON.stringify(d));
}

function doGet(e) {
  try {
    const p = e.parameter || {};
    checkCode_(p.code);
    if (p.album) return out_({ ok: true, album: album_(p.force === '1') });
    const d = read_();
    if (d && p.rev && String(d.rev) === String(p.rev)) return out_({ ok: true, unchanged: true, rev: d.rev });
    return out_({ ok: true, data: d });
  } catch (err) {
    return out_({ ok: false, error: String(err.message || err) });
  }
}

function doPost(e) {
  try {
    const body = JSON.parse(e.postData.contents);
    checkCode_(body.code);
    if (body.action === 'photo') return out_(savePhoto_(body));
    const lock = LockService.getScriptLock();
    lock.waitLock(25000);
    try {
      let d = read_();
      if (!d) {
        if (!body.seed) return out_({ ok: true, data: null });
        d = body.seed;
        d.rev = 0;
      }
      (body.ops || []).forEach(op => apply_(d, op));
      d.rev = (d.rev || 0) + 1;
      d.updated = Date.now();
      write_(d);
      try { exportSheet_(d); } catch (x) { /* 시트 사본 갱신 실패는 무시 */ }
      return out_({ ok: true, data: d });
    } finally {
      lock.releaseLock();
    }
  } catch (err) {
    return out_({ ok: false, error: String(err.message || err) });
  }
}

function apply_(d, op) {
  if (op.op === 'set') { d[op.key] = op.value; return; }
  const list = d[op.coll] = d[op.coll] || [];
  if (op.op === 'upsert') {
    const x = list.find(y => y.id === op.item.id);
    if (x) Object.assign(x, op.item); else list.push(op.item);
  } else if (op.op === 'delete') {
    const x = list.find(y => y.id === op.id);
    if (x && op.coll === 'photos' && x.fileId) {
      try { DriveApp.getFileById(x.fileId).setTrashed(true); } catch (err) { /* 이미 삭제됨 */ }
    }
    d[op.coll] = list.filter(y => y.id !== op.id);
  }
}

function savePhoto_(body) {
  const blob = Utilities.newBlob(Utilities.base64Decode(body.data), body.mime || 'image/jpeg', body.name || 'photo.jpg');
  const file = DriveApp.getFolderById(P.getProperty('PHOTO_FOLDER_ID')).createFile(blob);
  file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  return { ok: true, fileId: file.getId() };
}

function exportSheet_(d) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) return;
  const put = (name, header, rows) => {
    const sh = ss.getSheetByName(name) || ss.insertSheet(name);
    sh.clearContents();
    const all = [header].concat(rows);
    sh.getRange(1, 1, all.length, header.length).setValues(all);
  };
  const t = ms => ms ? new Date(ms) : '';
  put('일정', ['날짜', '시간', '분류', '제목', '메모'],
    (d.schedule || []).slice().sort((a, b) => (a.date + (a.time || '99')).localeCompare(b.date + (b.time || '99')))
      .map(s => [s.date, s.time || '', s.cat || '', s.title || '', s.note || '']));
  put('비용', ['날짜', '항목', '금액', '통화', '결제', '분담', '메모'],
    (d.expenses || []).map(x => [x.date || '', x.title || '', x.amount, x.cur, x.payer, (x.shares || []).join(', '), x.note || '']));
  put('메모', ['작성', '시각', '내용'], (d.memos || []).map(m => [m.by || '', t(m.ts), m.text || '']));
  put('사진', ['올린 사람', '시각', '링크'], (d.photos || []).map(p => [p.by || '', t(p.ts), 'https://drive.google.com/file/d/' + p.fileId + '/view']));
}

/* ===== Google 포토 공유 앨범 ===== */
const ALBUM_URL = 'https://photos.app.goo.gl/idVHGrAPwAmFHwqg8';
const ALBUM_TTL = 30 * 60 * 1000;

function albumFile_() {
  const id = P.getProperty('ALBUM_FILE_ID');
  if (id) { try { return DriveApp.getFileById(id); } catch (e) { /* 새로 만듦 */ } }
  const f = DriveApp.getFolderById(P.getProperty('FOLDER_ID')).createFile('album-cache.json', '{}', 'application/json');
  P.setProperty('ALBUM_FILE_ID', f.getId());
  return f;
}

function album_(force) {
  const f = albumFile_();
  let c = {};
  try { c = JSON.parse(f.getBlob().getDataAsString('UTF-8') || '{}'); } catch (e) { c = {}; }
  if (!force && c.ts && Date.now() - c.ts < ALBUM_TTL) return c;
  const lock = LockService.getUserLock();
  if (!lock.tryLock(1000)) return c.ts ? c : { error: '앨범을 불러오는 중입니다. 잠시 뒤 다시 시도하세요' };
  try {
    const fresh = fetchAlbum_(c);
    f.setContent(JSON.stringify(fresh));
    return fresh;
  } catch (err) {
    c.error = String(err.message || err);
    return c;
  } finally {
    lock.releaseLock();
  }
}

// items: [mediaKey, 이미지주소, 가로, 세로, 촬영시각(ms), 올린사람 번호, 영상길이(ms, 사진은 0), 파일이름(영상만)]
function fetchAlbum_(prev) {
  const html = UrlFetchApp.fetch(ALBUM_URL + '?_imcp=1', { followRedirects: true, muteHttpExceptions: true }).getContentText();
  const m = html.match(/AF_initDataCallback\(\{key: 'ds:1'[\s\S]*?data:([\s\S]*?), sideChannel: \{\}\}\);<\/script>/);
  if (!m) throw new Error('앨범 페이지를 읽지 못했습니다');
  const d = JSON.parse(m[1]);
  const info = d[3], aid = info[0], key = info[19];
  const names = {};
  (info[9] || []).forEach(u => { names[u[0]] = (u[11] && u[11][0]) || ''; });
  let raw = d[1] || [], tok = d[2], guard = 0;
  while (tok && guard++ < 40) {
    const pg = rpc_('snAcKc', [[aid, tok, null, key]], aid)[0];
    if (!pg) break;
    raw = raw.concat(pg[1] || []);
    tok = pg[2];
  }
  const oldFn = {};
  (prev.items || []).forEach(it => { if (it[7]) oldFn[it[0]] = it[7]; });
  const seen = {}, people = [], items = [];
  raw.forEach(x => {
    if (!x || seen[x[0]]) return;
    seen[x[0]] = 1;
    const v = x[9] && x[9]['76647426'];
    const who = names[(x[6] && x[6][0]) || ''] || '';
    if (people.indexOf(who) < 0) people.push(who);
    items.push([x[0], x[1][0], x[1][1], x[1][2], x[2], people.indexOf(who), v ? v[0] : 0, v ? (oldFn[x[0]] || '') : '']);
  });
  const need = items.filter(it => it[6] && !it[7]);
  for (let s = 0; s < need.length; s += 25) {
    const part = need.slice(s, s + 25);
    const r = rpc_('fDcn4b', part.map(it => [it[0], 1, key]), aid);
    part.forEach((it, i) => { it[7] = (r[i] && r[i][0] && r[i][0][2]) || ''; });
  }
  return { ts: Date.now(), title: info[1], url: ALBUM_URL, people: people, items: items };
}

function rpc_(rid, argList, aid) {
  const req = argList.map((a, i) => [rid, JSON.stringify(a), null, argList.length > 1 ? String(i + 1) : 'generic']);
  const res = UrlFetchApp.fetch('https://photos.google.com/_/PhotosUi/data/batchexecute?rpcids=' + rid +
    '&source-path=' + encodeURIComponent('/share/' + aid) + '&rt=c',
    { method: 'post', payload: { 'f.req': JSON.stringify([req]) }, muteHttpExceptions: true });
  const out = [];
  res.getContentText().split('\n').forEach(line => {
    if (line.indexOf('[[') !== 0) return;
    let arr;
    try { arr = JSON.parse(line); } catch (e) { return; }
    arr.forEach(e => {
      if (e[0] !== 'wrb.fr' || !e[2]) return;
      const i = e[6] === 'generic' ? 0 : (+e[6] - 1);
      try { out[i] = JSON.parse(e[2]); } catch (x) { /* 무시 */ }
    });
  });
  return out;
}

// 편집기에서 실행해 앨범 읽기를 확인할 때 사용
function testAlbum() {
  const a = album_(true);
  Logger.log(a.error ? '실패: ' + a.error : '성공: ' + a.items.length + '개 (영상 ' + a.items.filter(i => i[6]).length + '개), 올린 사람: ' + a.people.join(', '));
}
