/**
 * 사누르 다이빙 4인방 · 발리 2026 — 동기화 서버 (Google Apps Script)
 *
 * 설치: Google 시트 → 확장 프로그램 → Apps Script → 이 코드 붙여넣기 → setup 실행
 *       → 배포 → 새 배포 → 웹 앱 (실행: 나, 액세스: 모든 사용자) → 웹 앱 URL 복사
 *
 * 데이터: Drive "Bali2026 여행 사이트 데이터" 폴더의 data.json (원본)
 *         시트의 일정/비용/메모/사진 탭 (사람이 보기 위한 사본, 동기화 때마다 갱신)
 * 사진:   같은 폴더의 photos 하위 폴더, "링크가 있는 모든 사용자 보기"로 공유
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
