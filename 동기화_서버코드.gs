/**
 * 명함첩 자동 동기화 서버 (구글 앱스 스크립트)
 * - 명함 정보: 이 구글 시트의 '명함' 탭
 * - 그룹 목록: '설정' 탭
 * - 명함 사진: 내 드라이브의 '명함첩_사진' 폴더
 *
 * ▶ 아래 SYNC_KEY 를 나만 아는 비밀번호로 바꾼 뒤 저장하고, 웹 앱으로 배포하세요.
 *   (설치 방법: 동기화_설치방법.md)
 */
const SYNC_KEY = '여기에_비밀번호를_정해서_넣으세요';

const CARD_SHEET = '명함';
const SET_SHEET = '설정';
const FOLDER_NAME = '명함첩_사진';
const COLS = ['id', 'group', 'name', 'title', 'company', 'dept', 'mobile', 'phone', 'fax', 'email', 'web', 'address', 'memo', 'raw', 'imgId', 'created', 'updated', 'deleted', 'rev'];
const NUM = { created: 1, updated: 1, rev: 1 };

function doGet() {
  return out_({ ok: true, app: 'cardbook', msg: '명함첩 동기화 서버가 동작 중입니다.' });
}

function doPost(e) {
  let req;
  try { req = JSON.parse(e.postData.contents); } catch (err) { return out_({ ok: false, error: 'bad-request' }); }
  if (SYNC_KEY.indexOf('여기에_') === 0) return out_({ ok: false, error: 'no-key' });
  if (!req || req.key !== SYNC_KEY) return out_({ ok: false, error: 'key' });
  try {
    if (req.action === 'ping') return out_({ ok: true });
    if (req.action === 'imgs') return out_({ ok: true, imgs: getImgs_(req.ids || []) });
    if (req.action === 'ocr') return out_(ocr_(req.img));
    if (req.action === 'sync') {
      const lock = LockService.getScriptLock();
      lock.waitLock(30000);
      try { return out_(sync_(req)); } finally { lock.releaseLock(); }
    }
    return out_({ ok: false, error: 'action' });
  } catch (err) {
    return out_({ ok: false, error: String(err && err.message || err) });
  }
}

function sync_(req) {
  const sh = cardSheet_();
  const now = Date.now();
  const data = sh.getDataRange().getValues();
  const idx = {};
  for (let i = 1; i < data.length; i++) idx[String(data[i][0])] = i;

  // 1) 기기에서 올라온 변경 반영 (더 나중에 고친 쪽이 이김)
  const changes = req.changes || [];
  let changed = false;
  changes.forEach(function (c) {
    if (!c || !c.id) return;
    const i = idx[c.id];
    const cur = i ? rowObj_(data[i]) : null;
    if (cur && Number(cur.updated) > Number(c.updated || 0)) return;
    const o = Object.assign({}, cur || {}, c);
    if (c.img) {
      if (cur && cur.imgId) trash_(cur.imgId);
      o.imgId = saveImg_(c.id, c.img);
    }
    if (c.deleted) {
      if (o.imgId) trash_(o.imgId);
      o.imgId = '';
      o.deleted = 1;
    } else {
      o.deleted = '';
    }
    o.rev = now;
    const row = COLS.map(function (k) { return o[k] == null ? '' : String(o[k]); });
    if (i) data[i] = row; else { data.push(row); idx[c.id] = data.length - 1; }
    changed = true;
  });
  if (changed) {
    const rng = sh.getRange(1, 1, data.length, COLS.length);
    rng.setNumberFormat('@');
    rng.setValues(data.map(function (r) { return r.map(String); }));
  }

  // 2) 그룹 목록
  const set = setSheet_();
  let groups = [], groupsUpdated = Number(set.getRange('B1').getValue()) || 0;
  try { groups = JSON.parse(set.getRange('A1').getValue() || '[]'); } catch (err) { groups = []; }
  if (Array.isArray(req.groups) && Number(req.groupsUpdated) > groupsUpdated) {
    groups = req.groups; groupsUpdated = Number(req.groupsUpdated);
    set.getRange('A1:B1').setValues([[JSON.stringify(groups), String(groupsUpdated)]]);
  }

  // 3) 이 기기가 마지막으로 받아 간 뒤 바뀐 명함 돌려주기
  const since = Number(req.since) || 0;
  const cards = [];
  for (let i = 1; i < data.length; i++) {
    const o = rowObj_(data[i]);
    if (Number(o.rev) > since) cards.push(o);
  }
  return { ok: true, now: now, cards: cards, groups: groups, groupsUpdated: groupsUpdated };
}

function rowObj_(r) {
  const o = {};
  COLS.forEach(function (k, j) {
    let v = r[j];
    if (NUM[k]) v = Number(v) || 0;
    else if (k === 'deleted') v = String(v) === '1' || String(v).toUpperCase() === 'TRUE';
    else v = v == null ? '' : String(v);
    o[k] = v;
  });
  return o;
}

function cardSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(CARD_SHEET);
  if (!sh) {
    sh = ss.insertSheet(CARD_SHEET);
    sh.getRange(1, 1, 1, COLS.length).setValues([COLS]).setFontWeight('bold');
    sh.setFrozenRows(1);
  }
  return sh;
}

function setSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(SET_SHEET);
  if (!sh) {
    sh = ss.insertSheet(SET_SHEET);
    sh.getRange('A1:B1').setNumberFormat('@').setValues([['[]', '0']]);
  }
  return sh;
}

function folder_() {
  const props = PropertiesService.getScriptProperties();
  const id = props.getProperty('FOLDER_ID');
  if (id) { try { return DriveApp.getFolderById(id); } catch (err) { } }
  const f = DriveApp.createFolder(FOLDER_NAME);
  props.setProperty('FOLDER_ID', f.getId());
  return f;
}

function saveImg_(cardId, dataUrl) {
  const b64 = String(dataUrl).split(',')[1];
  if (!b64) return '';
  const blob = Utilities.newBlob(Utilities.base64Decode(b64), 'image/jpeg', cardId + '.jpg');
  return folder_().createFile(blob).getId();
}

function trash_(id) {
  try { DriveApp.getFileById(id).setTrashed(true); } catch (err) { }
}

function getImgs_(ids) {
  const res = {};
  ids.slice(0, 10).forEach(function (id) {
    try {
      const blob = DriveApp.getFileById(id).getBlob();
      res[id] = 'data:image/jpeg;base64,' + Utilities.base64Encode(blob.getBytes());
    } catch (err) { res[id] = ''; }
  });
  return res;
}

/**
 * 구글 드라이브 OCR로 명함 글자 읽기.
 * 필요: Apps Script 편집기 왼쪽 [서비스 +] → 'Drive API' 추가.
 */
function ocr_(dataUrl) {
  if (typeof Drive === 'undefined') return { ok: false, error: 'no-drive-service' };
  const b64 = String(dataUrl || '').split(',')[1];
  if (!b64) return { ok: false, error: 'no-image' };
  const blob = Utilities.newBlob(Utilities.base64Decode(b64), 'image/jpeg', 'ocr.jpg');
  const folderId = folder_().getId();
  let id;
  if (Drive.Files.create) { // Drive API v3
    id = Drive.Files.create({ name: '_ocr_임시', mimeType: MimeType.GOOGLE_DOCS, parents: [folderId] }, blob, { ocrLanguage: 'ko' }).id;
  } else { // Drive API v2
    id = Drive.Files.insert({ title: '_ocr_임시', mimeType: MimeType.GOOGLE_DOCS, parents: [{ id: folderId }] }, blob, { ocr: true, ocrLanguage: 'ko' }).id;
  }
  try {
    const text = DocumentApp.openById(id).getBody().getText();
    return { ok: true, text: text };
  } finally {
    trash_(id);
  }
}

function out_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

/** 설치 확인용: 편집기에서 이 함수를 한 번 실행하면 권한 승인 창이 뜨고, 시트·폴더가 만들어집니다. */
function 설치확인() {
  cardSheet_(); setSheet_(); folder_();
  if (typeof Drive === 'undefined') { Logger.log('⚠ 왼쪽 [서비스 +] 에서 Drive API 를 추가해야 구글 인식이 됩니다.'); }
  Logger.log('준비 완료. 이제 [배포] → [새 배포] → 웹 앱으로 배포하세요.');
}
