/*************************************************************
 * 연수 그림일기장 — Google Apps Script 백엔드 (Code.gs)
 *
 *  · 구글 시트에 일기 한 줄씩 저장하고, 그림은 드라이브 폴더에 보관합니다.
 *  · 웹 앱으로 배포하면 연수 패드와 아빠 폰이 같은 일기를 봅니다.
 *
 *  준비 순서는 같은 폴더의 SETUP.md 참고!
 *************************************************************/

/* ===== 설정 ===== */
// 미리 만들어 둔 스프레드시트를 쓰려면 아래에 ID를 넣으세요.
// 비워 두면 setup() 이 "연수 그림일기장_DB" 라는 새 시트를 만들어 줍니다.
var SHEET_ID = '1l-Ub1PcM6ovphpGtvx5PuNNiAAu0PzcRIcozlArNEcc';

var SHEET_NAME = '일기';                 // 탭 이름
var FOLDER_NAME = '연수 그림일기장 그림';  // 그림을 보관할 드라이브 폴더
var DEFAULT_PIN = '0629';
var HEADERS = ['날짜', '업데이트', '삭제', '데이터(JSON)', '그림ID', '손글씨ID', '저장시각'];

/* ===== 웹 앱 진입점 ===== */
function doGet(e) {
  var p = (e && e.parameter) || {};
  var cb = p.callback || '';
  try {
    return respond_(route_(p, null), cb);
  } catch (err) {
    return respond_({ __error: String(err && err.message ? err.message : err) }, cb);
  }
}

function doPost(e) {
  var body = {};
  try {
    body = JSON.parse((e && e.postData && e.postData.contents) || '{}');
  } catch (err) {
    body = {};
  }
  try {
    return respond_(route_(body, body), '');
  } catch (err) {
    return respond_({ __error: String(err && err.message ? err.message : err) }, '');
  }
}

function respond_(data, callback) {
  var err = data && data.__error ? String(data.__error) : '';
  if (data && data.__error) delete data.__error;
  var payload = err ? { ok: false, error: err } : { ok: true, data: data || {} };
  var json = JSON.stringify(payload);
  if (callback) {
    return ContentService.createTextOutput(callback + '(' + json + ');')
      .setMimeType(ContentService.MimeType.JAVASCRIPT);
  }
  return ContentService.createTextOutput(json).setMimeType(ContentService.MimeType.JSON);
}

/* ===== 요청 처리 ===== */
function route_(p, post) {
  var action = String(p.action || 'ping');
  switch (action) {
    case 'ping':   return ping_();
    case 'list':   return list_();
    case 'image':  return image_(p.id);
    case 'save':   return saveEntry_(post || p);
    case 'delete': return deleteEntry_(post || p);
    case 'setPin': return setPin_(post || p);
  }
  throw new Error('알 수 없는 요청: ' + action);
}

function ping_() {
  var sh = sheet_();                 /* sheet_() 는 시트(Sheet)를 돌려준다 → 스프레드시트는 getParent() */
  var ss = sh.getParent();
  return {
    app: '연수 그림일기장',
    spreadsheet: ss.getName(),
    url: ss.getUrl(),
    entries: Math.max(0, sh.getLastRow() - 1),
    time: new Date().toISOString()
  };
}

function list_() {
  var sh = sheet_();
  var last = sh.getLastRow();
  var items = [];
  if (last > 1) {
    var rows = sh.getRange(2, 1, last - 1, HEADERS.length).getValues();
    for (var i = 0; i < rows.length; i++) {
      var r = rows[i];
      var date = fmtDate_(r[0]);
      if (!date) continue;
      var data = {};
      try { data = JSON.parse(r[3] || '{}'); } catch (e) { data = {}; }
      items.push({
        date: date,
        updated: Number(r[1]) || 0,
        deleted: String(r[2]) === 'true' || r[2] === true,
        data: data,
        imgId: String(r[4] || ''),
        handId: String(r[5] || '')
      });
    }
  }
  return { items: items, count: items.length };
}

function image_(id) {
  if (!id) throw new Error('id가 없습니다.');
  var file = DriveApp.getFileById(String(id));
  var blob = file.getBlob();
  var mime = blob.getContentType() || 'image/jpeg';
  return {
    dataUrl: 'data:' + mime + ';base64,' + Utilities.base64Encode(blob.getBytes()),
    name: file.getName()
  };
}

function saveEntry_(p) {
  var date = fmtDate_(p.date);
  if (!date) throw new Error('날짜가 없습니다.');
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var sh = sheet_();
    var row = findRow_(sh, date);
    var existing = row > 0 ? readRow_(sh, row) : null;
    var incoming = p.data || {};

    // 아빠 응원은 더 새로운 쪽을 남긴다 (패드에서 일기를 고쳐도 응원이 사라지지 않게)
    var oldCheer = existing && existing.data ? existing.data.cheer : null;
    var newCheer = incoming.cheer || null;
    var cheerAt = function (c) { return (c && Number(c.at)) || 0; };
    var mergedCheer = cheerAt(oldCheer) > cheerAt(newCheer) ? oldCheer : newCheer;
    incoming.cheer = mergedCheer || null;

    // 그림 저장 (새로 온 그림이 있을 때만)
    var imgId = (existing && existing.imgId) || '';
    if (p.img && String(p.img).indexOf('data:') === 0) {
      imgId = saveImage_(p.img, date, imgId);
    }
    /* 삭제 표시면 그림은 지운다 */
    if (p.deleted === true || p.deleted === 'true') { imgId = ''; }

    var values = [[
      date,
      Number(p.updated) || Date.now(),
      (p.deleted === true || p.deleted === 'true') ? 'true' : 'false',
      JSON.stringify(incoming),
      imgId,
      (existing && existing.handId) || '',
      new Date()
    ]];

    if (row > 0) {
      sh.getRange(row, 1, 1, HEADERS.length).setValues(values);
    } else {
      row = sh.getLastRow() + 1;
      sh.getRange(row, 1, 1, HEADERS.length).setValues(values);
    }
    return { date: date, updated: values[0][1], imgId: imgId, row: row, cheer: mergedCheer || null };
  } finally {
    lock.releaseLock();
  }
}

function deleteEntry_(p) {
  return saveEntry_({ date: p.date, updated: Date.now(), deleted: true, data: (p.data || {}), img: '' });
}

function setPin_(p) {
  var props = PropertiesService.getScriptProperties();
  var cur = String(props.getProperty('PIN') || DEFAULT_PIN);
  if (String(p.oldPin || '') !== cur) throw new Error('PIN_MISMATCH');
  var next = String(p.pin || '');
  if (!/^\d{4,8}$/.test(next)) throw new Error('PIN은 숫자 4~8자리로 넣어 주세요.');
  props.setProperty('PIN', next);
  return { pin: next };
}

/* ===== 시트·드라이브 ===== */
function sheet_() {
  var props = PropertiesService.getScriptProperties();
  var id = String(SHEET_ID || props.getProperty('SHEET_ID') || '');
  var ss;
  if (id) {
    ss = SpreadsheetApp.openById(id);
  } else {
    ss = SpreadsheetApp.create('연수 그림일기장_DB');
    props.setProperty('SHEET_ID', ss.getId());
  }
  var sh = ss.getSheetByName(SHEET_NAME);
  if (!sh) {
    sh = ss.getSheets()[0];
    sh.setName(SHEET_NAME);
  }
  if (sh.getLastRow() === 0) {
    sh.getRange(1, 1, 1, HEADERS.length).setValues([HEADERS]).setFontWeight('bold');
    sh.setFrozenRows(1);
    sh.setColumnWidth(1, 110);
    sh.setColumnWidth(4, 520);
  }
  return sh;
}

function folder_() {
  var props = PropertiesService.getScriptProperties();
  var id = props.getProperty('FOLDER_ID');
  if (id) {
    try { return DriveApp.getFolderById(id); } catch (e) { /* 다시 만든다 */ }
  }
  var it = DriveApp.getFoldersByName(FOLDER_NAME);
  var f = it.hasNext() ? it.next() : DriveApp.createFolder(FOLDER_NAME);
  props.setProperty('FOLDER_ID', f.getId());
  return f;
}

function saveImage_(dataUrl, date, oldId) {
  var m = /^data:([^;]+);base64,(.*)$/.exec(String(dataUrl));
  if (!m) return oldId || '';
  var mime = m[1] || 'image/jpeg';
  var bytes = Utilities.base64Decode(m[2]);
  var ext = mime.indexOf('png') >= 0 ? '.png' : '.jpg';
  var blob = Utilities.newBlob(bytes, mime, 'diary-' + date + ext);
  var folder = folder_();
  var file = folder.createFile(blob);
  file.setDescription('연수 그림일기 ' + date);
  if (oldId) {
    try { DriveApp.getFileById(oldId).setTrashed(true); } catch (e) { /* 이미 없으면 넘어감 */ }
  }
  return file.getId();
}

function findRow_(sh, date) {
  var last = sh.getLastRow();
  if (last < 2) return 0;
  var col = sh.getRange(2, 1, last - 1, 1).getValues();
  for (var i = 0; i < col.length; i++) {
    if (fmtDate_(col[i][0]) === date) return i + 2;
  }
  return 0;
}

function readRow_(sh, row) {
  var r = sh.getRange(row, 1, 1, HEADERS.length).getValues()[0];
  var data = {};
  try { data = JSON.parse(r[3] || '{}'); } catch (e) { data = {}; }
  return { date: fmtDate_(r[0]), updated: Number(r[1]) || 0, data: data, imgId: String(r[4] || ''), handId: String(r[5] || '') };
}

function fmtDate_(v) {
  if (!v) return '';
  if (Object.prototype.toString.call(v) === '[object Date]') {
    return Utilities.formatDate(v, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  }
  var s = String(v).trim();
  var m = /^(\d{4})[-./](\d{1,2})[-./](\d{1,2})/.exec(s);
  if (m) return m[1] + '-' + ('0' + m[2]).slice(-2) + '-' + ('0' + m[3]).slice(-2);
  return s;
}

/* ===== 최초 준비 (에디터에서 한 번 실행) ===== */
function setup() {
  var sh = sheet_();
  var ss = sh.getParent();
  var folder = folder_();
  var props = PropertiesService.getScriptProperties();
  if (!props.getProperty('PIN')) props.setProperty('PIN', DEFAULT_PIN);
  Logger.log('시트: ' + ss.getName() + ' / ' + ss.getUrl());
  Logger.log('그림 폴더: ' + folder.getName() + ' / ' + folder.getId());
  Logger.log('이제 [배포] → [새 배포] → 웹 앱으로 배포하고 주소를 앱 설정에 넣어 주세요.');
  return { spreadsheetUrl: ss.getUrl(), folderId: folder.getId() };
}

/* ===== 시트 초기화 도우미 ===== */
function resetHeaders() {
  var sh = sheet_();
  sh.getRange(1, 1, 1, HEADERS.length).setValues([HEADERS]).setFontWeight('bold');
  sh.setFrozenRows(1);
  return '머리글을 다시 넣었습니다.';
}
