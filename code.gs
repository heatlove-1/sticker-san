/**
 * 스티커 산 100 - 구글 시트 저장소
 * 1) 새 구글 시트 > 확장 프로그램 > Apps Script 에 이 코드를 붙여 넣고 저장
 * 2) 함수 목록에서 setup 을 골라 실행 > 실행 로그에 나온 편집 키를 따로 적어 두기
 * 3) 배포 > 새 배포 > 웹 앱 (실행: 나, 액세스: 모든 사용자) > 주소를 config.js 에 넣기
 */
// 편집 키를 직접 정하려면 아래 따옴표 안에 8자 이상으로 적고, setMyKey 를 실행하세요.
// 이 줄은 Apps Script 에서만 고치고, GitHub 에 올리는 파일에는 절대 적지 마세요.
var MY_KEY = '';

var COLS = ['stickers', 'trades', 'config', 'cards', 'stickers2', 'trades2', 'config2', 'cards2'];
var CHUNK = 45000; // 셀 하나에 들어가는 글자 수 한도(50,000)보다 작게 나눈다

function setup() {
  var p = PropertiesService.getScriptProperties();
  if (!p.getProperty('SHEET')) p.setProperty('SHEET', SpreadsheetApp.getActiveSpreadsheet().getId());
  if (!p.getProperty('EDIT')) p.setProperty('EDIT', newKey_());
  if (!p.getProperty('VIEW')) p.setProperty('VIEW', newKey_());
  COLS.forEach(sheet_);
  Logger.log('편집 키 (부모님 기기에만 넣기): ' + p.getProperty('EDIT'));
}

/** 위의 MY_KEY 로 편집 키를 바꾼다. 실행한 뒤에는 MY_KEY 를 다시 비워 두어도 된다. */
function setMyKey() {
  var k = String(MY_KEY).trim();
  if (k.length < 8) throw new Error('편집 키는 8자 이상으로 정해 주세요.');
  PropertiesService.getScriptProperties().setProperty('EDIT', k);
  Logger.log('편집 키를 바꿨어요. 다른 기기에서는 새 키를 한 번 넣어야 해요.');
}

/** 키가 새어 나갔을 때 실행. 새 키가 만들어지고, 인쇄해 둔 QR도 새로 뽑아야 한다. */
function resetKeys() {
  var p = PropertiesService.getScriptProperties();
  p.setProperty('EDIT', newKey_());
  p.setProperty('VIEW', newKey_());
  Logger.log('새 편집 키: ' + p.getProperty('EDIT'));
}

function newKey_() {
  return Utilities.getUuid().replace(/-/g, '').slice(0, 24);
}

function sheet_(name) {
  var ss = SpreadsheetApp.openById(PropertiesService.getScriptProperties().getProperty('SHEET'));
  return ss.getSheetByName(name) || ss.insertSheet(name);
}

function doGet() {
  return out_({ ok: true, app: 'sticker-san' });
}

function doPost(e) {
  try {
    var b = JSON.parse(e.postData.contents);
    var p = PropertiesService.getScriptProperties();
    var key = String(b.key || '');
    if (!key && b.name) return out_(byName_(b));
    // 키를 20번 넘게 틀리면 10분 동안 어떤 키도 받지 않는다 (맞히기 막기)
    var cache = CacheService.getScriptCache(), badk = Number(cache.get('badk') || 0);
    if (badk >= 20) return out_({ ok: false, error: 'slow' });
    var edit = !!key && key === p.getProperty('EDIT');
    if (!edit && !(key && key === p.getProperty('VIEW'))) { cache.put('badk', String(badk + 1), 600); return out_({ ok: false, error: 'key' }); }
    if (b.a === 'list') return out_(list_(b, edit, p.getProperty('VIEW')));
    if (!edit) return out_({ ok: false, error: 'invalid_argument' });
    if (b.a === 'set' || b.a === 'del') return out_(write_(b));
    return out_({ ok: false, error: 'bad_request' });
  } catch (err) {
    return out_({ ok: false, error: 'server' });
  }
}

function list_(b, edit, view) {
  var data = {};
  (b.cols || []).filter(function (c) { return COLS.indexOf(c) >= 0; }).forEach(function (c) {
    var sh = sheet_(c), n = sh.getLastRow(), rows = n ? sh.getRange(1, 1, n, sh.getLastColumn()).getValues() : [];
    data[c] = rows.filter(function (r) { return r[0]; }).map(function (r) {
      // 조각마다 앞에 ~ 를 붙여 저장한다. 시트가 수식이나 숫자로 바꾸지 못하게 막는 표시다.
      var d = JSON.parse(r.slice(2).map(function (x) { return String(x).slice(1); }).join(''));
      if (!edit) { delete d.pin; delete d.gate; delete d.vno; }
      d.id = String(r[0]).slice(1);
      return d;
    }).sort(function (a, z) { return a.id < z.id ? -1 : 1; });
  });
  return { ok: true, edit: edit, view: view, data: data };
}

/**
 * 이름으로 보기. 이름만 맞으면 스티커 현황만, 보기 번호까지 맞으면 해낸 일과 사진 카드도 준다.
 * 그 아이의 기록만 보내고, 틀린 시도가 많으면 10분 동안 막는다.
 */
function byName_(b) {
  if (b.a !== 'list') return { ok: false, error: 'invalid_argument' };
  var cache = CacheService.getScriptCache(), bad = Number(cache.get('bad') || 0);
  var miss = function (why) { cache.put('bad', String(bad + 1), 600); return { ok: false, error: why }; };
  var norm = function (x) { return String(x || '').normalize('NFC').replace(/\s/g, '').toLowerCase(); };
  var conf = list_({ cols: ['config', 'config2'] }, true, '').data;
  var main = function (c) { return conf[c].filter(function (x) { return x.id === 'main'; })[0] || {}; };
  var fam = main('config'), want = norm(b.name), no = String(b.no || ''), sfx = null;
  // 막힌 동안에는 번호를 넣은 시도와 틀린 이름을 모두 받지 않는다
  if (want && want === norm(fam.name)) sfx = '';
  else if (want && fam.two && want === norm(main('config2').name)) sfx = '2';
  if (bad >= 20 && (no || sfx === null)) return { ok: false, error: 'slow' };
  if (sfx === null) return miss('name');
  if (no && no !== String(fam.vno || '')) return miss('number');
  var full = !!no, cols = (b.cols || []).filter(function (c) { return COLS.indexOf(c) >= 0; }), data = {};
  cols.forEach(function (c) {
    if (/2$/.test(c) || (c === 'cards' && !full)) { data[c] = []; return; }
    data[c] = list_({ cols: [c + sfx] }, false, '').data[c + sfx];
    data[c].forEach(function (d) {
      delete d.two;
      if (!full) { delete d.what; delete d.gift; delete d.from; }
    });
  });
  return { ok: true, edit: false, lite: !full, view: '', data: data };
}

function write_(b) {
  var m = /^([a-z]+2?)\/([\w-]{1,60})$/.exec(String(b.path || ''));
  if (!m || COLS.indexOf(m[1]) < 0) return { ok: false, error: 'bad_request' };
  var row = null;
  if (b.a === 'set') {
    if (!b.data || typeof b.data !== 'object' || Array.isArray(b.data)) return { ok: false, error: 'bad_request' };
    var s = JSON.stringify(b.data);
    if (s.length > 400000) return { ok: false, error: 'quota_exceeded' };
    row = ['~' + m[2], new Date()];
    for (var i = 0; i < s.length; i += CHUNK) row.push('~' + s.slice(i, i + CHUNK));
  }
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var sh = sheet_(m[1]), n = sh.getLastRow(), at = 0;
    if (n) sh.getRange(1, 1, n, 1).getValues().some(function (r, i) { if (r[0] === '~' + m[2]) { at = i + 1; return true; } });
    if (!row) { if (at) sh.deleteRow(at); return { ok: true }; }
    if (!at) { sh.appendRow(row); return { ok: true }; }
    while (row.length < sh.getLastColumn()) row.push('');
    sh.getRange(at, 1, 1, row.length).setValues([row]);
    return { ok: true };
  } finally {
    SpreadsheetApp.flush();
    lock.releaseLock();
  }
}

function out_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
